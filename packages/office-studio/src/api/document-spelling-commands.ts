import { watch } from 'vue'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host'
import type { DocumentPoint, TextTarget } from '../features/document/model/document-model'
import { assertDocumentPermission, permissionTargetsForBlock, permissionTargetsForSelection, resolveDocumentPermission } from '../features/document/permissions/document-permissions'
import { resolveDocumentBlockHost } from '../features/document/services/document-block-host'
import { assertDocumentTextSelectionEditable } from '../features/document/services/document-text-formatting'
import { documentSpellingScope, documentSpellingSelection, validDocumentProofingReplacement, type DocumentSpellingIssue, type DocumentSpellingOptions, type DocumentSpellingScope } from '../features/document/spelling/document-spelling-model'
import { DocumentSpellingSession, EMPTY_DOCUMENT_SPELLING_STATE, type DocumentSpellingContext, type DocumentSpellingState } from '../features/document/spelling/document-spelling-session'
import type { DocumentSpellingWorkerOptions } from '../features/document/spelling/document-spelling-dictionaries'
import { DOCUMENT_SPELLING_ALL_LANGUAGES, DocumentSpellingPersonalDictionary, type DocumentSpellingPersonalDictionaryView, type DocumentSpellingPersonalEntry } from '../features/document/spelling/document-spelling-personal-dictionary'
import { DocumentSpellingWorker } from '../features/document/spelling/document-spelling-worker-client'
import type { DocumentEditorCommandRequest, DocumentEditorCommandResult } from './document-editor-commands'
import type { OfficeStudio } from './office-studio'

export const DOCUMENT_SPELLING_COMMANDS = {
  open: 'doc.operation.open-spelling', scan: 'doc.operation.check-spelling', configure: 'doc.operation.configure-spelling',
  suggest: 'doc.operation.suggest-spelling', ignore: 'doc.operation.ignore-spelling', replace: 'doc.command.replace-spelling-word',
  getDictionary: 'doc.operation.get-spelling-personal-dictionary', addDictionaryWord: 'doc.operation.add-spelling-dictionary-word',
  removeDictionaryWord: 'doc.operation.remove-spelling-dictionary-word', importDictionary: 'doc.operation.import-spelling-dictionary',
} as const
export interface DocumentSpellingCommandRequest {
  unitId: string; host?: DocumentAuxiliaryBlockHost; scope?: DocumentSpellingScope; expectedRevision?: number; expectedHistoryGeneration?: number; expectedUserId?: string
}
interface Unit { session: DocumentSpellingSession; panel?: (point?: DocumentPoint, host?: DocumentAuxiliaryBlockHost) => boolean }
export type DocumentSpellingAddToDictionaryRequest = DocumentSpellingCommandRequest & ({ issueId: string } | { entry: DocumentSpellingPersonalEntry })
export type DocumentSpellingRemoveFromDictionaryRequest = DocumentSpellingCommandRequest & { entry: DocumentSpellingPersonalEntry }
export type DocumentSpellingImportDictionaryRequest = DocumentSpellingCommandRequest & { text: string; language?: string }
interface SpellingOffice { units: Map<string, Unit>; options: DocumentSpellingWorkerOptions; personal: DocumentSpellingPersonalDictionary; stopIdentity?: () => void }
const offices = new WeakMap<OfficeStudio, SpellingOffice>()
function spellingOffice(api: OfficeStudio): SpellingOffice {
  let office = offices.get(api)
  if (!office) { office = { units: new Map(), options: {}, personal: new DocumentSpellingPersonalDictionary() }; offices.set(api, office) }
  return office
}
function spellingUnit(api: OfficeStudio, unitId: string): Unit {
  const office = spellingOffice(api)
  let unit = office.units.get(unitId)
  if (!unit) {
    unit = { session: new DocumentSpellingSession(new DocumentSpellingWorker({ ...office.options,
      workerFactory: office.options.workerFactory ?? (() => api.createAuxiliaryWorker('documentSpelling', unitId)) }), userId => office.personal.snapshot(userId)) }
    office.units.set(unitId, unit)
  }
  return unit
}
export function watchDocumentSpelling(api: OfficeStudio, unitId: string, listener: (state: DocumentSpellingState) => void): () => void {
  const session = spellingUnit(api, unitId).session
  return session.subscribe(() => {
    let allowed = false
    try {
      const model = api.isDisposed ? undefined : api.getDocumentModel(unitId)
      if (model) {
        api.assertContentReadAllowed(unitId)
        allowed = resolveDocumentPermission(model.permissionRules ?? [], { documentId: unitId, userId: api.currentUserId }, 'view').allowed
      }
    } catch { /* A closed or newly restricted unit cannot publish spelling state. */ }
    listener(allowed ? session.visibleState(api.currentUserId) : EMPTY_DOCUMENT_SPELLING_STATE)
  })
}
export function suspendDocumentSpelling(api: OfficeStudio, unitId: string): void { offices.get(api)?.units.get(unitId)?.session.pause() }
export function bindDocumentSpellingPanel(api: OfficeStudio, unitId: string, open: NonNullable<Unit['panel']>): () => void {
  const unit = spellingUnit(api, unitId)
  unit.panel = open
  return () => { if (unit.panel === open) unit.panel = undefined }
}
/** Release a closed unit or all dictionary workers when their OfficeStudio is disposed. */
export function disposeDocumentSpelling(api: OfficeStudio, unitId?: string): void {
  const office = offices.get(api)
  if (!office) return
  if (unitId !== undefined) { office.units.get(unitId)?.session.dispose(); office.units.delete(unitId); return }
  office.stopIdentity?.()
  for (const entry of office.units.values()) entry.session.dispose()
  offices.delete(api)
}

export function captureDocumentSpellingContext(api: OfficeStudio, request: DocumentSpellingCommandRequest): DocumentSpellingContext {
  if (!request || typeof request.unitId !== 'string' || api.isDisposed) throw new Error('文档校对会话已关闭。')
  const { unitId, scope = 'current' } = request, model = api.getDocumentModel(unitId)
  if (scope !== 'current' && scope !== 'all') throw new TypeError('校对范围无效。')
  const host = scope === 'current' && request.host ? { ...request.host } : undefined
  if (!model) throw new Error('校对文档已关闭。')
  const revision = api.getDocumentRevision(unitId), historyGeneration = api.editor.history.captureSavepoint(unitId).generation
  const userId = api.currentUserId, navigation = api.workbenchNavigationGeneration
  if (request.expectedRevision !== undefined && request.expectedRevision !== revision
    || request.expectedHistoryGeneration !== undefined && request.expectedHistoryGeneration !== historyGeneration
    || request.expectedUserId !== undefined && request.expectedUserId !== userId) throw new Error('校对文档或用户已更改。')
  const permission = { documentId: unitId, userId }
  api.assertContentReadAllowed(unitId)
  assertDocumentPermission(model.permissionRules ?? [], permission, 'view')
  if (host) resolveDocumentBlockHost(model, host)
  return { unitId, host, scope, model, revision, historyGeneration, userId,
    canView: (scoped, target: TextTarget) => !model.permissionRules?.length || resolveDocumentPermission(model.permissionRules, permission, 'view',
      permissionTargetsForBlock(scoped, target.cellBlockId ?? target.blockId)).allowed,
    isCurrent: () => {
      if (api.isDisposed || api.currentUserId !== userId || api.workbenchNavigationGeneration !== navigation
        || api.getDocumentModel(unitId) !== model || api.getDocumentRevision(unitId) !== revision
        || api.editor.history.captureSavepoint(unitId).generation !== historyGeneration) return false
      try { api.assertContentReadAllowed(unitId); return true } catch { return false }
    } }
}

export function canReplaceDocumentSpellingIssue(api: OfficeStudio, context: DocumentSpellingContext, issue: DocumentSpellingIssue): boolean {
  if (api.isReadOnly || !context.isCurrent() || !sameDocumentBlockHost(context.host, issue.host)) return false
  try {
    if (context.host && resolveDocumentBlockHost(context.model, context.host).linked) return false
    const scoped = documentSpellingScope(context.model, context.host), permission = { documentId: context.unitId, userId: context.userId }
    const selection = documentSpellingSelection(issue)
    assertDocumentTextSelectionEditable(scoped, selection)
    const targets = permissionTargetsForSelection(scoped, selection)
    return resolveDocumentPermission(context.model.permissionRules ?? [], permission, 'edit', targets).allowed
  } catch { return false }
}

export function registerDocumentSpellingCommands(api: OfficeStudio, options: DocumentSpellingWorkerOptions = {}): void {
  const office = spellingOffice(api)
  const { personalDictionary, ...workerOptions } = options
  office.options = workerOptions
  office.personal = new DocumentSpellingPersonalDictionary(personalDictionary)
  office.stopIdentity?.()
  office.stopIdentity = watch(() => api.currentUserId, () => {
    office.personal.clearCachedSnapshot()
    for (const unit of office.units.values()) unit.session.pause()
  }, { flush: 'sync' })
  const mutateDictionary = <T>(userId: string, apply: () => T): T => {
    const previous = office.personal.snapshot(userId)
    const result = apply()
    if (office.personal.snapshot(userId) !== previous) for (const unit of office.units.values()) unit.session.refreshPersonalDictionary(userId)
    return result
  }
  const capture = (input: DocumentSpellingCommandRequest) => {
    const context = captureDocumentSpellingContext(api, input)
    return { context, unit: spellingUnit(api, context.unitId) }
  }
  api.registerCommand<DocumentSpellingCommandRequest & { point?: DocumentPoint }, boolean>(DOCUMENT_SPELLING_COMMANDS.open, input => {
    const { context, unit } = capture(input)
    return unit.panel?.(input.point, context.host) ?? false
  })
  api.registerCommand<DocumentSpellingCommandRequest & { refresh?: boolean; debounce?: boolean }, DocumentSpellingState>(DOCUMENT_SPELLING_COMMANDS.scan,
    input => {
      const { context, unit } = capture(input)
      if (input.refresh) office.personal.snapshot(context.userId, true)
      return unit.session.scan(context, input)
    }, { asynchronous: true })
  api.registerCommand<DocumentSpellingCommandRequest & { options: Partial<DocumentSpellingOptions> }, DocumentSpellingState>(DOCUMENT_SPELLING_COMMANDS.configure,
    input => { const { context, unit } = capture(input); return unit.session.configure(context, input.options) }, { asynchronous: true })
  api.registerCommand<DocumentSpellingCommandRequest & { issueId: string }, string[]>(DOCUMENT_SPELLING_COMMANDS.suggest,
    input => { const { context, unit } = capture(input); return unit.session.suggestions(context, input.issueId) }, { asynchronous: true })
  api.registerCommand<DocumentSpellingCommandRequest & { issueId: string; all: boolean }, boolean>(DOCUMENT_SPELLING_COMMANDS.ignore,
    input => { const { context, unit } = capture(input); return unit.session.ignore(context, input.issueId, input.all) })
  api.registerCommand<DocumentSpellingCommandRequest, DocumentSpellingPersonalDictionaryView>(DOCUMENT_SPELLING_COMMANDS.getDictionary, input => {
    const context = captureDocumentSpellingContext(api, input)
    return office.personal.snapshot(context.userId).view
  })
  api.registerCommand<DocumentSpellingAddToDictionaryRequest, boolean>(DOCUMENT_SPELLING_COMMANDS.addDictionaryWord, input => {
    const { context, unit } = capture(input)
    if ('issueId' in input && unit.session.requireIssue(context, input.issueId).kind === 'grammar') throw new TypeError('语法规则不能加入个人拼写词典。')
    // Like ONLYOFFICE's Add to Dictionary, adding a checked occurrence adds the literal word for all languages.
    const entry = 'issueId' in input
      ? { word: unit.session.requireIssue(context, input.issueId).word, language: DOCUMENT_SPELLING_ALL_LANGUAGES } : input.entry
    return mutateDictionary(context.userId, () => office.personal.add(context.userId, entry))
  })
  api.registerCommand<DocumentSpellingRemoveFromDictionaryRequest, boolean>(DOCUMENT_SPELLING_COMMANDS.removeDictionaryWord, input => {
    const context = captureDocumentSpellingContext(api, input)
    return mutateDictionary(context.userId, () => office.personal.remove(context.userId, input.entry))
  })
  api.registerCommand<DocumentSpellingImportDictionaryRequest, number>(DOCUMENT_SPELLING_COMMANDS.importDictionary, input => {
    const context = captureDocumentSpellingContext(api, input)
    return mutateDictionary(context.userId, () => office.personal.import(context.userId, input.text, input.language ?? DOCUMENT_SPELLING_ALL_LANGUAGES))
  })
  api.registerCommand<DocumentSpellingCommandRequest & { issueId: string; replacement: string }, DocumentEditorCommandResult>(DOCUMENT_SPELLING_COMMANDS.replace, input => {
    const { context, unit } = capture(input), issue = unit.session.requireIssue(context, input.issueId)
    if (!validDocumentProofingReplacement(issue, input.replacement)) throw new TypeError('校对替换包含无效文本或超出长度限制。')
    const selection = documentSpellingSelection(issue)
    if (issue.word === input.replacement) return { changed: false, selection }
    if (!canReplaceDocumentSpellingIssue(api, context, issue)) throw new Error('当前无法编辑这个词。')
    // Use the normal transaction with its original revision, protection, history,
    // and tracking. Pending typing marks from another selection are never imported.
    const applied = api.executeCommandSync<DocumentEditorCommandRequest, DocumentEditorCommandResult | false>('doc.command.insert-text', {
      unitId: context.unitId, expectedRevision: context.revision, expectedHistoryGeneration: context.historyGeneration,
      command: { id: 'doc.command.insert-text', text: input.replacement, ...(context.host ? { host: context.host } : {}) }, selection,
    })
    if (applied && applied.changed) unit.session.pause()
    return applied || { accepted: false, changed: false, selection }
  })
}
