import type { DocumentContentControl } from '../domain/model.ts'
import type { Disposable } from './events.ts'
import type { OfficeStudio } from './office-studio.ts'
import type { DocumentContentControlExecutionContext } from './document-content-control-commands.ts'
import type { DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host.ts'
import { documentBlockHostForId, sameDocumentBlockHost } from '../features/document/model/document-block-host.ts'
import { cloneModel } from '../domain/serialization.ts'
import { cloneDocumentInputSession, sameDocumentInputLocation } from '../features/document/model/document-input-session.ts'
import { documentModelForBlockHost } from '../features/document/services/document-block-host.ts'
import { selectedDocumentContentControlForSelection } from '../features/document/services/content-controls.ts'
import { CONTENT_CONTROL_CHECKBOX_STYLES, isContentControlCheckboxStyle } from '../features/document/services/content-control-presentation.ts'
import { isDocumentNativeSignatureField } from '../features/document/services/document-native-signature-field.ts'
import { assertDocumentWatermarkJson } from '../features/document/watermark/document-watermark-model.ts'
import { workbookCommandParamsSignature } from './workbook-command-guards.ts'

/** Stable selected-control commands from Univer 1.6.3 docs-sdt-ui/sdt-ribbon.command. */
export const DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS = Object.freeze({
  checkboxStyle: 'doc.command.set-selected-sdt-checkbox-style',
  appearance: 'doc.command.set-selected-sdt-appearance',
  lock: 'doc.command.set-selected-sdt-lock',
  dateFormat: 'doc.command.set-selected-sdt-date-format',
  multiline: 'doc.command.toggle-selected-sdt-multiline',
  temporary: 'doc.command.toggle-selected-sdt-temporary',
  resetPlaceholder: 'doc.command.reset-selected-sdt-placeholder',
  remove: 'doc.command.remove-selected-sdt',
  duplicateItem: 'doc.command.duplicate-selected-repeating-sdt-item',
  deleteItem: 'doc.command.delete-selected-repeating-sdt-item',
})
export type DocumentContentControlRibbonCommandId = typeof DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS[keyof typeof DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS]
const canonicalCommands: Record<DocumentContentControlRibbonCommandId, string> = {
  [DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS.checkboxStyle]: 'doc.command.update-content-control',
  [DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS.appearance]: 'doc.command.update-content-control',
  [DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS.lock]: 'doc.command.update-content-control',
  [DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS.dateFormat]: 'doc.command.update-content-control',
  [DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS.multiline]: 'doc.command.update-content-control',
  [DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS.temporary]: 'doc.command.update-content-control',
  [DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS.resetPlaceholder]: 'doc.command.reset-content-control-placeholder',
  [DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS.remove]: 'doc.command.remove-content-control',
  [DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS.duplicateItem]: 'doc.command.duplicate-repeating-section-item',
  [DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS.deleteItem]: 'doc.command.delete-repeating-section-item',
}
/** Menus and execution inspect the same underlying command lock. */
export function documentContentControlRibbonMutationCommand(id: DocumentContentControlRibbonCommandId, control?: DocumentContentControl): string {
  return id === DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS.resetPlaceholder && control && isDocumentNativeSignatureField(control)
    ? 'doc.command.clear-signature-form' : canonicalCommands[id]
}
export interface DocumentContentControlRibbonInput {
  unitId?: string
  controlId?: string
  value?: string
  host?: DocumentAuxiliaryBlockHost
  expectedRevision?: number
  expectedHistoryGeneration?: number
  inputGeneration?: number
  expectedUserId?: string
}
const delegatedTargets = new WeakMap<object, { commandId: string; unitId: string; assertCurrent(): void }>()

export function isDocumentContentControlRibbonCommand(id: string): id is DocumentContentControlRibbonCommandId {
  return Object.values(DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS).some(value => value === id)
}

function ribbonInput(raw: unknown): DocumentContentControlRibbonInput {
  assertDocumentWatermarkJson(raw ?? {}, true)
  if (raw !== undefined && (!raw || typeof raw !== 'object' || Array.isArray(raw))) throw new TypeError('内容控件功能区参数必须是普通对象。')
  const input = cloneModel(raw ?? {}) as DocumentContentControlRibbonInput
  for (const key of ['unitId', 'controlId', 'expectedUserId'] as const) {
    if (input[key] !== undefined && (typeof input[key] !== 'string' || !input[key]!.trim())) throw new TypeError(`内容控件 ${key} 参数无效。`)
  }
  if (input.value !== undefined && typeof input.value !== 'string') throw new TypeError('内容控件选项值必须是文本。')
  for (const key of ['expectedRevision', 'expectedHistoryGeneration', 'inputGeneration'] as const) {
    if (input[key] !== undefined && (!Number.isSafeInteger(input[key]) || input[key]! < 0)) throw new TypeError(`内容控件 ${key} 参数无效。`)
  }
  return input
}

/** Capture before cancellable command events, including implicit selection and explicit headless targets. */
function captureRibbonTarget(api: OfficeStudio, id: string, raw: unknown) {
  if (!isDocumentContentControlRibbonCommand(id)) return undefined
  const input = ribbonInput(raw), unitId = input.unitId ?? api.activeDocumentId
  const source = unitId && api.getDocumentModel(unitId)
  if (!source) return undefined
  const userId = api.currentUserId, revision = api.getDocumentRevision(unitId), history = api.editor.history.units[unitId]
  const historyGeneration = api.editor.history.captureSavepoint(unitId).generation
  const state = api.getDocumentInputState(unitId), session = state && cloneDocumentInputSession(state)
  const explicit = input.controlId && source.contentControls?.find(control => control.id === input.controlId)
  const host = Object.hasOwn(input, 'host') ? input.host
    : session?.valid && session.location.kind === 'body' ? session.location.host
      : explicit ? documentBlockHostForId(source, explicit.blockRange?.blockIds[0] ?? explicit.tableRowRange?.tableId ?? explicit.blockId) : undefined
  const scoped = host ? documentModelForBlockHost(source, host, true) : source
  const control = input.controlId ? scoped.contentControls?.find(control => control.id === input.controlId)
    : session?.valid && session.modelRevision === revision && session.location.kind === 'body'
      && api.activeDocumentId === unitId && api.editor.state.activeKind === 'document'
      ? selectedDocumentContentControlForSelection(scoped, session.location.selection) : undefined
  if (!control || control.metadata?.officeStoryLockSource) return undefined
  const controlHost = documentBlockHostForId(source, control.blockRange?.blockIds[0] ?? control.tableRowRange?.tableId ?? control.blockId)
  if (!sameDocumentBlockHost(controlHost, host)) throw new RangeError('内容控件不属于指定的内容区。')
  if (input.expectedUserId !== undefined && input.expectedUserId !== userId || input.expectedRevision !== undefined && input.expectedRevision !== revision
    || input.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== historyGeneration
    || input.inputGeneration !== undefined && (!session?.valid || session.generation !== input.inputGeneration || session.modelRevision !== revision)) {
    throw new RangeError('内容控件命令的文档、用户、历史或输入位置已改变。')
  }
  if (session?.valid && session.location.kind === 'body' && !sameDocumentBlockHost(session.location.host, host)
    && input.inputGeneration !== undefined) throw new RangeError('内容控件命令与输入内容区不一致。')
  const signature = workbookCommandParamsSignature(raw), activeId = api.activeDocumentId, activeKind = api.editor.state.activeKind
  const context: DocumentContentControlExecutionContext = { unitId, expectedRevision: revision, host: host && cloneModel(host),
    ...(session?.valid && session.location.kind === 'body' && sameDocumentBlockHost(session.location.host, host) ? { inputGeneration: session.generation } : {}) }
  return { unitId, source, control, input, context, assertCurrent() {
    ribbonInput(raw)
    const latest = api.getDocumentInputState(unitId)
    if (api.isDisposed || api.currentUserId !== userId || api.activeDocumentId !== activeId || api.editor.state.activeKind !== activeKind
      || api.getDocumentModel(unitId) !== source || api.getDocumentRevision(unitId) !== revision || api.editor.history.units[unitId] !== history
      || api.editor.history.captureSavepoint(unitId).generation !== historyGeneration || workbookCommandParamsSignature(raw) !== signature
      || (!session ? !!latest : !latest || session.valid !== latest.valid || session.generation !== latest.generation
        || session.modelRevision !== latest.modelRevision || !sameDocumentInputLocation(session.location, latest.location))) {
      throw new RangeError('内容控件命令的文档、参数、用户、历史或输入位置已改变。')
    }
  } }
}

/** The delegated mutation keeps the outer UI target through its own cancellable event. */
export function captureDocumentContentControlRibbonCommandTarget(api: OfficeStudio, id: string, raw: unknown):
  { unitId: string; assertCurrent(): void } | undefined {
  const delegated = raw && typeof raw === 'object' ? delegatedTargets.get(raw) : undefined
  return delegated?.commandId === id ? delegated : captureRibbonTarget(api, id, raw)
}

function mutation(id: DocumentContentControlRibbonCommandId, control: DocumentContentControl, input: DocumentContentControlRibbonInput):
  { params: Record<string, unknown> } | undefined {
  const update = (patch: Record<string, unknown>) => ({ params: { patch } })
  const commands = DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS
  if (id === commands.checkboxStyle) {
    if (control.type !== 'checkbox' || !isContentControlCheckboxStyle(input.value)) return undefined
    return update({ checkbox: { ...control.checkbox, checked: control.checked ?? control.checkbox?.checked ?? false,
      ...cloneModel(CONTENT_CONTROL_CHECKBOX_STYLES[input.value]) }, metadata: { ...control.metadata, checkboxStyle: input.value } })
  }
  if (id === commands.appearance) return input.value && ['boundingBox', 'tags', 'hidden'].includes(input.value) ? update({ appearance: input.value }) : undefined
  if (id === commands.lock) return input.value && ['unlocked', 'sdtLocked', 'contentLocked', 'sdtContentLocked'].includes(input.value) ? update({ lock: input.value }) : undefined
  if (id === commands.dateFormat) return control.type === 'date' && input.value?.trim() ? update({ dateFormat: input.value }) : undefined
  if (id === commands.multiline) return control.type === 'text' ? update({ multiLine: !control.multiLine }) : undefined
  if (id === commands.temporary) return control.type === 'text' || control.type === 'richText' ? update({ temporary: !control.temporary }) : undefined
  if (id === commands.resetPlaceholder) return isDocumentNativeSignatureField(control)
    ? { params: {} } : control.placeholder && !control.showingPlaceholder ? { params: {} } : undefined
  if (id === commands.remove) return { params: {} }
  if (control.type !== 'repeatingSectionItem') return undefined
  return { params: {} }
}

/** Aliases delegate to the same model, native protection, bindings and one content-history mutation. */
export function registerDocumentContentControlRibbonCommands(api: OfficeStudio): Disposable {
  const owners = Object.values(DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS).map(id => api.registerCommand<unknown, boolean>(id, raw => {
    const target = captureRibbonTarget(api, id, raw)
    if (!target) return false
    target.assertCurrent()
    const plan = mutation(id, target.control, target.input)
    if (!plan) return false
    const commandId = documentContentControlRibbonMutationCommand(id, target.control)
    const params = { ...target.context, controlId: target.control.id, ...plan.params }
    const signature = workbookCommandParamsSignature(params)
    delegatedTargets.set(params, { commandId, unitId: target.unitId, assertCurrent() {
      target.assertCurrent(); assertDocumentWatermarkJson(params, true)
      if (workbookCommandParamsSignature(params) !== signature) throw new RangeError('内容控件底层命令参数已改变。')
    } })
    try { return api.executeCommandSync<typeof params, boolean>(commandId, params) }
    finally { delegatedTargets.delete(params) }
  }))
  return { dispose() { for (const owner of owners) owner.dispose() } }
}
