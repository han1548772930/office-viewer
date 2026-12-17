import { DocControlType, DocInputKind } from '../domain/document-kinds'
import type { DocumentContentControl, DocumentModel } from '../domain/model.ts'
import type { Disposable } from './events.ts'
import type { OfficeStudio } from './office-studio.ts'
import type { DocumentContentControlExecutionContext } from './document-content-control-commands.ts'
import type { DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host.ts'
import { documentBlockHostForId, sameDocumentBlockHost } from '../features/document/model/document-block-host.ts'
import { cloneModel } from '../domain/serialization.ts'
import { cloneDocumentInputSession, sameDocumentInputLocation, SET_DOCUMENT_INPUT_SELECTION_OPERATION, type DocumentInputSession } from '../features/document/model/document-input-session.ts'
import type { DocumentSelection } from '../features/document/model/document-model.ts'
import { documentContentControlParentSelection, documentContentControlSelectionForId } from '../features/document/controllers/content-control-interaction.ts'
import { assertDocumentPermission } from '../features/document/permissions/document-permissions.ts'
import { documentContentControlPermissionTargets } from '../features/document/permissions/content-control-permissions.ts'
import { contentControlPictureCommandState, contentControlSignatureCommandState } from '../features/document/commands/content-control-command-state.ts'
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
export const DOCUMENT_CONTENT_CONTROL_UI_COMMANDS = Object.freeze({
  properties: 'doc.command.open-selected-sdt-properties',
  selectParent: 'doc.operation.select-parent-sdt',
  picture: 'doc.command.change-selected-sdt-picture',
})
export type DocumentContentControlUiCommandId = typeof DOCUMENT_CONTENT_CONTROL_UI_COMMANDS[keyof typeof DOCUMENT_CONTENT_CONTROL_UI_COMMANDS]
export interface DocumentContentControlUiRequest {
  kind: 'properties' | 'select-parent' | 'picture'
  unitId: string
  controlId: string
  source: DocumentModel
  revision: number
  historyGeneration: number
  userId: string
  host?: DocumentAuxiliaryBlockHost
  selection: DocumentSelection
  inputSession?: DocumentInputSession
  assertCurrent(): void
}
type ContentControlEditor = (request: DocumentContentControlUiRequest) => boolean
const editors = new WeakMap<OfficeStudio, Map<string, ContentControlEditor>>()

/** A mounted editor owns transient UI; replacing or disposing it invalidates pending commands. */
export function bindDocumentContentControlEditor(api: OfficeStudio, unitId: string, open: ContentControlEditor): Disposable {
  const units = editors.get(api) ?? new Map<string, ContentControlEditor>()
  editors.set(api, units); units.set(unitId, open)
  return { dispose() {
    if (units.get(unitId) === open) units.delete(unitId)
    if (!units.size && editors.get(api) === units) editors.delete(api)
  } }
}
export function clearDocumentContentControlEditors(api: OfficeStudio, unitId?: string): void {
  if (unitId === undefined) editors.delete(api)
  else {
    const units = editors.get(api); units?.delete(unitId)
    if (!units?.size) editors.delete(api)
  }
}
export function isDocumentContentControlUiCommand(id: string): id is DocumentContentControlUiCommandId {
  return Object.values(DOCUMENT_CONTENT_CONTROL_UI_COMMANDS).some(value => value === id)
}
export function documentContentControlUiRelatedCommand(id: DocumentContentControlUiCommandId, control?: DocumentContentControl): string | undefined {
  if (id === DOCUMENT_CONTENT_CONTROL_UI_COMMANDS.selectParent) return SET_DOCUMENT_INPUT_SELECTION_OPERATION
  if (id === DOCUMENT_CONTENT_CONTROL_UI_COMMANDS.picture) return control && isDocumentNativeSignatureField(control)
    ? 'doc.command.set-signature-form-image' : 'doc.command.replace-picture-content-control-image'
  return undefined
}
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
  const uiCommand = isDocumentContentControlUiCommand(id)
  if (!uiCommand && !isDocumentContentControlRibbonCommand(id)) return undefined
  const input = ribbonInput(raw), unitId = input.unitId ?? api.activeDocumentId
  const source = unitId && api.getDocumentModel(unitId)
  if (!source) return undefined
  const userId = api.currentUserId, revision = api.getDocumentRevision(unitId), history = api.editor.history.units[unitId]
  const historyGeneration = api.editor.history.captureSavepoint(unitId).generation
  const state = api.getDocumentInputState(unitId), session = state && cloneDocumentInputSession(state)
  const explicit = input.controlId && source.contentControls?.find(control => control.id === input.controlId)
  const host = Object.hasOwn(input, 'host') ? input.host
    : session?.valid && session.location.kind === DocInputKind.Body ? session.location.host
      : explicit ? documentBlockHostForId(source, explicit.blockRange?.blockIds[0] ?? explicit.tableRowRange?.tableId ?? explicit.blockId) : undefined
  const scoped = host ? documentModelForBlockHost(source, host, !uiCommand) : source
  const control = input.controlId ? scoped.contentControls?.find(control => control.id === input.controlId)
    : session?.valid && session.modelRevision === revision && session.location.kind === DocInputKind.Body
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
  if (session?.valid && session.location.kind === DocInputKind.Body && !sameDocumentBlockHost(session.location.host, host)
    && input.inputGeneration !== undefined) throw new RangeError('内容控件命令与输入内容区不一致。')
  const signature = workbookCommandParamsSignature(raw), activeId = api.activeDocumentId, activeKind = api.editor.state.activeKind
  const editor = uiCommand ? editors.get(api)?.get(unitId) : undefined
  const context: DocumentContentControlExecutionContext = { unitId, expectedRevision: revision, host: host && cloneModel(host),
    ...(session?.valid && session.location.kind === DocInputKind.Body && sameDocumentBlockHost(session.location.host, host) ? { inputGeneration: session.generation } : {}) }
  return { unitId, source, scoped, control, input, context, session, userId, revision, history, historyGeneration, editor, activeId, activeKind, assertCurrent() {
    ribbonInput(raw)
    const latest = api.getDocumentInputState(unitId)
    if (api.isDisposed || api.currentUserId !== userId || api.activeDocumentId !== activeId || api.editor.state.activeKind !== activeKind
      || api.getDocumentModel(unitId) !== source || api.getDocumentRevision(unitId) !== revision || api.editor.history.units[unitId] !== history
      || api.editor.history.captureSavepoint(unitId).generation !== historyGeneration || workbookCommandParamsSignature(raw) !== signature
      || uiCommand && editors.get(api)?.get(unitId) !== editor
      || (!session ? !!latest : !latest || session.valid !== latest.valid || session.generation !== latest.generation
        || session.modelRevision !== latest.modelRevision || !sameDocumentInputLocation(session.location, latest.location))) {
      throw new RangeError('内容控件命令的文档、参数、用户、历史、输入位置或界面宿主已改变。')
    }
  } }
}

type CapturedRibbonTarget = NonNullable<ReturnType<typeof captureRibbonTarget>>
function contentControlUiRequest(api: OfficeStudio, target: CapturedRibbonTarget, kind: DocumentContentControlUiRequest['kind'],
  controlId: string, selection: DocumentSelection): DocumentContentControlUiRequest {
  const current = api.getDocumentInputState(target.unitId), input = current && cloneDocumentInputSession(current)
  const range = cloneModel(selection), editor = editors.get(api)?.get(target.unitId)
  return { kind, unitId: target.unitId, controlId, source: target.source, revision: target.revision,
    historyGeneration: target.historyGeneration, userId: target.userId, host: target.context.host && cloneModel(target.context.host),
    selection: cloneModel(range), inputSession: input && cloneDocumentInputSession(input), assertCurrent() {
      const latest = api.getDocumentInputState(target.unitId)
      if (api.isDisposed || api.getDocumentModel(target.unitId) !== target.source || api.getDocumentRevision(target.unitId) !== target.revision
        || api.editor.history.units[target.unitId] !== target.history
        || api.editor.history.captureSavepoint(target.unitId).generation !== target.historyGeneration || api.currentUserId !== target.userId
        || api.activeDocumentId !== target.unitId || api.editor.state.activeKind !== 'document' || editors.get(api)?.get(target.unitId) !== editor
        || (!input ? !!latest : !latest || input.valid !== latest.valid || input.generation !== latest.generation
          || input.modelRevision !== latest.modelRevision || !sameDocumentInputLocation(input.location, latest.location))) {
        throw new RangeError('内容控件界面请求的文档、用户、历史、输入位置或宿主已改变。')
      }
    } }
}

function executeContentControlUiCommand(api: OfficeStudio, id: DocumentContentControlUiCommandId, target: CapturedRibbonTarget): boolean {
  const { unitId, source, scoped, control, context } = target
  const permission = { documentId: unitId, userId: target.userId, oformRoles: api.getDocumentFormRoles(unitId) }
  assertDocumentPermission(source.permissionRules ?? [], permission, 'view', documentContentControlPermissionTargets(scoped, control, source))
  const related = documentContentControlUiRelatedCommand(id, control)
  if (related && api.getCommandDisabledReasons(related, unitId).length) return false
  target.assertCurrent()
  if (id === DOCUMENT_CONTENT_CONTROL_UI_COMMANDS.selectParent) {
    const parent = documentContentControlParentSelection(source, control.id, context.host,
      target.session?.location.kind === DocInputKind.Body ? target.session.location.selection.focus.pageAffinity : undefined)
    const parentControl = parent && scoped.contentControls?.find(candidate => candidate.id === parent.controlId)
    if (!parent || !parentControl) return false
    assertDocumentPermission(source.permissionRules ?? [], permission, 'view', documentContentControlPermissionTargets(scoped, parentControl, source))
    const params = { unitId, selection: cloneModel(parent.selection), host: context.host,
      ...(target.session?.location.kind === DocInputKind.Body && target.session.location.stored ? { stored: true as const } : {}) }
    const signature = workbookCommandParamsSignature(params)
    delegatedTargets.set(params, { commandId: SET_DOCUMENT_INPUT_SELECTION_OPERATION, unitId, assertCurrent() {
      target.assertCurrent(); assertDocumentWatermarkJson(params, true)
      if (workbookCommandParamsSignature(params) !== signature) throw new RangeError('选择父控件的输入选区参数已改变。')
    } })
    let accepted: boolean
    try { accepted = api.executeCommandSync<typeof params, boolean>(SET_DOCUMENT_INPUT_SELECTION_OPERATION, params) }
    finally { delegatedTargets.delete(params) }
    const current = api.getDocumentInputState(unitId)
    // Equal parent/child ranges renew the input session but report no location change.
    // A canceled operation does not advance the generation.
    if (!accepted && (!target.session?.valid || !current?.valid || current.generation !== target.session.generation + 1
      || !sameDocumentInputLocation(current.location, target.session.location))) return false
    if (api.isDisposed || api.getDocumentModel(unitId) !== source || api.getDocumentRevision(unitId) !== target.revision
      || api.currentUserId !== target.userId || api.activeDocumentId !== unitId || api.editor.state.activeKind !== 'document'
      || api.editor.history.units[unitId] !== target.history
      || api.editor.history.captureSavepoint(unitId).generation !== target.historyGeneration
      || editors.get(api)?.get(unitId) !== target.editor || !current?.valid || current.modelRevision !== target.revision
      || current.location.kind !== DocInputKind.Body || !sameDocumentBlockHost(current.location.host, context.host)
      || !sameDocumentInputLocation(current.location, { kind: 'body', selection: parent.selection, host: context.host,
        ...(params.stored ? { stored: true as const } : {}) })
      || target.session && current.generation !== target.session.generation + 1) return true
    const request = contentControlUiRequest(api, target, 'select-parent', parent.controlId, parent.selection)
    request.assertCurrent(); target.editor?.(request)
    return true
  }
  if (!target.editor || api.activeDocumentId !== unitId || api.editor.state.activeKind !== 'document') return false
  if (id === DOCUMENT_CONTENT_CONTROL_UI_COMMANDS.picture) {
    const options = { host: context.host, permission }
    const state = isDocumentNativeSignatureField(control)
      ? contentControlSignatureCommandState(source, control.id, options) : contentControlPictureCommandState(source, control.id, options)
    if (!state.available) return false
  }
  const selection = target.session?.valid && target.session.location.kind === DocInputKind.Body && sameDocumentBlockHost(target.session.location.host, context.host)
    ? target.session.location.selection : documentContentControlSelectionForId(source, control.id, context.host)
  if (!selection) return false
  target.assertCurrent()
  const request = contentControlUiRequest(api, target, id === DOCUMENT_CONTENT_CONTROL_UI_COMMANDS.picture ? 'picture' : 'properties', control.id, selection)
  request.assertCurrent()
  return target.editor(request)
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
    if (control.type !== DocControlType.Checkbox || typeof input.value !== 'string' || !isContentControlCheckboxStyle(input.value)) return undefined
    return update({ checkbox: { ...control.checkbox, checked: control.checked ?? control.checkbox?.checked ?? false,
      ...cloneModel(CONTENT_CONTROL_CHECKBOX_STYLES[input.value]) }, metadata: { ...control.metadata, checkboxStyle: input.value } })
  }
  if (id === commands.appearance) return input.value && ['boundingBox', 'tags', 'hidden'].includes(input.value) ? update({ appearance: input.value }) : undefined
  if (id === commands.lock) return input.value && ['unlocked', 'sdtLocked', 'contentLocked', 'sdtContentLocked'].includes(input.value) ? update({ lock: input.value }) : undefined
  if (id === commands.dateFormat) return control.type === DocControlType.Date && input.value?.trim() ? update({ dateFormat: input.value }) : undefined
  if (id === commands.multiline) return control.type === DocControlType.Text ? update({ multiLine: !control.multiLine }) : undefined
  if (id === commands.temporary) return control.type === DocControlType.Text || control.type === DocControlType.RichText ? update({ temporary: !control.temporary }) : undefined
  if (id === commands.resetPlaceholder) return isDocumentNativeSignatureField(control)
    ? { params: {} } : control.placeholder && !control.showingPlaceholder ? { params: {} } : undefined
  if (id === commands.remove) return { params: {} }
  if (control.type !== DocControlType.RepeatingSectionItem) return undefined
  return { params: {} }
}

/** Aliases delegate to the same model, native protection, bindings and one content-history mutation. */
export function registerDocumentContentControlRibbonCommands(api: OfficeStudio): Disposable {
  const owners = [...Object.values(DOCUMENT_CONTENT_CONTROL_RIBBON_COMMANDS), ...Object.values(DOCUMENT_CONTENT_CONTROL_UI_COMMANDS)]
    .map(id => api.registerCommand<unknown, boolean>(id, raw => {
    const target = captureRibbonTarget(api, id, raw)
    if (!target) return false
    target.assertCurrent()
    if (isDocumentContentControlUiCommand(id)) return executeContentControlUiCommand(api, id, target)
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
