import { DOCUMENT_INSERT_HEADER_FOOTER_FIELD, assertHeaderFooterFieldInput, type DocumentHeaderFooterFieldInput } from '../features/document/controllers/document-header-footer-field.ts'
import { DOCUMENT_LIST_SELECT_COMMAND, type DocumentListRangeRequest } from '../features/document/commands/document-list-marker.ts'
import type { DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host.ts'
import type { DocumentSelection } from '../features/document/model/document-model.ts'
import type { DocumentModel } from '../domain/model.ts'
import type { Disposable } from './events.ts'
import type { OfficeStudio } from './office-studio.ts'
import { cloneModel } from '../domain/serialization.ts'
import { cloneDocumentInputSession, sameDocumentInputLocation, type DocumentInputSession } from '../features/document/model/document-input-session.ts'
import { assertDocumentPermission } from '../features/document/permissions/document-permissions.ts'
import { assertDocumentReviewUnlocked } from '../features/document/model/document-review-protection.ts'
import { assertDocumentWatermarkJson } from '../features/document/watermark/document-watermark-model.ts'
import { DOCUMENT_REVIEW_COMMANDS, documentReviewActionRequiresWrite, isDocumentReviewPanelAction,
  type DocumentReviewPanelAction } from './document-revision-commands.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'

/** Existing Docs view extensions follow Univer's unit-owned operation contract.
 * Fullscreen uses the root/ownerDocument behavior of 1.6.3 ToggleFullscreenOperation. */
export const DOCUMENT_WORKBENCH_UI_COMMANDS = Object.freeze({
  insertHeaderFooterField: DOCUMENT_INSERT_HEADER_FOOTER_FIELD,
  selectList: DOCUMENT_LIST_SELECT_COMMAND,
  outline: 'doc.operation.toggle-outline',
  focus: 'doc.operation.toggle-focus',
  fullscreen: 'doc.operation.toggle-fullscreen',
  fontAssets: 'doc.operation.open-font-assets',
  paragraphSettings: 'sidebar.operation.doc-paragraph-setting-panel',
  sectionSettings: 'sidebar.operation.doc-section-setting-panel',
  pageSettings: 'docs.operation.open-page-setting',
  legacyPageSettings: 'doc.operation.open-page-settings',
  /** Accepted supplemental feature, using the same Docs operation owner. */
  mailMerge: 'doc.operation.open-mail-merge',
  review: DOCUMENT_REVIEW_COMMANDS.open,
})
export type DocumentWorkbenchUiCommandId = typeof DOCUMENT_WORKBENCH_UI_COMMANDS[keyof typeof DOCUMENT_WORKBENCH_UI_COMMANDS]
export interface DocumentListSelectionSnapshot extends DocumentListRangeRequest {
  unitId: string
  host?: DocumentAuxiliaryBlockHost
  ranges: DocumentSelection[]
  activeIndex: number
}
export interface DocumentWorkbenchUiInput extends Partial<DocumentListRangeRequest>, Partial<DocumentHeaderFooterFieldInput> {
  unitId?: string
  value?: boolean
  action?: DocumentReviewPanelAction
  expectedRevision?: number
  expectedHistoryGeneration?: number
  inputGeneration?: number
  expectedUserId?: string
}
export interface DocumentWorkbenchUiRequest extends Partial<DocumentListRangeRequest> {
  commandId: DocumentWorkbenchUiCommandId
  headerFooterField?: DocumentHeaderFooterFieldInput
  unitId: string
  value?: boolean
  action?: DocumentReviewPanelAction
  source: DocumentModel
  revision: number
  historyGeneration: number
  userId: string
  inputSession?: DocumentInputSession
  assertCurrent(): void
}
export interface DocumentWorkbenchUiEditor {
  getListSelection?(): DocumentListSelectionSnapshot | undefined
  execute(request: DocumentWorkbenchUiRequest): boolean
  fullscreen?(request: DocumentWorkbenchUiRequest): boolean | Promise<boolean>
}

// Each registration owns a separate entry, even if a host reuses its callbacks.
const editors = new WeakMap<OfficeStudio, Map<string, DocumentWorkbenchUiEditor>>()
export function bindDocumentWorkbenchUiEditor(api: OfficeStudio, unitId: string, editor: DocumentWorkbenchUiEditor): Disposable {
  const execute = editor?.execute, fullscreen = editor?.fullscreen, getListSelection = editor?.getListSelection
  if (typeof execute !== 'function' || getListSelection !== undefined && typeof getListSelection !== 'function' || fullscreen !== undefined && typeof fullscreen !== 'function') {
    throw new TypeError('文档工作台需要有效的界面宿主。')
  }
  const units = editors.get(api) ?? new Map<string, DocumentWorkbenchUiEditor>()
  const owner: DocumentWorkbenchUiEditor = { execute: execute.bind(editor), ...(getListSelection ? { getListSelection: getListSelection.bind(editor) } : {}), ...(fullscreen ? { fullscreen: fullscreen.bind(editor) } : {}) }
  editors.set(api, units); units.set(unitId, owner)
  return { dispose() {
    if (units.get(unitId) === owner) units.delete(unitId)
    if (!units.size && editors.get(api) === units) editors.delete(api)
  } }
}
export function getActiveDocumentListSelection(api: OfficeStudio, unitId = api.activeDocumentId): DocumentListSelectionSnapshot | undefined {
  if (api.isDisposed || !unitId || api.activeDocumentId !== unitId || api.editor.state.activeKind !== 'document') return
  const owner = editors.get(api)?.get(unitId)
  if (!owner?.getListSelection) return
  api.assertContentReadAllowed(unitId)
  const result = owner.getListSelection()
  if (result?.unitId === unitId && editors.get(api)?.get(unitId) === owner) return cloneModel(result)
}
export function clearDocumentWorkbenchUiEditors(api: OfficeStudio, unitId?: string): void {
  if (unitId === undefined) editors.delete(api)
  else {
    const units = editors.get(api); units?.delete(unitId)
    if (!units?.size) editors.delete(api)
  }
}
export function isDocumentWorkbenchUiCommand(id: string): id is DocumentWorkbenchUiCommandId {
  return Object.values(DOCUMENT_WORKBENCH_UI_COMMANDS).some(command => command === id)
}
/** Validate descriptors before any spread, clone, signature or value read. */
export function documentWorkbenchUiInput(raw: unknown, commandId?: DocumentWorkbenchUiCommandId): DocumentWorkbenchUiInput {
  try { assertDocumentWatermarkJson(raw ?? {}, true, 64 * 1024) }
  catch (cause) { throw new TypeError('文档工作台命令必须是有限、无环的普通数据，不能包含访问器或隐藏字段。', { cause }) }
  if (raw !== undefined && (!raw || typeof raw !== 'object' || Array.isArray(raw))) throw new TypeError('文档工作台命令参数必须是普通对象。')
  const input = cloneModel(raw ?? {}) as DocumentWorkbenchUiInput
  const specific = commandId === DOCUMENT_INSERT_HEADER_FOOTER_FIELD
    ? ['fieldType', 'selection', 'segmentId', 'segmentPage', 'expectedDataStream', 'automatic', 'format']
    : ['value', 'action', 'mode', 'markerBlockId']
  if (Object.keys(input).some(key => !['unitId', ...specific, 'expectedRevision', 'expectedHistoryGeneration', 'inputGeneration', 'expectedUserId'].includes(key))) {
    throw new TypeError('文档工作台命令包含未知参数。')
  }
  for (const key of ['unitId', 'expectedUserId'] as const) {
    if (input[key] !== undefined && (typeof input[key] !== 'string' || !input[key]!.trim())) throw new TypeError(`文档工作台 ${key} 参数无效。`)
  }
  for (const key of ['expectedRevision', 'expectedHistoryGeneration', 'inputGeneration'] as const) {
    if (input[key] !== undefined && (!Number.isSafeInteger(input[key]) || input[key]! < 0)) throw new TypeError(`文档工作台 ${key} 参数无效。`)
  }
  if (commandId === DOCUMENT_INSERT_HEADER_FOOTER_FIELD) {
    assertHeaderFooterFieldInput(input)
    return input
  }
  if (commandId === DOCUMENT_LIST_SELECT_COMMAND || input.markerBlockId !== undefined || input.mode !== undefined) {
    if (commandId !== undefined && commandId !== DOCUMENT_LIST_SELECT_COMMAND || typeof input.markerBlockId !== 'string'
      || !input.markerBlockId.trim() || input.mode !== undefined && !['item', 'level', 'list'].includes(input.mode)
      || input.value !== undefined || input.action !== undefined) throw new TypeError('列表选区需要有效段落和应用范围。')
  }
  if (input.value !== undefined && typeof input.value !== 'boolean') throw new TypeError('文档工作台显隐参数必须是布尔值。')
  if (input.action !== undefined && (!isDocumentReviewPanelAction(input.action)
    || commandId !== undefined && commandId !== DOCUMENT_WORKBENCH_UI_COMMANDS.review)) {
    throw new TypeError('只有审阅命令可以接受有效的审阅动作。')
  }
  if (commandId === DOCUMENT_WORKBENCH_UI_COMMANDS.review && input.value === false && input.action !== undefined && input.action !== 'open') {
    throw new TypeError('关闭审阅面板时不能执行内容或导航动作。')
  }
  return input
}
function captureWorkbenchUiTarget(api: OfficeStudio, id: string, raw: unknown) {
  if (!isDocumentWorkbenchUiCommand(id)) return undefined
  const facadeGuard = workbookCommandGuard(raw)
  facadeGuard?.()
  const input = documentWorkbenchUiInput(raw, id), unitId = input.unitId ?? api.activeDocumentId, source = unitId && api.getDocumentModel(unitId)
  if (id === DOCUMENT_WORKBENCH_UI_COMMANDS.fullscreen && input.value !== undefined) throw new TypeError('全屏命令使用切换操作，不接受显隐参数。')
  if (!source) return undefined
  const revision = api.getDocumentRevision(unitId), history = api.editor.history.units[unitId], historyGeneration = api.editor.history.captureSavepoint(unitId).generation
  const state = api.getDocumentInputState(unitId), session = state && cloneDocumentInputSession(state), userId = api.currentUserId
  const owner = editors.get(api)?.get(unitId), signature = workbookCommandParamsSignature(raw), activeId = api.activeDocumentId, activeKind = api.editor.state.activeKind
  if (input.expectedRevision !== undefined && input.expectedRevision !== revision
    || input.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== historyGeneration
    || input.expectedUserId !== undefined && input.expectedUserId !== userId
    || input.inputGeneration !== undefined && (!session?.valid || session.generation !== input.inputGeneration || session.modelRevision !== revision)) {
    throw new RangeError('文档工作台的文档、用户、历史或输入位置已改变。')
  }
  const assertCurrent = () => {
    facadeGuard?.()
    documentWorkbenchUiInput(raw, id)
    const latest = api.getDocumentInputState(unitId)
    if (api.isDisposed || api.getDocumentModel(unitId) !== source || api.getDocumentRevision(unitId) !== revision
      || api.currentUserId !== userId || api.editor.history.units[unitId] !== history
      || api.editor.history.captureSavepoint(unitId).generation !== historyGeneration || editors.get(api)?.get(unitId) !== owner
      || api.activeDocumentId !== activeId || api.editor.state.activeKind !== activeKind || workbookCommandParamsSignature(raw) !== signature
      || (!session ? !!latest : !latest || session.valid !== latest.valid || session.generation !== latest.generation
        || session.modelRevision !== latest.modelRevision || !sameDocumentInputLocation(session.location, latest.location))) {
      throw new RangeError('文档工作台的文档、参数、用户、历史、选区或界面宿主已改变。')
    }
  }
  return { unitId, input, source, revision, historyGeneration, session, userId, owner, assertCurrent }
}
export function captureDocumentWorkbenchUiCommandTarget(api: OfficeStudio, id: string, raw: unknown):
  { unitId: string; assertCurrent(): void } | undefined {
  return captureWorkbenchUiTarget(api, id, raw)
}
function workbenchUiRequest(api: OfficeStudio, id: DocumentWorkbenchUiCommandId, raw: unknown) {
  const target = captureWorkbenchUiTarget(api, id, raw)
  if (!target?.owner || api.activeDocumentId !== target.unitId || api.editor.state.activeKind !== 'document') return undefined
  if (id === DOCUMENT_WORKBENCH_UI_COMMANDS.pageSettings || id === DOCUMENT_WORKBENCH_UI_COMMANDS.legacyPageSettings) {
    const alias = id === DOCUMENT_WORKBENCH_UI_COMMANDS.pageSettings ? DOCUMENT_WORKBENCH_UI_COMMANDS.legacyPageSettings : DOCUMENT_WORKBENCH_UI_COMMANDS.pageSettings
    if (api.getCommandDisabledReasons(alias, target.unitId).length) return undefined
  }
  target.assertCurrent()
  api.assertContentReadAllowed(target.unitId)
  assertDocumentPermission(target.source.permissionRules ?? [], { documentId: target.unitId, userId: target.userId }, 'view')
  if (id === DOCUMENT_INSERT_HEADER_FOOTER_FIELD) {
    if (api.isReadOnly || api.getCommandDisabledReasons('doc.command.insert-page-field', target.unitId).length) return undefined
    assertDocumentPermission(target.source.permissionRules ?? [], { documentId: target.unitId, userId: target.userId }, 'edit')
    assertDocumentReviewUnlocked(target.source)
  }
  if ((id === DOCUMENT_WORKBENCH_UI_COMMANDS.fontAssets || id === DOCUMENT_WORKBENCH_UI_COMMANDS.mailMerge) && target.input.value !== false) {
    assertDocumentPermission(target.source.permissionRules ?? [], { documentId: target.unitId, userId: target.userId }, 'edit')
  }
  if (id === DOCUMENT_WORKBENCH_UI_COMMANDS.review && target.input.value !== false
    && documentReviewActionRequiresWrite(target.input.action ?? 'open')) {
    if (api.isReadOnly) throw new Error('当前工作台只读，不能执行审阅编辑动作。')
    assertDocumentPermission(target.source.permissionRules ?? [], { documentId: target.unitId, userId: target.userId }, 'edit')
    assertDocumentReviewUnlocked(target.source)
  }
  target.assertCurrent()
  const request: DocumentWorkbenchUiRequest = { commandId: id, unitId: target.unitId, value: target.input.value, action: target.input.action, source: target.source,
    ...(id === DOCUMENT_INSERT_HEADER_FOOTER_FIELD ? { headerFooterField: target.input as DocumentHeaderFooterFieldInput } : {}),
    ...(id === DOCUMENT_LIST_SELECT_COMMAND ? { markerBlockId: target.input.markerBlockId, mode: target.input.mode ?? 'item' } : {}),
    revision: target.revision, historyGeneration: target.historyGeneration, userId: target.userId,
    inputSession: target.session && cloneDocumentInputSession(target.session), assertCurrent: target.assertCurrent }
  return { target, request }
}
/** These operations only manage view state; content edits remain in the existing commands and history. */
export function registerDocumentWorkbenchUiCommands(api: OfficeStudio): Disposable {
  const owners = Object.values(DOCUMENT_WORKBENCH_UI_COMMANDS).map(id => id === DOCUMENT_WORKBENCH_UI_COMMANDS.fullscreen
    ? api.registerCommand<unknown, boolean>(id, async raw => {
      const current = workbenchUiRequest(api, id, raw)
      if (!current?.target.owner?.fullscreen) return false
      const result = await current.target.owner.fullscreen(current.request)
      if (typeof result !== 'boolean') throw new TypeError('文档全屏宿主必须返回布尔结果。')
      current.target.assertCurrent()
      api.assertContentReadAllowed(current.request.unitId)
      assertDocumentPermission(current.request.source.permissionRules ?? [], { documentId: current.request.unitId, userId: current.request.userId }, 'view')
      current.target.assertCurrent()
      if (api.getCommandDisabledReasons(id, current.request.unitId).length) return false
      return result
    }, { asynchronous: true })
    : api.registerCommand<unknown, boolean>(id, raw => {
      const current = workbenchUiRequest(api, id, raw)
      if (!current?.target.owner) return false
      const result = current.target.owner.execute(current.request)
      if (typeof result !== 'boolean') throw new TypeError('文档工作台宿主必须同步返回布尔结果。')
      return result
    }))
  return { dispose() { for (const owner of owners) owner.dispose() } }
}
