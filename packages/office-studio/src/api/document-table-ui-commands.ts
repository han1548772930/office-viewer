import { DocHostKind, DocInputKind } from '../domain/document-kinds'
import type { DocumentModel } from '../domain/model.ts'
import type { Disposable } from './events.ts'
import type { OfficeStudio } from './office-studio.ts'
import { cloneModel } from '../domain/serialization.ts'
import { findDocumentBlock, tableForBlock, type DocumentSelection, type DocumentTableColumnTypeConfig } from '../features/document/model/document-model.ts'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host.ts'
import { cloneDocumentInputSession, sameDocumentInputLocation, sameDocumentNoteTableFocus, type DocumentInputSession } from '../features/document/model/document-input-session.ts'
import { documentModelForBlockHost, validateDocumentBlockHost } from '../features/document/services/document-block-host.ts'
import { documentNoteTablePropertiesMatch } from '../features/document/controllers/document-note-canvas.ts'
import { resolveDocumentNoteTableFocus } from '../features/document/controllers/document-note-navigation.ts'
import { documentTableSelection } from '../features/document/commands/table-commands.ts'
import { assertDocumentTableRange, documentTableGrid, documentTableWholeRange, expandDocumentTableRange,
  type DocumentTableCellRange } from '../features/document/model/document-table-grid.ts'
import { createDocumentTableViewSelection } from '../features/document/model/document-table-selection.ts'
import { assertDocumentPermission, permissionTargetsForBlock, permissionTargetsForTableView } from '../features/document/permissions/document-permissions.ts'
import { assertDocumentTableRequestData } from './document-table-command-host.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'

/** The floating-toolbar operation is Univer 1.6.3 docs-table-ui; the earlier local ID remains an alias. */
export const DOCUMENT_TABLE_UI_COMMANDS = Object.freeze({
  properties: 'doc.operation.open-table-properties',
  floatingToolbar: 'docs-table-ui.operation.toggle-floating-toolbar',
  legacyFloatingToolbar: 'doc.operation.toggle-table-floating-toolbar',
})
/** Project operations for the horizontal viewport service. No upstream command IDs are implied. */
export const DOCUMENT_TABLE_VIEWPORT_COMMANDS = Object.freeze({
  setScrollLeft: 'doc.operation.set-table-scroll-left',
  ensureColumns: 'doc.operation.ensure-table-columns-visible',
})
export type DocumentTableViewportCommandId = typeof DOCUMENT_TABLE_VIEWPORT_COMMANDS[keyof typeof DOCUMENT_TABLE_VIEWPORT_COMMANDS]
export type DocumentTableUiCommandId = typeof DOCUMENT_TABLE_UI_COMMANDS[keyof typeof DOCUMENT_TABLE_UI_COMMANDS] | DocumentTableViewportCommandId
const tableOperations = [...Object.values(DOCUMENT_TABLE_UI_COMMANDS), ...Object.values(DOCUMENT_TABLE_VIEWPORT_COMMANDS)]
export type DocumentTableUiPropertiesKind = 'table' | 'row' | 'column' | 'cell' | 'header' | 'type' | 'move' | 'background' | 'border'
export interface DocumentTableUiInput {
  unitId?: string
  tableId?: string
  range?: DocumentTableCellRange
  scrollLeft?: number
  startColumn?: number
  endColumn?: number
  kind?: DocumentTableUiPropertiesKind
  type?: DocumentTableColumnTypeConfig['type']
  host?: DocumentAuxiliaryBlockHost
  expectedRevision?: number
  expectedHistoryGeneration?: number
  inputGeneration?: number
  expectedUserId?: string
}
export interface DocumentTableUiRequest {
  kind: 'properties' | 'toggle-toolbar'
  unitId: string
  source: DocumentModel
  revision: number
  historyGeneration: number
  userId: string
  host?: DocumentAuxiliaryBlockHost
  selection?: DocumentSelection
  inputSession?: DocumentInputSession
  tableId?: string
  range?: DocumentTableCellRange
  propertiesKind?: DocumentTableUiPropertiesKind
  columnType?: DocumentTableColumnTypeConfig['type']
  assertCurrent(): void
}
/** Detached view data in document units. No Canvas, controller or layout references. */
export interface DocumentTableHorizontalViewport {
  readonly tableId: string
  readonly page: number
  readonly viewportLeft: number
  readonly viewportWidth: number
  readonly leadingInsetLeft: number
  readonly contentWidth: number
  readonly scrollLeft: number
  readonly maxScrollLeft: number
  readonly isDraggingScrollbar: boolean
}
type TableViewportChange = { scrollLeft: number } | { startColumn: number; endColumn: number }
export function documentTableViewportChange(id: DocumentTableViewportCommandId, input: DocumentTableUiInput): TableViewportChange {
  if (input.host !== undefined) validateDocumentBlockHost(input.host)
  if (!input.tableId || input.host && input.host.kind !== DocHostKind.Story && input.host.kind !== DocHostKind.Note || input.range || input.kind || input.type
    || (id === DOCUMENT_TABLE_VIEWPORT_COMMANDS.setScrollLeft
      ? input.scrollLeft === undefined || input.startColumn !== undefined || input.endColumn !== undefined
      : input.scrollLeft !== undefined || input.startColumn === undefined || (input.endColumn ?? input.startColumn) < input.startColumn)) {
    throw new TypeError('表格定位需要表格标识和对应的位置或列范围。')
  }
  return id === DOCUMENT_TABLE_VIEWPORT_COMMANDS.setScrollLeft ? { scrollLeft: input.scrollLeft! }
    : { startColumn: input.startColumn!, endColumn: input.endColumn ?? input.startColumn! }
}
interface TableViewportOwner {
  readonly host?: DocumentAuxiliaryBlockHost
  read(tableId: string): DocumentTableHorizontalViewport | null
  apply(tableId: string, change: TableViewportChange): boolean
}
const viewports = new WeakMap<OfficeStudio, Map<string, TableViewportOwner>>()
export function bindDocumentTableViewport(api: OfficeStudio, source: DocumentModel, controller: Omit<TableViewportOwner, 'host'>,
  host?: DocumentAuxiliaryBlockHost): Disposable {
  const unitId = source.id
  if (!unitId || api.isDisposed || api.getDocumentModel(unitId) !== source
    || host && host.kind !== DocHostKind.Story && host.kind !== DocHostKind.Note) return { dispose() {} }
  if (host !== undefined) validateDocumentBlockHost(host)
  const history = api.editor.history.units[unitId]
  const units = viewports.get(api) ?? new Map<string, TableViewportOwner>()
  const live = () => !api.isDisposed && api.activeDocumentId === unitId && api.editor.state.activeKind === 'document'
    && api.getDocumentModel(unitId) === source && api.editor.history.units[unitId] === history
  const owner: TableViewportOwner = {
    host: host && { ...host },
    read: tableId => live() ? controller.read(tableId) : null,
    apply: (tableId, change) => live() && controller.apply(tableId, change),
  }
  viewports.set(api, units)
  units.set(unitId, owner)
  return { dispose() {
    if (units.get(unitId) === owner) units.delete(unitId)
    if (!units.size && viewports.get(api) === units) viewports.delete(api)
  } }
}
export function getDocumentTableHorizontalViewport(api: OfficeStudio, unitId: string, tableId: string,
  host?: DocumentAuxiliaryBlockHost): DocumentTableHorizontalViewport | null {
  if (host !== undefined) validateDocumentBlockHost(host)
  const owner = viewports.get(api)?.get(unitId)
  if (!owner || !sameDocumentBlockHost(owner.host, host) || api.isDisposed || api.activeDocumentId !== unitId || api.editor.state.activeKind !== 'document') return null
  const model = api.getDocumentModel(unitId)
  if (!model) return null
  const context = { documentId: unitId, userId: api.currentUserId }
  assertDocumentPermission(model.permissionRules ?? [], context, 'view')
  const scoped = host ? documentModelForBlockHost(model, host) : model
  const block = findDocumentBlock(scoped, tableId)
  if (!block || !tableForBlock(block)) return null
  assertDocumentPermission(model.permissionRules ?? [], context, 'view', permissionTargetsForBlock(scoped, tableId))
  const state = owner.read(tableId)
  return state ? { ...state } : null
}
type DocumentTableEditor = (request: DocumentTableUiRequest) => boolean
const editors = new WeakMap<OfficeStudio, Map<string, DocumentTableEditor>>()
export function bindDocumentTableEditor(api: OfficeStudio, unitId: string, open: DocumentTableEditor): Disposable {
  const units = editors.get(api) ?? new Map<string, DocumentTableEditor>()
  editors.set(api, units); units.set(unitId, open)
  return { dispose() {
    if (units.get(unitId) === open) units.delete(unitId)
    if (!units.size && editors.get(api) === units) editors.delete(api)
  } }
}
export function clearDocumentTableEditors(api: OfficeStudio, unitId?: string): void {
  if (unitId === undefined) { editors.delete(api); viewports.delete(api) }
  else {
    const windows = viewports.get(api)
    windows?.delete(unitId)
    if (!windows?.size) viewports.delete(api)
    const units = editors.get(api); units?.delete(unitId)
    if (!units?.size) editors.delete(api)
  }
}
export function isDocumentTableUiCommand(id: string): id is DocumentTableUiCommandId {
  return tableOperations.some(command => command === id)
}
export function documentTableUiInput(raw: unknown): DocumentTableUiInput {
  assertDocumentTableRequestData(raw ?? {})
  if (raw !== undefined && (!raw || typeof raw !== 'object' || Array.isArray(raw))) throw new TypeError('表格界面命令参数必须是普通对象。')
  const input = cloneModel(raw ?? {}) as DocumentTableUiInput
  for (const key of ['unitId', 'tableId', 'expectedUserId'] as const) {
    if (input[key] !== undefined && (typeof input[key] !== 'string' || !input[key]!.trim())) throw new TypeError(`表格界面 ${key} 参数无效。`)
  }
  for (const key of ['expectedRevision', 'expectedHistoryGeneration', 'inputGeneration', 'startColumn', 'endColumn'] as const) {
    if (input[key] !== undefined && (!Number.isSafeInteger(input[key]) || input[key]! < 0)) throw new TypeError(`表格界面 ${key} 参数无效。`)
  }
  if (input.scrollLeft !== undefined && !Number.isFinite(input.scrollLeft)) throw new TypeError('表格横向位置必须是有限数值。')
  if (input.kind !== undefined && !['table', 'row', 'column', 'cell', 'header', 'type', 'move', 'background', 'border'].includes(input.kind)) {
    throw new TypeError('表格属性类型无效。')
  }
  if (input.type !== undefined && !['text', 'number', 'date', 'checkbox', 'dropdown'].includes(input.type)) throw new TypeError('表格列类型无效。')
  if (input.host !== undefined) validateDocumentBlockHost(input.host)
  if (input.range !== undefined && (!input.range || typeof input.range !== 'object' || Array.isArray(input.range)
    || ![input.range.startRow, input.range.endRow, input.range.startColumn, input.range.endColumn].every(value => Number.isSafeInteger(value) && value >= 0)
    || input.range.endRow < input.range.startRow || input.range.endColumn < input.range.startColumn)) throw new TypeError('表格属性范围无效。')
  return input
}
/** The API and modelValue-only workbench resolve the same logical table range. */
export function resolveDocumentTableUiProperties(scoped: DocumentModel, selection: DocumentSelection | undefined, raw: unknown):
  { tableId: string; range: DocumentTableCellRange; propertiesKind: DocumentTableUiPropertiesKind;
    columnType?: DocumentTableColumnTypeConfig['type']; selection: DocumentSelection } | undefined {
  const input = documentTableUiInput(raw), selected = selection && documentTableSelection(scoped, selection), tableId = input.tableId ?? selected?.blockId
  const block = tableId && findDocumentBlock(scoped, tableId), table = block && tableForBlock(block)
  if (!tableId || !table) return undefined
  const grid = documentTableGrid(table), range = input.range ?? (selected?.blockId === tableId ? {
    startRow: selected.startRow, endRow: selected.endRow, startColumn: selected.startColumn, endColumn: selected.endColumn,
  } : documentTableWholeRange(grid))
  assertDocumentTableRange(grid, range)
  const expanded = expandDocumentTableRange(grid, range)
  return { tableId, range: expanded, propertiesKind: input.kind ?? 'table', columnType: input.type,
    selection: selection ? cloneModel(selection) : createDocumentTableViewSelection(scoped, tableId, expanded, 'range') }
}
function captureTableUiTarget(api: OfficeStudio, id: string, raw: unknown) {
  if (!isDocumentTableUiCommand(id)) return undefined
  const facadeGuard = workbookCommandGuard(raw)
  facadeGuard?.()
  const input = documentTableUiInput(raw), unitId = input.unitId ?? api.activeDocumentId, source = unitId && api.getDocumentModel(unitId)
  if (!source) return undefined
  const positioning = id === DOCUMENT_TABLE_VIEWPORT_COMMANDS.setScrollLeft || id === DOCUMENT_TABLE_VIEWPORT_COMMANDS.ensureColumns
  const viewport = positioning ? viewports.get(api)?.get(unitId) : undefined
  const change = positioning ? documentTableViewportChange(id, input) : undefined
  const revision = api.getDocumentRevision(unitId), history = api.editor.history.units[unitId], historyGeneration = api.editor.history.captureSavepoint(unitId).generation
  const state = api.getDocumentInputState(unitId), session = state && cloneDocumentInputSession(state), userId = api.currentUserId
  const note = (!positioning || input.host?.kind === DocHostKind.Note) && session && !session.valid ? session.noteTable : undefined
  const host = positioning || Object.hasOwn(input, 'host') ? input.host
    : note ? note.host : session?.location.kind === DocInputKind.Body ? session.location.host : undefined
  const currentNote = () => {
    if (!note || !sameDocumentBlockHost(note.host, host) || session?.modelRevision !== revision) return false
    const resolved = resolveDocumentNoteTableFocus(source, note, { documentId: unitId, userId, oformRoles: api.getDocumentFormRoles(unitId) })
    return sameDocumentNoteTableFocus(note, resolved)
  }
  const scoped = host ? documentModelForBlockHost(source, host) : source
  const owner = editors.get(api)?.get(unitId), signature = workbookCommandParamsSignature(raw), activeId = api.activeDocumentId, activeKind = api.editor.state.activeKind
  if (input.expectedRevision !== undefined && input.expectedRevision !== revision
    || input.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== historyGeneration
    || input.expectedUserId !== undefined && input.expectedUserId !== userId
    || note && !currentNote()
    || input.inputGeneration !== undefined && (session?.generation !== input.inputGeneration || session.modelRevision !== revision
      || !note && (!session.valid || session.location.kind !== DocInputKind.Body || !sameDocumentBlockHost(session.location.host, host)))) {
    throw new RangeError('表格界面命令的文档、用户、历史或输入位置已改变。')
  }
  return { unitId, input, source, scoped, revision, historyGeneration, session, userId, host, owner, viewport, change, assertCurrent() {
    facadeGuard?.()
    documentTableUiInput(raw)
    const latest = api.getDocumentInputState(unitId)
    if (api.isDisposed || api.getDocumentModel(unitId) !== source || api.getDocumentRevision(unitId) !== revision
      || api.currentUserId !== userId || api.editor.history.units[unitId] !== history
      || api.editor.history.captureSavepoint(unitId).generation !== historyGeneration || (positioning ? viewports.get(api)?.get(unitId) !== viewport : editors.get(api)?.get(unitId) !== owner)
      || api.activeDocumentId !== activeId || api.editor.state.activeKind !== activeKind || workbookCommandParamsSignature(raw) !== signature
      || note && (!sameDocumentNoteTableFocus(note, latest?.noteTable) || !currentNote())
      || (!session ? !!latest : !latest || session.valid !== latest.valid || session.generation !== latest.generation
        || session.modelRevision !== latest.modelRevision || !sameDocumentInputLocation(session.location, latest.location))) {
      throw new RangeError('表格界面命令的文档、参数、用户、历史、选区或界面宿主已改变。')
    }
  } }
}
export function captureDocumentTableUiCommandTarget(api: OfficeStudio, id: string, raw: unknown):
  { unitId: string; assertCurrent(): void } | undefined {
  return captureTableUiTarget(api, id, raw)
}
/** UI opens retain the same table, selection and history owner; edits use the existing table commands. */
export function registerDocumentTableUiCommands(api: OfficeStudio): Disposable {
  const owners = tableOperations.map(id => api.registerCommand<unknown, boolean>(id, raw => {
    const target = captureTableUiTarget(api, id, raw)
    if (!target || api.activeDocumentId !== target.unitId || api.editor.state.activeKind !== 'document') return false
    target.assertCurrent()
    const { source, scoped, unitId, input, session, host } = target, permission = { documentId: unitId, userId: target.userId }
    assertDocumentPermission(source.permissionRules ?? [], permission, 'view')
    if (id === DOCUMENT_TABLE_VIEWPORT_COMMANDS.setScrollLeft || id === DOCUMENT_TABLE_VIEWPORT_COMMANDS.ensureColumns) {
      if (!target.viewport || !input.tableId || !sameDocumentBlockHost(target.viewport.host, host)) return false
      const block = findDocumentBlock(scoped, input.tableId), table = block && tableForBlock(block)
      if (!table) return false
      assertDocumentPermission(source.permissionRules ?? [], permission, 'view', permissionTargetsForBlock(scoped, input.tableId))
      const change = target.change
      if (!change) return false
      if ('endColumn' in change && change.endColumn >= documentTableGrid(table).columnCount) throw new RangeError('表格列范围越界。')
      target.assertCurrent()
      return target.viewport.apply(input.tableId, change)
    }
    if (!target.owner) return false
    const selection = session?.valid && session.modelRevision === target.revision && session.location.kind === DocInputKind.Body
      && sameDocumentBlockHost(session.location.host, host) ? session.location.selection : undefined
    if (session && !session.valid && session.noteTable && !documentNoteTablePropertiesMatch(session.noteTable.tableSelection, input)) return false
    const request: DocumentTableUiRequest = { kind: id === DOCUMENT_TABLE_UI_COMMANDS.properties ? 'properties' : 'toggle-toolbar',
      unitId, source, revision: target.revision, historyGeneration: target.historyGeneration, userId: target.userId,
      host: host && cloneModel(host), ...(selection && { selection: cloneModel(selection) }), inputSession: session && cloneDocumentInputSession(session),
      assertCurrent: target.assertCurrent }
    if (id === DOCUMENT_TABLE_UI_COMMANDS.properties) {
      if (session && !session.valid && session.noteTable) {
        const view = session.noteTable.tableSelection
        assertDocumentPermission(source.permissionRules ?? [], permission, 'view', permissionTargetsForTableView(scoped, view))
        target.assertCurrent()
        return target.owner({ ...request, tableId: view.tableId, range: cloneModel(view.range),
          propertiesKind: input.kind ?? 'table', columnType: input.type })
      }
      const properties = resolveDocumentTableUiProperties(scoped, selection, input)
      if (!properties) return false
      Object.assign(request, properties)
      assertDocumentPermission(source.permissionRules ?? [], permission, 'view', permissionTargetsForTableView(scoped,
        { tableId: properties.tableId, range: properties.range, kind: 'range' }))
    } else {
      const alias = id === DOCUMENT_TABLE_UI_COMMANDS.floatingToolbar ? DOCUMENT_TABLE_UI_COMMANDS.legacyFloatingToolbar : DOCUMENT_TABLE_UI_COMMANDS.floatingToolbar
      if (api.getCommandDisabledReasons(alias, unitId).length) return false
    }
    target.assertCurrent()
    return target.owner(request)
  }))
  return { dispose() { for (const owner of owners) owner.dispose() } }
}
