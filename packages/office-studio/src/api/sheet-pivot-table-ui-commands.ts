import { isVisibleSheetGrid } from '../features/sheet-workbench/sheet-worksheet-visibility.ts'
import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import type { PivotTableModel, WorkbookModel } from '../domain/model.ts'
import { assertPivotReportEditPermission, assertPivotReportReadPermission } from '../features/pivot/services/pivot-report-permissions.ts'
import { pivotTableFilterAtCell, pivotTableFilterCellAvailable } from '../features/pivot/services/pivot-table-report-layout.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'

/** Fixed 1.6.3 report sidebar operation; content editing uses the existing pivot commands. */
export const SHEET_PIVOT_TABLE_UI_COMMANDS = Object.freeze({ openPanel: 'sheet.operation.open-pivot-table-panel',
  openFilter: 'sheet.operation.open-pivot-table-filter-panel' })
export type SheetPivotTableUiCommandId = typeof SHEET_PIVOT_TABLE_UI_COMMANDS[keyof typeof SHEET_PIVOT_TABLE_UI_COMMANDS]
export interface SheetPivotTableUiInput {
  pivotTableId?: string
  unitId?: string
  subUnitId?: string
  sheetId?: string
  hostId?: string
  expectedRevision?: number
  expectedHistoryGeneration?: number
  expectedUserId?: string
  row?: number
  col?: number
  tableFieldId?: string
}
export interface SheetPivotTableFilterUiRequest extends SheetPivotTableUiRequest {
  row: number
  col: number
  tableFieldId: string
}
export interface SheetPivotTableUiRequest {
  commandId: SheetPivotTableUiCommandId
  unitId: string
  sheetId: string
  pivotTableId: string
  source: WorkbookModel
  report: PivotTableModel
  revision: number
  historyGeneration: number
  navigationGeneration: number
  userId: string
  hostId: string
  assertCurrent(): void
}
export interface SheetPivotTableUiHostOptions {
  id: string
  active(): boolean
  focused(): boolean
  open(request: SheetPivotTableUiRequest): boolean
  openFilter?(request: SheetPivotTableFilterUiRequest): boolean
}
interface SheetPivotTableUiHost extends SheetPivotTableUiHostOptions { unitId: string }
const hosts = new WeakMap<OfficeStudio, Set<SheetPivotTableUiHost>>()

export function bindSheetPivotTableUiHost(api: OfficeStudio, unitId: string, options: SheetPivotTableUiHostOptions): Disposable {
  if (api.isDisposed || !unitId.trim() || !options.id.trim()) throw new Error('透视表界面宿主无效。')
  const entries = hosts.get(api) ?? new Set<SheetPivotTableUiHost>()
  if ([...entries].some(host => host.unitId === unitId && host.id === options.id)) throw new Error('透视表界面宿主 ID 已注册。')
  const host = { ...options, unitId }; entries.add(host); hosts.set(api, entries)
  return { dispose() { entries.delete(host); if (!entries.size && hosts.get(api) === entries) hosts.delete(api) } }
}
export function clearSheetPivotTableUiHosts(api: OfficeStudio, unitId?: string): void {
  if (unitId === undefined) { hosts.delete(api); return }
  const entries = hosts.get(api)
  if (!entries) return
  for (const host of entries) if (host.unitId === unitId) entries.delete(host)
  if (!entries.size) hosts.delete(api)
}
export function isSheetPivotTableUiCommand(id: string): id is SheetPivotTableUiCommandId {
  return (Object.values(SHEET_PIVOT_TABLE_UI_COMMANDS) as readonly string[]).includes(id)
}
export function sheetPivotTableUiInput(raw: unknown): SheetPivotTableUiInput {
  if (raw === undefined) return {}
  if (!raw || typeof raw !== 'object' || Array.isArray(raw) || ![Object.prototype, null].includes(Object.getPrototypeOf(raw))
    || Object.getOwnPropertySymbols(raw).length || Object.values(Object.getOwnPropertyDescriptors(raw)).some(field => !('value' in field))) {
    throw new TypeError('透视表界面命令参数必须是普通数据对象。')
  }
  workbookCommandParamsSignature(raw)
  const input = raw as SheetPivotTableUiInput
  for (const key of ['pivotTableId', 'unitId', 'subUnitId', 'sheetId', 'hostId', 'expectedUserId', 'tableFieldId'] as const) {
    if (input[key] !== undefined && (typeof input[key] !== 'string' || !input[key]!.trim())) throw new TypeError(`透视表界面 ${key} 参数无效。`)
  }
  for (const key of ['expectedRevision', 'expectedHistoryGeneration'] as const) {
    if (input[key] !== undefined && (!Number.isSafeInteger(input[key]) || input[key]! < 0)) throw new RangeError(`透视表界面 ${key} 参数无效。`)
  }
  for (const [key, maximum] of [['row', 1_048_575], ['col', 16_383]] as const) {
    if (input[key] !== undefined && (!Number.isSafeInteger(input[key]) || input[key]! < 0 || input[key]! > maximum)) {
      throw new RangeError(`透视字段筛选 ${key} 参数无效。`)
    }
  }
  if ((input.row === undefined) !== (input.col === undefined)) throw new TypeError('透视字段筛选的行列坐标必须同时提供。')
  if (input.subUnitId !== undefined && input.sheetId !== undefined && input.subUnitId !== input.sheetId) throw new TypeError('透视表界面的工作表目标不一致。')
  return input
}
function resolveHost(api: OfficeStudio, unitId: string, input: SheetPivotTableUiInput): SheetPivotTableUiHost | undefined {
  const entries = [...hosts.get(api) ?? []].filter(host => host.unitId === unitId && host.active())
  if (input.hostId !== undefined) return entries.find(host => host.id === input.hostId)
  if (entries.length === 1) return entries[0]
  const focused = entries.filter(host => host.focused())
  return focused.length === 1 ? focused[0] : undefined
}
function captureTarget(api: OfficeStudio, commandId: string, raw: unknown) {
  if (!isSheetPivotTableUiCommand(commandId) || api.isDisposed) return
  const input = sheetPivotTableUiInput(raw), unitId = input.unitId ?? api.activeWorkbookId
  const filter = commandId === SHEET_PIVOT_TABLE_UI_COMMANDS.openFilter
  if (!unitId || (filter ? input.row === undefined || input.col === undefined : !input.pivotTableId)) return
  const source = api.getWorkbookModel(unitId), sheetId = input.subUnitId ?? input.sheetId ?? source?.activeSheetId
  const sheet = source?.sheets.find(item => item.id === sheetId && isVisibleSheetGrid(item))
  const candidates = source?.pivotTables?.filter(item => item.anchor.subUnitId === sheetId
    && (input.pivotTableId === undefined || item.id === input.pivotTableId)) ?? []
  const matches = filter ? candidates.flatMap(report => {
    const cell = pivotTableFilterAtCell(report, input.row!, input.col!, input.tableFieldId)
    return cell && pivotTableFilterCellAvailable(cell, sheet?.cells[`${cell.row}:${cell.col}`]?.metadata, report.id) ? [{ report, cell }] : []
  }) : []
  const report = filter ? matches.length === 1 ? matches[0]!.report : undefined : candidates.find(item => item.id === input.pivotTableId)
  const filterCell = matches.length === 1 ? matches[0]!.cell : undefined
  if (!source || !sheet || !sheetId || !report) return
  const revision = api.getWorkbookRevision(unitId), history = api.editor.history.units[unitId],
    historyGeneration = api.editor.history.captureSavepoint(unitId).generation, userId = api.currentUserId,
    navigationGeneration = api.workbenchNavigationGeneration, owner = resolveHost(api, unitId, input),
    signature = workbookCommandParamsSignature(raw), selection = workbookCommandParamsSignature(api.getSelectionState(unitId, sheetId)),
    content = JSON.stringify(source), guard = workbookCommandGuard(raw)
  if (input.expectedRevision !== undefined && input.expectedRevision !== revision
    || input.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== historyGeneration
    || input.expectedUserId !== undefined && input.expectedUserId !== userId) throw new RangeError('透视表界面命令的用户或版本已更改。')
  const request: SheetPivotTableUiRequest | SheetPivotTableFilterUiRequest = { commandId, unitId, sheetId, pivotTableId: report.id, source, report,
    ...(filterCell ? { row: filterCell.row, col: filterCell.col, tableFieldId: filterCell.field.id } : {}),
    revision, historyGeneration, navigationGeneration, userId, hostId: owner?.id ?? '',
    assertCurrent() {
      guard?.()
      const latest = sheetPivotTableUiInput(raw)
      if (api.isDisposed || api.activeWorkbookId !== unitId || api.editor.state.activeKind !== 'workbook'
        || api.workbenchNavigationGeneration !== navigationGeneration || api.currentUserId !== userId
        || api.editor.history.units[unitId] !== history || api.editor.history.captureSavepoint(unitId).generation !== historyGeneration
        || api.getWorkbookModel(unitId) !== source || api.getWorkbookRevision(unitId) !== revision || JSON.stringify(source) !== content
        || source.activeSheetId !== sheetId || source.sheets.find(item => item.id === sheetId) !== sheet
        || source.pivotTables?.find(item => item.id === report.id) !== report
        || (latest.unitId ?? api.activeWorkbookId) !== unitId || (latest.subUnitId ?? latest.sheetId ?? source.activeSheetId) !== sheetId
        || (latest.pivotTableId !== undefined && latest.pivotTableId !== report.id) || resolveHost(api, unitId, latest) !== owner
        || filter && (!filterCell || pivotTableFilterAtCell(report, latest.row!, latest.col!, latest.tableFieldId)?.field !== filterCell.field
          || !pivotTableFilterCellAvailable(filterCell, sheet.cells[`${filterCell.row}:${filterCell.col}`]?.metadata, report.id))
        || workbookCommandParamsSignature(raw) !== signature
        || workbookCommandParamsSignature(api.getSelectionState(unitId, sheetId)) !== selection) {
        throw new RangeError('透视表界面命令的内容、选区、用户或工作台已更改。')
      }
    } }
  return { owner, request }
}
export function captureSheetPivotTableUiCommandTarget(api: OfficeStudio, commandId: string, raw: unknown):
  { unitId: string; assertCurrent(): void } | undefined {
  return captureTarget(api, commandId, raw)?.request
}
export function registerSheetPivotTableUiCommands(api: OfficeStudio): Disposable {
  const registrations = Object.values(SHEET_PIVOT_TABLE_UI_COMMANDS).map(commandId =>
    api.registerCommand<SheetPivotTableUiInput | undefined, boolean>(commandId, raw => {
    const target = captureTarget(api, commandId, raw)
    if (!target?.owner) return false
    target.request.assertCurrent()
    try {
      if (commandId === SHEET_PIVOT_TABLE_UI_COMMANDS.openFilter) {
        if (api.isReadOnly) return false
        assertPivotReportEditPermission(target.request.source, target.request.report, target.request.userId)
      } else assertPivotReportReadPermission(target.request.source, target.request.report, target.request.userId)
    }
    catch { return false }
    return commandId === SHEET_PIVOT_TABLE_UI_COMMANDS.openFilter
      ? target.owner.openFilter?.(target.request as SheetPivotTableFilterUiRequest) ?? false : target.owner.open(target.request)
  }))
  return { dispose() { registrations.forEach(registration => registration.dispose()); clearSheetPivotTableUiHosts(api) } }
}
