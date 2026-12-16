import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import type { CellRange, WorkbookModel } from '../domain/model.ts'
import type { PivotChartTableReference } from '../features/pivot/services/pivot-chart-api-types.ts'
import type { PivotTableSourceInput } from '../features/pivot/services/pivot-engine.ts'
import type { PivotChartCreationMode } from '../features/pivot/services/pivot-chart-panel-state.ts'
import { readPivotChartMenuSource } from '../features/pivot/services/pivot-chart-menu-source.ts'
import { getPivotChartReport } from '../features/pivot/services/pivot-chart-engine.ts'
import { canViewPivotChartPanelSource } from '../features/pivot/services/pivot-chart-panel-state.ts'
import { canEditWorksheetProtection, canViewProtectedRanges, canViewWorksheetProtection } from '../features/sheet-protection/range-protection.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'

/** Fixed 1.6.3 UI commands. The existing open-pivot-chart operation remains an
 * authoring-draft entry; this menu command publishes content before opening it. */
export const SHEET_PIVOT_CHART_UI_COMMANDS = Object.freeze({
  insert: 'sheet.command.menu-insert-pivot-chart',
  selectPivotTableRange: 'sheet.operation.open-pivot-table-range-selector-panel',
  openPanel: 'sheet.operation.open-pivot-chart-panel',
})
export type SheetPivotChartUiCommandId = typeof SHEET_PIVOT_CHART_UI_COMMANDS[keyof typeof SHEET_PIVOT_CHART_UI_COMMANDS]
export interface SheetPivotChartUiInput {
  /** The source menu's sole parameter. Existing reports take priority over it. */
  mode?: PivotChartCreationMode
  /** Optional project targeting and optimistic ownership fields. */
  unitId?: string
  subUnitId?: string
  sheetId?: string
  hostId?: string
  expectedRevision?: number
  expectedHistoryGeneration?: number
  expectedUserId?: string
  pivotChartId?: string
  fieldId?: string
  /** An explicit source for the pivot-table selector, such as a right-click outside the current selection. */
  sourceRange?: CellRange
}
export interface SheetPivotChartUiRequest {
  commandId: SheetPivotChartUiCommandId
  unitId: string
  sheetId: string
  mode?: PivotChartCreationMode
  source: WorkbookModel
  sourceRangeInfo: PivotTableSourceInput
  pivotTableRef?: PivotChartTableReference
  revision: number
  historyGeneration: number
  navigationGeneration: number
  userId: string
  hostId: string
  pivotChartId?: string
  fieldId?: string
  /** Before the first content publication, includes the original invocation guard. */
  assertCurrent(): void
  /** After the known content command, keeps the original UI/history/user owner.
   * A different destination permits the one expected sheet activation. */
  assertHostCurrent(sheetId?: string): void
}
export type SheetPivotChartUiResult = boolean | PivotChartTableReference
export interface SheetPivotChartUiHostOptions {
  id: string
  active(): boolean
  focused(): boolean
  run(request: SheetPivotChartUiRequest): SheetPivotChartUiResult | Promise<SheetPivotChartUiResult>
}
interface SheetPivotChartUiHost extends SheetPivotChartUiHostOptions { unitId: string }
const hosts = new WeakMap<OfficeStudio, Set<SheetPivotChartUiHost>>()

export function bindSheetPivotChartUiHost(api: OfficeStudio, unitId: string, options: SheetPivotChartUiHostOptions): Disposable {
  if (api.isDisposed || !unitId.trim() || !options.id.trim()) throw new Error('透视图界面宿主无效。')
  const entries = hosts.get(api) ?? new Set<SheetPivotChartUiHost>()
  if ([...entries].some(host => host.unitId === unitId && host.id === options.id)) throw new Error('透视图界面宿主 ID 已注册。')
  const host = { ...options, unitId }; entries.add(host); hosts.set(api, entries)
  return { dispose() { entries.delete(host); if (!entries.size && hosts.get(api) === entries) hosts.delete(api) } }
}
export function clearSheetPivotChartUiHosts(api: OfficeStudio, unitId?: string): void {
  if (unitId === undefined) { hosts.delete(api); return }
  const entries = hosts.get(api)
  if (!entries) return
  for (const host of entries) if (host.unitId === unitId) entries.delete(host)
  if (!entries.size) hosts.delete(api)
}
export function isSheetPivotChartUiCommand(id: string): id is SheetPivotChartUiCommandId {
  return Object.values(SHEET_PIVOT_CHART_UI_COMMANDS).some(command => command === id)
}
export function sheetPivotChartUiInput(raw: unknown): SheetPivotChartUiInput {
  if (raw === undefined) return {}
  if (!raw || typeof raw !== 'object' || Array.isArray(raw) || ![Object.prototype, null].includes(Object.getPrototypeOf(raw))
    || Object.getOwnPropertySymbols(raw).length || Object.values(Object.getOwnPropertyDescriptors(raw)).some(field => !('value' in field))) {
    throw new TypeError('透视图界面命令参数必须是普通数据对象。')
  }
  workbookCommandParamsSignature(raw)
  const input = raw as SheetPivotChartUiInput
  if (input.mode !== undefined && input.mode !== 'withPivotTable' && input.mode !== 'chartOnly') throw new TypeError('透视图创建方式无效。')
  for (const key of ['unitId', 'subUnitId', 'sheetId', 'hostId', 'expectedUserId', 'pivotChartId', 'fieldId'] as const) {
    if (input[key] !== undefined && (typeof input[key] !== 'string' || !input[key]!.trim())) throw new TypeError(`透视图界面 ${key} 参数无效。`)
  }
  for (const key of ['expectedRevision', 'expectedHistoryGeneration'] as const) {
    if (input[key] !== undefined && (!Number.isSafeInteger(input[key]) || input[key]! < 0)) throw new RangeError(`透视图界面 ${key} 参数无效。`)
  }
  if (input.sourceRange !== undefined) {
    const range = input.sourceRange
    if (!range || ![range.startRow, range.endRow, range.startCol, range.endCol].every(value => Number.isSafeInteger(value) && value >= 0)
      || range.startRow > range.endRow || range.startCol > range.endCol) throw new RangeError('透视表来源范围无效。')
  }
  if (input.subUnitId !== undefined && input.sheetId !== undefined && input.subUnitId !== input.sheetId) throw new TypeError('透视图界面的工作表目标不一致。')
  return input
}
function resolveHost(api: OfficeStudio, unitId: string, input: SheetPivotChartUiInput): SheetPivotChartUiHost | undefined {
  const entries = [...hosts.get(api) ?? []].filter(host => host.unitId === unitId && host.active())
  if (input.hostId !== undefined) return entries.find(host => host.id === input.hostId)
  if (entries.length === 1) return entries[0]
  const focused = entries.filter(host => host.focused())
  return focused.length === 1 ? focused[0] : undefined
}
function captureTarget(api: OfficeStudio, commandId: string, raw: unknown) {
  if (!isSheetPivotChartUiCommand(commandId)) return
  const input = sheetPivotChartUiInput(raw), unitId = input.unitId ?? api.activeWorkbookId, source = unitId && api.getWorkbookModel(unitId)
  if (!source) return
  const sheetId = input.subUnitId ?? input.sheetId ?? source.activeSheetId, sheet = source.sheets.find(item => item.id === sheetId),
    selection = api.getSelectionState(unitId, sheetId)
  if (!sheet || !selection) return
  const explicit = input.sourceRange
  if (explicit && (commandId !== SHEET_PIVOT_CHART_UI_COMMANDS.selectPivotTableRange
    || explicit.endRow >= (sheet.rowCount ?? 1_048_576) || explicit.endCol >= (sheet.columnCount ?? 16_384))) throw new RangeError('透视表来源范围与工作表目标不一致。')
  const menuSelection = explicit ? { ranges: [explicit] } : { primary: selection.primary,
    ranges: selection.ranges.map(range => ({ startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn })) }
  const menuSource = readPivotChartMenuSource(source, sheetId, menuSelection)
  const chart = commandId === SHEET_PIVOT_CHART_UI_COMMANDS.openPanel ? source.charts?.find(item => item.id === input.pivotChartId
    && item.sheetId === sheetId && (item.pivotTableId || item.ownedPivot)) : undefined
  if (commandId === SHEET_PIVOT_CHART_UI_COMMANDS.openPanel && !chart || !menuSource && !chart) return
  const report = chart ? getPivotChartReport(source, chart) : undefined
  if (chart && !report) return
  const range = menuSource?.range ?? { startRow: report!.source.range.startRow, endRow: report!.source.range.endRow,
    startCol: report!.source.range.startCol, endCol: report!.source.range.endCol }
  const sourceRangeInfo = menuSource?.sourceRangeInfo ?? { unitId, subUnitId: report!.source.subUnitId,
    sheetName: report!.source.sheetName, range: { startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol } }
  const activeWorkbookId = api.activeWorkbookId, activeKind = api.editor.state.activeKind
  const revision = api.getWorkbookRevision(unitId), historyGeneration = api.editor.history.captureSavepoint(unitId).generation,
    history = api.editor.history.units[unitId], userId = api.currentUserId, owner = resolveHost(api, unitId, input),
    navigationGeneration = api.workbenchNavigationGeneration, signature = workbookCommandParamsSignature(raw),
    selectionSignature = workbookCommandParamsSignature(selection), contentSignature = JSON.stringify(source), guard = workbookCommandGuard(raw)
  if (input.expectedRevision !== undefined && input.expectedRevision !== revision
    || input.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== historyGeneration
    || input.expectedUserId !== undefined && input.expectedUserId !== userId) throw new RangeError('透视图界面命令的用户或版本已更改。')
  const assertHostCurrent = (destinationSheetId = sheetId): void => {
    const latest = sheetPivotChartUiInput(raw)
    // Unchanged inactive targets are rejected by the handler. A focus change
    // during BeforeCommandExecute must still invalidate the captured request.
    if (api.isDisposed || api.activeWorkbookId !== activeWorkbookId || api.editor.state.activeKind !== activeKind
      || api.workbenchNavigationGeneration !== navigationGeneration + (destinationSheetId === sheetId ? 0 : 1) || api.currentUserId !== userId
      || api.editor.history.units[unitId] !== history || api.editor.history.captureSavepoint(unitId).generation !== historyGeneration
      || api.getWorkbookModel(unitId)?.activeSheetId !== destinationSheetId
      || (latest.unitId ?? api.activeWorkbookId) !== unitId || resolveHost(api, unitId, latest) !== owner
      || workbookCommandParamsSignature(raw) !== signature) throw new RangeError('透视图命令的参数、用户、历史或工作台已更改。')
  }
  return { owner, range, chart, report, request: { commandId, unitId, sheetId, mode: input.mode, source,
    sourceRangeInfo, pivotChartId: input.pivotChartId, fieldId: input.fieldId, ...(menuSource?.pivotTable ? { pivotTableRef: {
      unitId, subUnitId: menuSource.pivotTable.anchor.subUnitId, pivotTableId: menuSource.pivotTable.id } } : {}),
    revision, historyGeneration, userId, navigationGeneration, hostId: owner?.id ?? '', assertHostCurrent,
    assertCurrent() {
      guard?.(); assertHostCurrent()
      const latest = sheetPivotChartUiInput(raw)
      if (api.getWorkbookModel(unitId) !== source || api.getWorkbookRevision(unitId) !== revision || JSON.stringify(source) !== contentSignature
        || source.sheets.find(item => item.id === sheetId) !== sheet || source.activeSheetId !== sheetId
        || (latest.subUnitId ?? latest.sheetId ?? source.activeSheetId) !== sheetId
        || workbookCommandParamsSignature(api.getSelectionState(unitId, sheetId)) !== selectionSignature) {
        throw new RangeError('透视图命令的内容、选区或来源已更改。')
      }
    },
  } satisfies SheetPivotChartUiRequest }
}
export function captureSheetPivotChartUiCommandTarget(api: OfficeStudio, commandId: string, raw: unknown):
  { unitId: string; assertCurrent(): void } | undefined {
  return captureTarget(api, commandId, raw)?.request
}
export function registerSheetPivotChartUiCommands(api: OfficeStudio): Disposable {
  const registrations = Object.values(SHEET_PIVOT_CHART_UI_COMMANDS).map(commandId => api.registerCommand<SheetPivotChartUiInput | undefined, SheetPivotChartUiResult>(
    commandId, async raw => {
      const target = captureTarget(api, commandId, raw)
      if (!target?.owner || api.activeWorkbookId !== target.request.unitId || api.editor.state.activeKind !== 'workbook') return false
      const request = target.request, sheet = request.source.sheets.find(item => item.id === request.sheetId)!
      request.assertCurrent()
      if (commandId === SHEET_PIVOT_CHART_UI_COMMANDS.openPanel) {
        if (!target.chart || !target.report || !canViewPivotChartPanelSource(request.source, target.report, request.sheetId,
          target.chart, request.userId, !!target.chart.pivotTableId)) return false
        return target.owner.run(request)
      }
      if (api.isReadOnly) return false
      if (!canViewWorksheetProtection(sheet, request.userId) || !canViewProtectedRanges(sheet, [target.range], request.userId)
        || !canEditWorksheetProtection(sheet, request.userId)) return false
      if (commandId === SHEET_PIVOT_CHART_UI_COMMANDS.insert && (api.getCommandDisabledReasons('sheet.command.add-pivot-chart', request.unitId).length
        || !request.pivotTableRef && request.mode === 'withPivotTable'
          && api.getCommandDisabledReasons(SHEET_PIVOT_CHART_UI_COMMANDS.selectPivotTableRange, request.unitId).length)) return false
      request.assertCurrent()
      return target.owner.run(request)
    }, { asynchronous: true }))
  return { dispose() { registrations.forEach(registration => registration.dispose()); clearSheetPivotChartUiHosts(api) } }
}
