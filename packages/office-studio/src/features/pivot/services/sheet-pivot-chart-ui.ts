import { isVisibleSheetGrid } from '../../sheet-workbench/sheet-worksheet-visibility.ts'
import type { OfficeStudio } from '../../../api/office-studio.ts'
import { bindWorkbookCommandGuard } from '../../../api/workbook-command-guards.ts'
import { randomId } from '../../../api/model-utils.ts'
import { SHEET_PIVOT_CHART_UI_COMMANDS, type SheetPivotChartUiInput, type SheetPivotChartUiRequest } from '../../../api/sheet-pivot-chart-ui-commands.ts'
import type { CellRange, SpreadsheetSheet, WorkbookModel } from '../../../domain/model.ts'
import { cloneModel } from '../../../domain/serialization.ts'
import { gridViewportHeaders, type GridViewport } from '../../../rendering/spreadsheet/layout.ts'
import { parseSheetA1Range, splitSheetA1Reference } from '../../sheet-workbench/sheet-a1-reference.ts'
import { expandSheetContinuousRange } from '../../sheet-workbench/sheet-continuous-range.ts'
import { sheetRangesIntersect } from '../../sheet-workbench/sheet-range-command.ts'
import { canEditProtectedRanges, canEditWorksheetProtection, canViewProtectedRanges, canViewWorksheetProtection } from '../../sheet-protection/range-protection.ts'
import { PIVOT_CHART_COMMANDS, type PivotChartInfo, type PivotChartTableReference } from './pivot-chart-api-types.ts'
import { PIVOT_TABLE_COMMANDS } from './pivot-report-api-types.ts'
import type { PivotTableAnchorInput, PivotTableSourceInput } from './pivot-engine.ts'
import { pivotRangeAddress } from './pivot-panel-state.ts'

export interface SheetPivotTableInsertDraft {
  sourceReference: string
  positionType: 'new' | 'existing'
  positionReference: string
}
export interface SheetPivotTableInsertPlan {
  source: PivotTableSourceInput
  sourceRange: CellRange
  positionType: SheetPivotTableInsertDraft['positionType']
  targetSheetId?: string
  targetRange?: CellRange
}
export interface SheetPivotChartInsertHost {
  choosePivotTableDestination(request: SheetPivotChartUiRequest, draft: SheetPivotTableInsertDraft,
    submit: (draft: SheetPivotTableInsertDraft) => Promise<PivotChartTableReference | false>): Promise<PivotChartTableReference | false>
  refresh(): void
  activateSheet(sheetId: string): boolean
  viewport(sheetId: string): GridViewport | undefined
  newSheetName(): string
  openPanel(request: SheetPivotChartUiRequest, input: SheetPivotChartUiInput, assertCurrent: () => void): Promise<boolean>
}

function reference(sheet: SpreadsheetSheet, range: CellRange): string {
  return `'${sheet.name.replaceAll("'", "''")}'!${pivotRangeAddress(range)}`
}
export function createSheetPivotTableInsertDraft(request: Pick<SheetPivotChartUiRequest, 'source' | 'sourceRangeInfo'> & { userId?: string }): SheetPivotTableInsertDraft {
  const info = request.sourceRangeInfo, sheet = request.source.sheets.find(item => item.id === info.subUnitId)
  if (!sheet) throw new Error('数据透视表来源工作表已被删除。')
  const input = { startRow: info.range.startRow, endRow: info.range.endRow, startCol: info.range.startColumn, endCol: info.range.endColumn }
  const singleCell = input.startRow === input.endRow && input.startCol === input.endCol || sheet.mergedRanges.some(range =>
    range.startRow === input.startRow && range.endRow === input.endRow && range.startCol === input.startCol && range.endCol === input.endCol)
  const expanded = singleCell ? expandSheetContinuousRange(sheet, input) : input
  const range = request.userId !== undefined && !canViewProtectedRanges(sheet, [expanded], request.userId) ? input : expanded
  return { sourceReference: reference(sheet, range), positionType: 'new', positionReference: '' }
}
function readReference(workbook: WorkbookModel, sheetId: string, value: string): { sheet: SpreadsheetSheet; range: CellRange } {
  const split = splitSheetA1Reference(value), sheet = workbook.sheets.find(item => split.sheetName === undefined ? item.id === sheetId : item.name === split.sheetName)
  if (!sheet || !isVisibleSheetGrid(sheet)) throw new Error('指定工作表不可用。')
  const range = parseSheetA1Range(split.reference, sheet)
  return { sheet, range: { startRow: range.startRow, endRow: range.endRow, startCol: range.startColumn, endCol: range.endColumn } }
}
/** Advisory validation follows the fixed range-selector form. Actual output,
 * overlap, protection and native-file changes remain in the content command. */
export function prepareSheetPivotTableInsert(workbook: WorkbookModel, sheetId: string, draft: SheetPivotTableInsertDraft,
  userId: string): SheetPivotTableInsertPlan {
  if (!workbook.id || draft.positionType !== 'new' && draft.positionType !== 'existing') throw new TypeError('透视表放置方式无效。')
  const source = readReference(workbook, sheetId, draft.sourceReference), range = source.range
  if (!canViewWorksheetProtection(source.sheet, userId) || !canViewProtectedRanges(source.sheet, [range], userId)) throw new Error('当前用户无法查看数据源范围。')
  if (range.endRow <= range.startRow) throw new RangeError('数据源范围需要包含标题行和至少一行数据。')
  if (!Object.values(source.sheet.cells).some(cell => cell.row >= range.startRow && cell.row <= range.endRow
    && cell.col >= range.startCol && cell.col <= range.endCol)) throw new RangeError('数据源范围为空。')
  const sourceInfo: PivotTableSourceInput = { unitId: workbook.id, subUnitId: source.sheet.id, sheetName: source.sheet.name,
    range: { startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol } }
  if (draft.positionType === 'new') {
    if (workbook.nativeProtection?.flags.structure) throw new Error('工作簿结构保护不允许创建工作表。')
    return { source: sourceInfo, sourceRange: range, positionType: 'new' }
  }
  const target = readReference(workbook, sheetId, draft.positionReference), anchor = { startRow: target.range.startRow, endRow: target.range.startRow,
    startCol: target.range.startCol, endCol: target.range.startCol }
  if (target.sheet.id === source.sheet.id && sheetRangesIntersect(range, target.range)) throw new RangeError('放置区域不能与数据源范围重叠。')
  if (!canViewWorksheetProtection(target.sheet, userId) || !canViewProtectedRanges(target.sheet, [anchor], userId)
    || !canEditWorksheetProtection(target.sheet, userId) || !canEditProtectedRanges(target.sheet, [anchor], userId)) throw new Error('当前用户无法编辑放置位置。')
  return { source: sourceInfo, sourceRange: range, positionType: 'existing', targetSheetId: target.sheet.id, targetRange: target.range }
}
function assertPublication(studio: OfficeStudio, request: SheetPivotChartUiRequest, revision: number, sheetId: string): WorkbookModel {
  request.assertHostCurrent(sheetId)
  const model = studio.getWorkbookModel(request.unitId)
  if (!model || studio.getWorkbookRevision(request.unitId) !== revision) throw new RangeError('透视内容发布后工作簿已更改。')
  return model
}
export async function insertSheetPivotTableFromRangeSelector(studio: OfficeStudio, request: SheetPivotChartUiRequest,
  host: SheetPivotChartInsertHost): Promise<PivotChartTableReference | false> {
  request.assertCurrent()
  return host.choosePivotTableDestination(request, createSheetPivotTableInsertDraft(request), async draft => {
    request.assertCurrent()
    const plan = prepareSheetPivotTableInsert(request.source, request.sheetId, draft, request.userId), pivotTableId = randomId('pivot'),
      destinationId = plan.targetSheetId ?? randomId('sheet'), commandId = plan.positionType === 'new' ? PIVOT_TABLE_COMMANDS.addOnNewSheet : 'sheet.command.add-pivot-table'
    if (studio.getCommandDisabledReasons(commandId, request.unitId).length) return false
    const anchor: PivotTableAnchorInput = { unitId: request.unitId, subUnitId: destinationId,
      row: plan.targetRange?.startRow ?? 0, col: plan.targetRange?.startCol ?? 0 }
    const input = bindWorkbookCommandGuard({ unitId: request.unitId, pivotTableId, source: cloneModel(plan.source), anchor,
      ...(plan.positionType === 'new' ? { sheetName: host.newSheetName() } : {}), host: 'workbench' as const, hostSheetId: request.sheetId,
      expectedRevision: request.revision, expectedHistoryGeneration: request.historyGeneration,
      expectedNavigationGeneration: request.navigationGeneration, expectedUserId: request.userId }, request.assertCurrent)
    if (!await studio.executeCommand<typeof input, boolean>(commandId, input)) return false
    const current = studio.getWorkbookModel(request.unitId), expectedActiveSheet = plan.positionType === 'new' ? destinationId : request.sheetId
    if (!current || current.activeSheetId !== expectedActiveSheet) throw new RangeError('透视表创建后的工作表目标已更改。')
    assertPublication(studio, request, request.revision + 1, expectedActiveSheet)
    const report = current.pivotTables?.find(item => item.id === pivotTableId && item.anchor.subUnitId === destinationId)
    if (!report || report.anchor.row !== anchor.row || report.anchor.col !== anchor.col) throw new Error('透视表创建未返回对应报告。')
    host.refresh()
    if (current.activeSheetId !== destinationId && !host.activateSheet(destinationId)) throw new Error('无法激活透视表所在工作表。')
    assertPublication(studio, request, request.revision + 1, destinationId)
    return { unitId: request.unitId, subUnitId: destinationId, pivotTableId }
  })
}
export const SHEET_PIVOT_CHART_INSERT_SIZE = Object.freeze({ width: 468, height: 369 })
export function sheetPivotChartInsertPosition(viewport?: GridViewport): { x: number; y: number } {
  const headers = viewport ? gridViewportHeaders(viewport) : { width: 0, height: 0 }
  if (!viewport || ![viewport.width, viewport.height, viewport.scrollLeft, viewport.scrollTop, viewport.zoom,
    headers.width, headers.height].every(Number.isFinite) || viewport.zoom <= 0
    || viewport.width <= headers.width || viewport.height <= headers.height) return { x: 200, y: 200 }
  const width = (viewport.width - headers.width) / viewport.zoom, height = (viewport.height - headers.height) / viewport.zoom
  return { x: Math.max(0, Math.round(viewport.scrollLeft / viewport.zoom + (width - SHEET_PIVOT_CHART_INSERT_SIZE.width) / 2)),
    y: Math.max(0, Math.round(viewport.scrollTop / viewport.zoom + (height - SHEET_PIVOT_CHART_INSERT_SIZE.height) / 2)) }
}
export function sheetPivotChartMenuInfo(request: Pick<SheetPivotChartUiRequest, 'sourceRangeInfo'>,
  reference?: PivotChartTableReference, viewport?: GridViewport): PivotChartInfo {
  return { type: 'column', title: '', size: { ...SHEET_PIVOT_CHART_INSERT_SIZE }, position: sheetPivotChartInsertPosition(viewport),
    legend: { visible: true, position: 'right' }, source: reference ? { kind: 'pivotTable', pivotTableRef: { ...reference } }
      : { kind: 'range', sourceRangeInfo: cloneModel(request.sourceRangeInfo) } }
}
/** Mirrors menu -> optional range-selector/table command -> chart content ->
 * existing-chart panel. It deliberately retains the separate authoring draft. */
export async function insertSheetPivotChartFromMenu(studio: OfficeStudio, request: SheetPivotChartUiRequest,
  host: SheetPivotChartInsertHost): Promise<boolean> {
  request.assertCurrent()
  let reference = request.pivotTableRef, revision = request.revision, sheetId = request.sheetId
  if (!reference && request.mode === 'withPivotTable') {
    const params = bindWorkbookCommandGuard({ unitId: request.unitId, subUnitId: request.sheetId, hostId: request.hostId }, request.assertCurrent)
    const result = await studio.executeCommand<typeof params, PivotChartTableReference | false>(SHEET_PIVOT_CHART_UI_COMMANDS.selectPivotTableRange, params)
    if (!result) return false
    if (typeof result !== 'object' || result.unitId !== request.unitId || !result.subUnitId || !result.pivotTableId) throw new Error('透视表选择器返回的来源无效。')
    reference = result; revision += 1; sheetId = result.subUnitId
  }
  const source = assertPublication(studio, request, revision, sheetId)
  if (reference && !source.pivotTables?.some(report => report.id === reference!.pivotTableId && report.anchor.subUnitId === reference!.subUnitId)) {
    throw new Error('所选透视表来源已失效。')
  }
  if (studio.getCommandDisabledReasons(PIVOT_CHART_COMMANDS.insert, request.unitId).length
    || studio.getCommandDisabledReasons('sheet.operation.open-pivot-chart-panel', request.unitId).length) return false
  const pivotChartId = randomId('pivot-chart'), navigation = studio.workbenchNavigationGeneration,
    content = JSON.stringify(source), chart = sheetPivotChartMenuInfo(request, reference, host.viewport(sheetId))
  const current = (): void => {
    if (revision === request.revision && sheetId === request.sheetId) request.assertCurrent()
    assertPublication(studio, request, revision, sheetId)
    if (studio.getWorkbookModel(request.unitId) !== source || JSON.stringify(source) !== content) throw new RangeError('透视图准备期间来源内容已更改。')
  }
  const input = bindWorkbookCommandGuard({ unitId: request.unitId, sheetId, pivotChartId, chart, host: 'workbench' as const,
    expectedRevision: revision, expectedHistoryGeneration: request.historyGeneration, expectedUserId: request.userId,
    expectedNavigationGeneration: navigation }, current)
  current()
  if (!await studio.executeCommand<typeof input, boolean>(PIVOT_CHART_COMMANDS.insert, input)) return false
  const model = assertPublication(studio, request, revision + 1, sheetId)
  if (!model.charts?.some(item => item.id === pivotChartId && item.sheetId === sheetId && (item.ownedPivot || item.pivotTableId))) return false
  host.refresh()
  return host.openPanel(request, { unitId: request.unitId, subUnitId: sheetId, pivotChartId, hostId: request.hostId }, () => {
    assertPublication(studio, request, revision + 1, sheetId)
  })
}
