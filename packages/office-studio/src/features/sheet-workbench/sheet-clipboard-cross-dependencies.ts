import { createBlankSheet, createCell, type CellRange, type SpreadsheetCell, type WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { formatFormulaSheetQualifier } from '../formula/formula-reference-areas.ts'
import { formulaCellUsesCalendar } from '../formula/formula-import-context.ts'
import { chartSourceDateDelta, pivotFieldUsesDates, remapChartSourceDateCell } from '../charts/chart-source-import-dates.ts'
import { chartNativeSourceTraceSteps } from '../charts/chart-native-source.ts'
import { chartSourceVisibility } from '../charts/chart-visibility.ts'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../sheet-protection/range-protection.ts'
import { invalidatePivotSourceReportOutput } from '../pivot/services/pivot-source-lifecycle.ts'
import { resolveSheetCellStyle } from './sheet-style-inheritance.ts'
import { assertSheetCommandRanges, sheetRangeContainsCell, sheetRangesIntersect } from './sheet-range-command.ts'
import type { SheetClipboardSnapshot } from './sheet-clipboard-types.ts'
import type { SheetClipboardMove } from './sheet-clipboard-references.ts'

export interface ClipboardDependencySource { sheetId: string; range: CellRange }
export type ClipboardDependencyBindings = ReadonlyMap<string, ClipboardDependencySource>
export const clipboardDependencyKey = (sheetId: string, range: CellRange): string => JSON.stringify([sheetId, range.startRow, range.endRow, range.startCol, range.endCol])
const contains = (outer: CellRange, inner: CellRange) => sheetRangeContainsCell(outer, inner.startRow, inner.startCol)
  && sheetRangeContainsCell(outer, inner.endRow, inner.endCol)
const area = (range: CellRange) => (range.endRow - range.startRow + 1) * (range.endCol - range.startCol + 1)
const MAX_DEPENDENCY_CELLS = 250_000
const MAX_DEPENDENCY_SHEETS = 512

export function crossCutDateRanges(source: WorkbookModel): Map<string, CellRange[]> {
  const ranges = new Map<string, CellRange[]>()
  const add = (sheetId: string, range: CellRange) => {
    if (range.endRow < range.startRow || range.endCol < range.startCol) return
    const entries = ranges.get(sheetId) ?? []; entries.push(range); ranges.set(sheetId, entries)
  }
  for (const report of [...source.pivotTables ?? [], ...(source.charts ?? []).flatMap(chart => chart.ownedPivot ? [chart.ownedPivot] : [])]) {
    for (const field of report.fields) if (pivotFieldUsesDates(field)) add(report.source.subUnitId,
      { ...report.source.range, startRow: report.source.range.startRow + 1, startCol: field.sourceColumn, endCol: field.sourceColumn })
  }
  for (const chart of source.charts ?? []) if (!chart.ownedPivot && !chart.pivotTableId && chart.options?.mapping?.useDateAxis) {
    const range = chart.source.range, field = chart.categoryField ?? 0
    add(chart.source.sheetId ?? chart.sheetId, chart.source.orientation === 'columns'
      ? { ...range, startRow: range.startRow + 1, startCol: range.startCol + field, endCol: range.startCol + field }
      : { ...range, startCol: range.startCol + 1, startRow: range.startRow + field, endRow: range.startRow + field })
  }
  return ranges
}

/** ONLYOFFICE core 17bd035: ChartSerialize.cpp CT_StrRef keeps references and
 * caches separately; Pivots.cpp CWorksheetSource retains sheet/ref/relationship.
 * Adaptation: ordinary formula cells bridge foreign ranges through our existing
 * external-link catalog. No second chart/pivot evaluator or opaque value copy. */
export function crossCutDependencyScopes(source: WorkbookModel, clipboard: SheetClipboardSnapshot) {
  const location = clipboard.source!
  const movingCharts = new Set(clipboard.workbookResources?.charts?.map(chart => chart.id))
  const movingPivots = new Set(clipboard.workbookResources?.pivotTables?.map(pivot => pivot.id))
  const movingSlicers = new Set(clipboard.workbookResources?.slicers?.map(slicer => slicer.id))
  const ownedCharts = new Set<string>(), retainedOwnedCharts = new Set<string>()
  const retainedReports = new Set((source.charts ?? []).filter(chart => !movingCharts.has(chart.id) && chart.pivotTableId && movingPivots.has(chart.pivotTableId))
    .map(chart => chart.pivotTableId!))
  for (const slicer of source.slicers ?? []) if (!movingSlicers.has(slicer.id)) {
    const cache = source.slicerCaches?.find(cache => cache.id === slicer.cacheId)
    for (const ref of cache?.connections?.pivotTables ?? []) if (movingPivots.has(ref.pivotTableId)) retainedReports.add(ref.pivotTableId)
    if (slicer.pivotTableId && movingPivots.has(slicer.pivotTableId)) retainedReports.add(slicer.pivotTableId)
    for (const ref of cache?.connections?.ownedPivotCharts ?? []) if (movingCharts.has(ref.pivotChartId)) retainedOwnedCharts.add(ref.pivotChartId)
    if (slicer.ownedPivotChartId && movingCharts.has(slicer.ownedPivotChartId)) retainedOwnedCharts.add(slicer.ownedPivotChartId)
  }
  const reports = new Set((source.charts ?? []).filter(chart => movingCharts.has(chart.id) && chart.pivotTableId && !movingPivots.has(chart.pivotTableId))
    .map(chart => chart.pivotTableId!))
  for (const slicer of clipboard.workbookResources?.slicers ?? []) {
    const cache = source.slicerCaches?.find(cache => cache.id === slicer.cacheId)
    for (const ref of cache?.connections?.pivotTables ?? []) if (!movingPivots.has(ref.pivotTableId)) reports.add(ref.pivotTableId)
    if (slicer.pivotTableId && !movingPivots.has(slicer.pivotTableId)) reports.add(slicer.pivotTableId)
    for (const ref of cache?.connections?.ownedPivotCharts ?? []) if (!movingCharts.has(ref.pivotChartId)) ownedCharts.add(ref.pivotChartId)
    if (slicer.ownedPivotChartId && !movingCharts.has(slicer.ownedPivotChartId)) ownedCharts.add(slicer.ownedPivotChartId)
  }
  const target = new Map<string, ClipboardDependencySource>(), retained = new Map<string, ClipboardDependencySource>()
  const add = (sheetId: string, range: CellRange, moved: boolean) => {
    assertSheetCommandRanges([range])
    if (moved ? sheetId === location.sheetId && contains(location.range, range)
      : sheetId !== location.sheetId || !sheetRangesIntersect(location.range, range)) return
    const entry = { sheetId, range: { ...range } }
    ;(moved ? target : retained).set(clipboardDependencyKey(sheetId, range), entry)
  }
  for (const pivot of source.pivotTables ?? []) {
    add(pivot.source.subUnitId, pivot.source.range, movingPivots.has(pivot.id))
    if (reports.has(pivot.id)) add(pivot.source.subUnitId, pivot.source.range, true)
    if (retainedReports.has(pivot.id)) add(pivot.source.subUnitId, pivot.source.range, false)
  }
  for (const chart of source.charts ?? []) {
    if (chart.pivotTableId) continue // Its report owns the dependency.
    const data = chart.ownedPivot?.source
    add(data?.subUnitId ?? chart.source.sheetId ?? chart.sheetId, data?.range ?? chart.source.range, movingCharts.has(chart.id))
    if (ownedCharts.has(chart.id) && data) add(data.subUnitId, data.range, true)
    if (retainedOwnedCharts.has(chart.id) && data) add(data.subUnitId, data.range, false)
  }
  let cells = 0
  for (const scope of [...target.values(), ...retained.values()]) {
    cells += area(scope.range)
    if (cells > MAX_DEPENDENCY_CELLS) throw new RangeError('跨簿图表和透视依赖超过单次物化预算。')
  }
  for (const id of [...reports, ...retainedReports]) {
    const report = source.pivotTables?.find(report => report.id === id)
    if (!report) throw new Error('跨簿对象的关联透视报告已移除。')
    cells += report.outputRange ? area(report.outputRange) : 1
    if (cells > MAX_DEPENDENCY_CELLS) throw new RangeError('跨簿透视报告依赖超过单次物化预算。')
  }
  if (target.size + retained.size + reports.size + retainedReports.size + ownedCharts.size + retainedOwnedCharts.size > MAX_DEPENDENCY_SHEETS) {
    throw new RangeError('跨簿图表和透视依赖工作表超过单次预算。')
  }
  return { target, retained, reports, retainedReports, ownedCharts, retainedOwnedCharts, cells }
}

/** Only the live-source planner supplies this map; portable IDs cannot bind to
 * a coincidentally equal destination sheet. Candidate helpers keep coordinates
 * so pivot source-column and cache-field identities do not change. */
export function* iterateCrossCutDependencySheets(source: WorkbookModel, recipient: WorkbookModel,
  scopes: ReadonlyMap<string, ClipboardDependencySource>, move: SheetClipboardMove, moved: boolean,
  transform: (formula: string, owner: string, moved: boolean) => string, userId: string, destinationDate1904: boolean,
  dateRanges: ReadonlyMap<string, CellRange[]> = new Map(),
): Generator<number, Map<string, ClipboardDependencySource>> {
  const bindings = new Map<string, ClipboardDependencySource>(), names = new Set(recipient.sheets.map(sheet => sheet.name.toLowerCase()))
  let serial = 1, work = 0
  for (const [key, scope] of scopes) {
    const owner = source.sheets.find(sheet => sheet.id === scope.sheetId)
    if (!owner || !canViewWorksheetProtection(owner, userId) || !canViewProtectedRanges(owner, [scope.range], userId)) {
      throw new Error('没有查看图表或透视表全部数据依赖的权限。')
    }
    const native = chartNativeSourceTraceSteps(source, { sheetId: owner.id, source: { sheetId: owner.id, range: scope.range, orientation: 'columns' } },
      { assertNativeSourceRead(sheetId, range) {
        const sheet = source.sheets.find(sheet => sheet.id === sheetId)
        if (!sheet || !canViewWorksheetProtection(sheet, userId) || !canViewProtectedRanges(sheet, [range], userId)) {
          throw new Error('没有查看原生图表间接数据依赖的权限。')
        }
      } })
    while (!native.next().done) yield work
    let name: string
    do { name = `__ov_cut_data_${serial++}` } while (names.has(name.toLowerCase()))
    names.add(name.toLowerCase())
    const helper = createBlankSheet(name)
    helper.visible = false; helper.showGridlines = false
    helper.rowCount = scope.range.endRow + 1; helper.columnCount = scope.range.endCol + 1
    helper.metadata = { hiddenState: 'veryHidden', officeNativeChartData: { version: 1 },
      officeClipboardDependency: { version: 1, sourceUnitId: source.id, sourceSheetId: owner.id, sourceRange: { ...scope.range } } }
    // External links retain values, not a remote sheet's view. Preserve the
    // captured view on the dependency sheet; local references are also traced
    // live by the native chart reader after the move.
    const visibility = chartSourceVisibility(source, owner, scope.range)
    helper.hiddenRows = []; helper.hiddenColumns = []
    for (let row = scope.range.startRow; row <= scope.range.endRow; row++) if (!visibility.rowVisible(row)) helper.hiddenRows.push(row)
    for (let col = scope.range.startCol; col <= scope.range.endCol; col++) if (!visibility.columnVisible(col)) helper.hiddenColumns.push(col)
    for (let row = scope.range.startRow; row <= scope.range.endRow; row++) for (let col = scope.range.startCol; col <= scope.range.endCol; col++) {
      const original = owner.cells[`${row}:${col}`], cell = createCell(row, col, original?.value ?? '')
      // Empty sources stay empty text instead of becoming numeric zero.
      // Errors and headers retain their scalar cache and type.
      const reference = transform(`${formatFormulaSheetQualifier(owner.name)}$${column(col)}$${row + 1}`, owner.name, moved)
      cell.formula = `=IF(ISBLANK(${reference}),"",${reference})`
      cell.style.numberFormat = resolveSheetCellStyle(owner, row, col, original, source).numberFormat
      cell.authoredStyle = { numberFormat: cell.style.numberFormat }
      cell.dataType = 'formula'; cell.cachedDataType = original?.cachedDataType ?? original?.dataType ?? null
      const relocated = owner.id === move.sourceSheetId && sheetRangeContainsCell(move.sourceRange, row, col)
      const inputDate1904 = relocated ? destinationDate1904 : source.date1904
      const forced = dateRanges.get(owner.id)?.some(range => sheetRangeContainsCell(range, row, col)) === true
      if (forced || formulaCellUsesCalendar(cell)) {
        remapChartSourceDateCell(cell, chartSourceDateDelta(source.date1904, recipient.date1904), recipient.date1904, forced)
        cell.metadata = { chartDependencyFormulaSource: { version: 1, formula: cell.formula,
          date1904: inputDate1904, dateResult: true } }
      }
      helper.cells[`${row}:${col}`] = cell
      if (++work % 512 === 0) yield work
    }
    recipient.sheets.push(helper)
    bindings.set(key, { sheetId: helper.id, range: { ...scope.range } })
  }
  return bindings
}

function column(index: number): string {
  let label = ''
  for (let value = index + 1; value; value = Math.floor((value - 1) / 26)) label = String.fromCharCode(65 + (value - 1) % 26) + label
  return label
}

export function remapCrossCutCellCalendar(cell: SpreadsheetCell, source: WorkbookModel, target: WorkbookModel, forced = false): void {
  const dateResult = forced || formulaCellUsesCalendar(cell)
  if (source.date1904 === target.date1904) return
  remapChartSourceDateCell(cell, chartSourceDateDelta(source.date1904, target.date1904), target.date1904, forced)
  if (cell.formula && !cell.metadata?.chartDependencyFormulaSource) cell.metadata = { ...cell.metadata,
    chartDependencyFormulaSource: { version: 1, formula: cell.formula, date1904: source.date1904, dateResult } }
}

export function rebindRetainedCrossCutObjects(candidate: WorkbookModel, bindings: ClipboardDependencyBindings): void {
  for (const pivot of [...candidate.pivotTables ?? [], ...(candidate.charts ?? []).flatMap(chart => chart.ownedPivot ? [chart.ownedPivot] : [])]) {
    const bound = bindings.get(clipboardDependencyKey(pivot.source.subUnitId, pivot.source.range))
    if (!bound) continue
    pivot.source = { ...pivot.source, subUnitId: bound.sheetId, sheetName: candidate.sheets.find(sheet => sheet.id === bound.sheetId)!.name,
      range: { ...bound.range } }
    invalidatePivotSourceReportOutput(pivot, candidate.charts?.some(chart => chart.ownedPivot === pivot) === true)
    pivot.revision++
  }
  for (const chart of candidate.charts ?? []) {
    if (chart.pivotTableId || chart.ownedPivot) continue
    const bound = bindings.get(clipboardDependencyKey(chart.source.sheetId ?? chart.sheetId, chart.source.range))
    if (bound) { chart.source = { ...chart.source, ...cloneModel(bound) }; chart.revision++ }
  }
}
