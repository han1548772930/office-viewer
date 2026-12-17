import { SheetCopyTypes } from '../../domain/sheet-clipboard-modes.ts'
import { createBlankSheet, type CellRange, type ChartModel, type PivotTableModel, type WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { copyPivotReportCache } from '../slicer/slicer-connections-lifecycle.ts'
import { prepareCopiedPivotSourceReport } from '../pivot/services/pivot-source-lifecycle.ts'
import { chartSourceDateDelta, remapChartSourcePivotDates } from '../charts/chart-source-import-dates.ts'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../sheet-protection/range-protection.ts'
import { associatedClipboardPivotIds, clipboardDependencyKey, type ClipboardDependencyBindings, type ClipboardDependencySource } from './sheet-clipboard-cross-dependencies.ts'
import type { SheetClipboardMove } from './sheet-clipboard-references.ts'
import { sheetRangeContainsCell, sheetRangesIntersect } from './sheet-range-command.ts'
import { sheetClipboardObjectRange } from './sheet-clipboard-object-geometry.ts'
import { chartDrawingWorldBounds } from '../charts/chart-drawing-affine.ts'
import { assertSheetClipboardResourceBindings, assertSheetClipboardWorkbookResources } from './sheet-clipboard-resource-validation.ts'
import type { SheetClipboardSnapshot, SheetClipboardWorkbookResources } from './sheet-clipboard-types.ts'

const reportFootprint = (report: PivotTableModel): CellRange => report.outputRange ?? {
  startRow: report.anchor.row, endRow: report.anchor.row, startCol: report.anchor.col, endCol: report.anchor.col,
}
const MAX_ASSOCIATED_REPORTS = 512
const MAX_ASSOCIATED_CELLS = 250_000
export type ClipboardPivotDependencies = Pick<SheetClipboardWorkbookResources, 'pivotTables' | 'charts' | 'pivotCaches'>

export function clipboardPivotDependencyCounts(dependencies?: ClipboardPivotDependencies) {
  let cells = 0
  const sheets = (dependencies?.pivotTables?.length ?? 0) + (dependencies?.charts?.length ?? 0)
  for (const report of dependencies?.pivotTables ?? []) {
    const range = reportFootprint(report)
    cells += (range.endRow - range.startRow + 1) * (range.endCol - range.startCol + 1)
  }
  return { sheets, cells }
}

export function assertClipboardPivotDependencyBudget(dependencies: ClipboardPivotDependencies | undefined, copies = 1): void {
  const { cells, sheets } = clipboardPivotDependencyCounts(dependencies)
  if (sheets * copies > MAX_ASSOCIATED_REPORTS || cells * copies > MAX_ASSOCIATED_CELLS) {
    throw new RangeError('剪贴板关联透视报告超出容量。')
  }
}

export function clipboardPivotDependencyReads(workbook: WorkbookModel, dependencies: ClipboardPivotDependencies):
  Array<{ sheetId: string; range: CellRange }> {
  return [...(dependencies.pivotTables ?? []).map(report => ({ sheetId: report.anchor.subUnitId, range: reportFootprint(report) })),
    ...(dependencies.charts ?? []).map(chart => ({ sheetId: chart.sheetId, range: sheetClipboardObjectRange(workbook, chart.sheetId, chartDrawingWorldBounds(chart)) }))]
}

export function captureClipboardPivotDependencies(workbook: WorkbookModel, selection: SheetClipboardWorkbookResources, userId: string):
  ClipboardPivotDependencies | undefined {
  const { reports, ownedCharts } = associatedClipboardPivotIds(selection)
  if (!reports.size && !ownedCharts.size) return undefined
  const pivotTables = workbook.pivotTables?.filter(report => reports.has(report.id)) ?? []
  const charts = workbook.charts?.filter(chart => ownedCharts.has(chart.id) && chart.ownedPivot) ?? []
  if (pivotTables.length !== reports.size || charts.length !== ownedCharts.size) throw new Error('剪贴板对象缺少关联的透视报告。')
  const selectedCaches = new Set(selection.pivotCaches?.map(cache => cache.id))
  const neededCaches = new Set([...pivotTables, ...charts.map(chart => chart.ownedPivot!)].map(report => report.pivotCacheId ?? report.source.pivotCacheId))
  const pivotCaches = workbook.pivotCaches?.filter(cache => neededCaches.has(cache.id) && !selectedCaches.has(cache.id))
  const detached = { pivotTables, charts, pivotCaches }
  assertClipboardPivotDependencyBudget(detached)
  for (const { sheetId, range } of clipboardPivotDependencyReads(workbook, detached)) assertPivotDependencyReadable(workbook, sheetId, range, userId)
  return cloneModel(detached)
}

export function assertClipboardPivotDependencies(snapshot: SheetClipboardSnapshot): void {
  const detached = snapshot.pivotDependencies, selected = snapshot.workbookResources
  if (detached === undefined) return
  if (!detached || !selected || !snapshot.source || snapshot.copyType !== SheetCopyTypes.Copy || snapshot.formulaOnly || snapshot.externalFormat
    || Object.keys(detached).some(key => !['pivotTables', 'charts', 'pivotCaches'].includes(key))) {
    throw new TypeError('剪贴板透视依赖无效。')
  }
  assertSheetClipboardWorkbookResources(detached)
  const { reports, ownedCharts } = associatedClipboardPivotIds(selected), sourceId = snapshot.source.unitId
  if ((detached.pivotTables?.length ?? 0) !== reports.size || (detached.charts?.length ?? 0) !== ownedCharts.size
    || detached.pivotTables?.some(report => !reports.has(report.id) || report.source.unitId !== sourceId || report.anchor.unitId !== sourceId)
    || detached.charts?.some(chart => !ownedCharts.has(chart.id) || !chart.ownedPivot || chart.ownedPivot.source.unitId !== sourceId
      || chart.ownedPivot.anchor.unitId !== sourceId)) throw new TypeError('剪贴板透视依赖关系无效。')
  const caches = new Set(selected.pivotCaches?.map(cache => cache.id))
  const neededCaches = new Set([...(detached.pivotTables ?? []), ...(detached.charts ?? []).map(chart => chart.ownedPivot!)]
    .map(report => report.pivotCacheId ?? report.source.pivotCacheId))
  if (detached.pivotCaches?.some(cache => caches.has(cache.id) || !neededCaches.has(cache.id) || cache.source.unitId !== sourceId)) {
    throw new TypeError('剪贴板透视依赖缓存无效。')
  }
  assertClipboardPivotDependencyBudget(detached)
  assertSheetClipboardResourceBindings(selected, { ...selected,
    pivotTables: [...selected.pivotTables ?? [], ...detached.pivotTables ?? []],
    charts: [...selected.charts ?? [], ...detached.charts ?? []],
    pivotCaches: [...selected.pivotCaches ?? [], ...detached.pivotCaches ?? []] }, false)
}

function assertPivotDependencyReadable(workbook: WorkbookModel, sheetId: string, range: CellRange, userId: string): void {
  const host = workbook.sheets.find(sheet => sheet.id === sheetId)
  const ranges = [range, ...(host?.mergedRanges ?? []).filter(merge => sheetRangesIntersect(merge, range))]
  if (!host || !canViewWorksheetProtection(host, userId) || !canViewProtectedRanges(host, ranges, userId)) {
    throw new Error('没有查看跨簿对象关联透视报告的权限。')
  }
}

/** A copied linked chart/slicer keeps a real report owner, even when the report
 * itself is outside the cut. Shared report/cache identities are remapped once;
 * the source report remains in its original workbook. */
export function prepareCrossCutPivotDependencies(source: WorkbookModel, target: WorkbookModel, ids: ReadonlySet<string>,
  bindings: ClipboardDependencyBindings, move: SheetClipboardMove, userId: string, ownedIds: ReadonlySet<string> = new Set()) {
  const pivotTables = [...ids].map(id => source.pivotTables?.find(report => report.id === id))
  const charts = [...ownedIds].map(id => source.charts?.find(chart => chart.id === id))
  if (pivotTables.some(report => !report) || charts.some(chart => !chart?.ownedPivot)) throw new Error('跨簿透视图缺少关联报告。')
  const dependencies = { pivotTables: pivotTables.filter(report => report !== undefined), charts: charts.filter(chart => chart !== undefined) }
  for (const { sheetId, range } of clipboardPivotDependencyReads(source, dependencies)) assertPivotDependencyReadable(source, sheetId, range, userId)
  return prepareClipboardPivotDependencies(source, target, dependencies, report => {
    const bound = bindings.get(clipboardDependencyKey(report.source.subUnitId, report.source.range))
    if (bound) return bound
    if (report.source.subUnitId === move.sourceSheetId
      && sheetRangeContainsCell(move.sourceRange, report.source.range.startRow, report.source.range.startCol)
      && sheetRangeContainsCell(move.sourceRange, report.source.range.endRow, report.source.range.endCol)) {
      const row = move.targetRange.startRow - move.sourceRange.startRow, col = move.targetRange.startCol - move.sourceRange.startCol
      return { sheetId: move.targetSheetId, range: { startRow: report.source.range.startRow + row, endRow: report.source.range.endRow + row,
        startCol: report.source.range.startCol + col, endCol: report.source.range.endCol + col } }
    }
    throw new Error('跨簿关联透视报告的数据源尚未准备。')
  })
}

export function prepareClipboardPivotDependencies(source: WorkbookModel, target: WorkbookModel, dependencies: ClipboardPivotDependencies,
  binding: (report: PivotTableModel) => ClipboardDependencySource, clipboardId?: string) {
  const reportIds = new Map<string, string>(), chartIds = new Map<string, string>(), cacheIds = new Map<string, string>(), sheetIds = new Set<string>()
  const names = new Set(target.sheets.map(sheet => sheet.name.toLowerCase()))
  let serial = 1
  const entries: Array<{ id: string; original: PivotTableModel; chart?: ChartModel }> = [
    ...(dependencies.pivotTables ?? []).map(report => ({ id: report.id, original: report })),
    ...(dependencies.charts ?? []).map(chart => ({ id: chart.id, original: chart.ownedPivot!, chart })),
  ]
  for (const { id, original, chart } of entries) {
    const output = reportFootprint(original), bound = binding(original)
    let name: string
    do { name = `__ov_${clipboardId ? 'copy' : 'cut'}_report_${serial++}` } while (names.has(name.toLowerCase()))
    names.add(name.toLowerCase())
    const helper = createBlankSheet(name)
    helper.visible = false; helper.showGridlines = false
    helper.metadata = { hiddenState: 'veryHidden', ...(clipboardId ? { officeClipboardObjectData: clipboardId } : {}) }
    const report = cloneModel(original), delta = bound.range.startCol - original.source.range.startCol
    report.id = `clipboard-pivot-${crypto.randomUUID()}`; report.revision = 0
    report.source = { ...report.source, unitId: target.id!, subUnitId: bound.sheetId,
      sheetName: target.sheets.find(sheet => sheet.id === bound.sheetId)!.name, range: { ...bound.range } }
    report.anchor = { unitId: target.id!, subUnitId: helper.id, row: 0, col: 0 }
    report.fields = report.fields.map(field => ({ ...field, sourceColumn: field.sourceColumn + delta }))
    report.outputRange = { startRow: 0, endRow: output.endRow - output.startRow, startCol: 0, endCol: output.endCol - output.startCol }
    delete report.generatedCellKeys
    copyPivotReportCache(source, target, original, report, cacheIds)
    prepareCopiedPivotSourceReport(report, !!chart)
    remapChartSourcePivotDates(report, chartSourceDateDelta(source.date1904, target.date1904))
    target.sheets.push(helper)
    if (chart) {
      const copied = { ...cloneModel(chart), id: `clipboard-chart-${crypto.randomUUID()}`, sheetId: helper.id, ownedPivot: report,
        source: { ...chart.source, sheetId: bound.sheetId, range: { ...bound.range } }, revision: 0 }
      ;(target.charts ??= []).push(copied); chartIds.set(id, copied.id)
    } else { (target.pivotTables ??= []).push(report); reportIds.set(id, report.id) }
    sheetIds.add(helper.id)
  }
  return { reportIds, chartIds, cacheIds, sheetIds }
}

/** Surviving source-side views still need a report. Keep its local identity on
 * a hidden output sheet; the destination copy has its own remapped identity.
 * Existing cache reconciliation updates every surviving connection together. */
export function retainCrossCutPivotDependencies(source: WorkbookModel, candidate: WorkbookModel, ids: ReadonlySet<string>,
  ownedIds: ReadonlySet<string> = new Set()): Set<string> {
  const added = new Set<string>(), names = new Set(candidate.sheets.map(sheet => sheet.name.toLowerCase()))
  let serial = 1
  for (const id of ids) {
    const original = source.pivotTables?.find(report => report.id === id)
    if (!original || candidate.pivotTables?.some(report => report.id === id)) throw new Error('保留透视报告的身份或剪切状态无效。')
    let name: string
    do { name = `__ov_cut_report_${serial++}` } while (names.has(name.toLowerCase()))
    names.add(name.toLowerCase())
    const helper = createBlankSheet(name), report = cloneModel(original)
    helper.visible = false; helper.showGridlines = false; helper.metadata = { hiddenState: 'veryHidden' }
    report.anchor = { ...report.anchor, subUnitId: helper.id, row: 0, col: 0 }
    if (report.outputRange) report.outputRange = { startRow: 0, endRow: report.outputRange.endRow - report.outputRange.startRow,
      startCol: 0, endCol: report.outputRange.endCol - report.outputRange.startCol }
    delete report.generatedCellKeys
    prepareCopiedPivotSourceReport(report); report.revision++
    candidate.sheets.push(helper); (candidate.pivotTables ??= []).push(report); added.add(helper.id)
  }
  for (const id of ownedIds) {
    const original = source.charts?.find(chart => chart.id === id)
    if (!original?.ownedPivot || candidate.charts?.some(chart => chart.id === id)) throw new Error('保留独立透视图的身份或剪切状态无效。')
    let name: string
    do { name = `__ov_cut_report_${serial++}` } while (names.has(name.toLowerCase()))
    names.add(name.toLowerCase())
    const helper = createBlankSheet(name), chart = cloneModel(original)
    helper.visible = false; helper.showGridlines = false; helper.metadata = { hiddenState: 'veryHidden' }
    chart.sheetId = helper.id; chart.revision++
    chart.ownedPivot!.anchor = { ...chart.ownedPivot!.anchor, subUnitId: helper.id }
    prepareCopiedPivotSourceReport(chart.ownedPivot!, true); chart.ownedPivot!.revision++
    candidate.sheets.push(helper); (candidate.charts ??= []).push(chart); added.add(helper.id)
  }
  return added
}
