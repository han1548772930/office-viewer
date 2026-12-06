import { createBlankSheet, type ChartModel, type PivotTableModel, type WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { copyPivotReportCache } from '../slicer/slicer-connections-lifecycle.ts'
import { prepareCopiedPivotSourceReport } from '../pivot/services/pivot-source-lifecycle.ts'
import { chartSourceDateDelta, remapChartSourcePivotDates } from '../charts/chart-source-import-dates.ts'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../sheet-protection/range-protection.ts'
import { clipboardDependencyKey, type ClipboardDependencyBindings } from './sheet-clipboard-cross-dependencies.ts'
import type { SheetClipboardMove } from './sheet-clipboard-references.ts'
import { sheetRangeContainsCell } from './sheet-range-command.ts'
import { sheetClipboardObjectRange } from './sheet-clipboard-object-geometry.ts'
import { chartDrawingWorldBounds } from '../charts/chart-drawing-affine.ts'

/** A copied linked chart/slicer keeps a real report owner, even when the report
 * itself is outside the cut. Shared report/cache identities are remapped once;
 * the source report remains in its original workbook. */
export function prepareCrossCutPivotDependencies(source: WorkbookModel, target: WorkbookModel, ids: ReadonlySet<string>,
  bindings: ClipboardDependencyBindings, move: SheetClipboardMove, userId: string, ownedIds: ReadonlySet<string> = new Set()) {
  const reportIds = new Map<string, string>(), chartIds = new Map<string, string>(), cacheIds = new Map<string, string>(), sheetIds = new Set<string>()
  const names = new Set(target.sheets.map(sheet => sheet.name.toLowerCase()))
  let serial = 1
  const entries: Array<{ id: string; original?: PivotTableModel; chart?: ChartModel }> = [
    ...[...ids].map(id => ({ id, original: source.pivotTables?.find(report => report.id === id) })),
    ...[...ownedIds].map(id => { const chart = source.charts?.find(chart => chart.id === id); return { id, original: chart?.ownedPivot, chart } }),
  ]
  for (const { id, original, chart } of entries) {
    if (!original) throw new Error('跨簿透视图缺少关联报告。')
    const originalHost = source.sheets.find(sheet => sheet.id === (chart?.sheetId ?? original.anchor.subUnitId))
    const output = original.outputRange ?? { startRow: original.anchor.row, endRow: original.anchor.row,
      startCol: original.anchor.col, endCol: original.anchor.col }
    const readRange = chart ? sheetClipboardObjectRange(source, chart.sheetId, chartDrawingWorldBounds(chart)) : output
    if (!originalHost || !canViewWorksheetProtection(originalHost, userId) || !canViewProtectedRanges(originalHost, [readRange], userId)) {
      throw new Error('没有查看跨簿对象关联透视报告的权限。')
    }
    let bound = bindings.get(clipboardDependencyKey(original.source.subUnitId, original.source.range))
    if (!bound && original.source.subUnitId === move.sourceSheetId
      && sheetRangeContainsCell(move.sourceRange, original.source.range.startRow, original.source.range.startCol)
      && sheetRangeContainsCell(move.sourceRange, original.source.range.endRow, original.source.range.endCol)) {
      const row = move.targetRange.startRow - move.sourceRange.startRow, col = move.targetRange.startCol - move.sourceRange.startCol
      bound = { sheetId: move.targetSheetId, range: { startRow: original.source.range.startRow + row, endRow: original.source.range.endRow + row,
        startCol: original.source.range.startCol + col, endCol: original.source.range.endCol + col } }
    }
    if (!bound) throw new Error('跨簿关联透视报告的数据源尚未准备。')
    let name: string
    do { name = `__ov_cut_report_${serial++}` } while (names.has(name.toLowerCase()))
    names.add(name.toLowerCase())
    const helper = createBlankSheet(name)
    helper.visible = false; helper.showGridlines = false; helper.metadata = { hiddenState: 'veryHidden' }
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
