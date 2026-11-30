import type { ChartModel, PivotTableModel, WorkbookModel } from '../../../domain/model.ts'
import { cloneModel } from '../../../domain/serialization.ts'
import { equivalentModelData } from '../../../platform/commands/model-equivalence.ts'

/** Direct report edits, source structure edits and Slicer fan-out share one ownership projection. */
export function synchronizeLinkedPivotChartReports(before: WorkbookModel, after: WorkbookModel): void {
  const previousReports = new Map((before.pivotTables ?? []).map(report => [report.id, report]))
  const reports = new Map((after.pivotTables ?? []).map(report => [report.id, report]))
  const previousCharts = new Map((before.charts ?? []).map(chart => [chart.id, chart]))
  for (const chart of after.charts ?? []) {
    if (chart.pivotTableId && chart.ownedPivot || !chart.pivotTableId && !chart.ownedPivot) continue
    const previous = previousCharts.get(chart.id)
    const report = chart.ownedPivot ?? reports.get(chart.pivotTableId!)
    // Missing imported or disconnected resources retain their original identity.
    if (!report) continue
    const source = { ...chart.source,
      sheetId: chart.ownedPivot ? report.source.subUnitId : report.anchor.subUnitId,
      range: cloneModel(chart.ownedPivot ? report.source.range : report.outputRange
        ?? { startRow: report.anchor.row, endRow: report.anchor.row, startCol: report.anchor.col, endCol: report.anchor.col }) }
    const previousReport = chart.ownedPivot ? previous?.ownedPivot : previousReports.get(report.id)
    if (previous && previousReport) synchronizeRowBindings(previous, previousReport, chart, report)
    const changed = !equivalentModelData(previousReport, report) || !equivalentModelData(chart.source, source)
    chart.source = source
    if (changed && previous && chart.revision === previous.revision) chart.revision += 1
  }
}

/** Column-valued reports prefix their measures with one field per row level.
 * Removing a source dimension shifts that prefix, while measure identities and
 * column groups stay intact. Move authored bindings with their surviving fields. */
function synchronizeRowBindings(previous: ChartModel, before: PivotTableModel, chart: ChartModel, after: PivotTableModel): void {
  if (before.options.valuePosition === 'row' || after.options.valuePosition === 'row'
    || !equivalentModelData(chart.valueFields, previous.valueFields) || chart.categoryField !== previous.categoryField
    || !equivalentModelData(chart.options, previous.options) || !equivalentModelData(chart.seriesToCategory, previous.seriesToCategory)) return
  const fields = (report: PivotTableModel, area: 'row' | 'column' | 'value') => report.fields.filter(field => field.area === area)
    .sort((a, b) => a.position - b.position).map(field => field.id)
  const oldRows = fields(before, 'row'), rows = fields(after, 'row')
  if (equivalentModelData(oldRows, rows) || !equivalentModelData(fields(before, 'column'), fields(after, 'column'))
    || !equivalentModelData(fields(before, 'value'), fields(after, 'value'))) return
  const field = (index: number): number | undefined => index >= oldRows.length ? index + rows.length - oldRows.length
    : rows.includes(oldRows[index]!) ? rows.indexOf(oldRows[index]!) : undefined
  const required = (index: number): number => {
    const next = field(index)
    if (next === undefined) throw new RangeError('源结构变更会删除图表显式使用的分类或辅助字段。')
    return next
  }
  chart.categoryField = previous.categoryField === 0 ? 0 : field(previous.categoryField) ?? 0
  chart.valueFields = previous.valueFields.flatMap(index => { const next = field(index); return next === undefined ? [] : [next] })
  if (previous.seriesToCategory) chart.seriesToCategory = Object.fromEntries(Object.entries(previous.seriesToCategory).flatMap(([index, categories]) => {
    const next = field(Number(index))
    return next === undefined ? [] : [[next, categories.flatMap(index => { const mapped = field(index); return mapped === undefined ? [] : [mapped] })]]
  }))
  if (!chart.options) return
  const options = chart.options = cloneModel(chart.options)
  if (options.series) options.series = Object.fromEntries(Object.entries(options.series).flatMap(([index, style]) => {
    const next = field(Number(index)); return next === undefined ? [] : [[next, style]]
  }))
  if (options.mapping) {
    for (const key of ['categoryIndexes', 'hierarchyIndexes'] as const) if (options.mapping[key]) options.mapping[key] = options.mapping[key]!.map(required)
    for (const key of ['bubble', 'edge', 'chord', 'candlestick', 'gauge'] as const) {
      const mapping = options.mapping[key]
      if (mapping) for (const [key, index] of Object.entries(mapping)) if (typeof index === 'number') Reflect.set(mapping, key, required(index))
    }
  }
  for (const item of options.trendlines ?? []) item.seriesIndex = required(item.seriesIndex)
  for (const item of options.errorBars ?? []) {
    item.seriesIndex = required(item.seriesIndex)
    if (item.plusIndex !== undefined) item.plusIndex = required(item.plusIndex)
    if (item.minusIndex !== undefined) item.minusIndex = required(item.minusIndex)
  }
}
