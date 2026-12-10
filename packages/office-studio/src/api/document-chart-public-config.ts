import type { ChartAxisOptions, ChartSemanticOptions, ChartSeriesOptions, ChartType } from '../domain/model'
import type { DocumentChartData, DocumentDrawingChartDTO } from '../domain/document-charts'
import { resolveChartType } from '../features/charts/chart-catalog'
import { validateChartOptions } from '../features/charts/chart-option-validation'
import { cloneModel } from '../domain/serialization'
import { documentChartDataFromValues, documentChartDataToValues, documentChartResourceIds } from '../features/document/charts/document-chart-resources'
import { bodyRecord, type UniverBodyRecord } from './document-body-style'

/** Persisted enum values rechecked against engine-chart@1.6.3 enum.d.ts.
 * The two Pie composite gallery variants share the persisted Pie family. */
const types: Readonly<Record<string, number>> = {
  line: 2, lineStacked: 1073741826, linePercentStacked: 1610612738, line3D: 134217730,
  column: 4, columnStacked: 1073741828, columnPercentStacked: 1610612740, column3D: 134217732, columnStacked3D: 1207959556, columnPercentStacked3D: 1744830468,
  bar: 268435460, barStacked: 1342177284, barPercentStacked: 1879048196, bar3D: 402653188, barStacked3D: 1476395012, barPercentStacked3D: 2013265924,
  pie: 8, donut: 264, pieOfPie: 8, barOfPie: 8, pie3D: 134217736, area: 16, areaStacked: 1073741840, areaPercentStacked: 1610612752,
  area3D: 134217744, areaStacked3D: 1207959568, areaPercentStacked3D: 1744830480, radar: 32, scatter: 64, combination: 128,
  wordCloud: 512, funnel: 1024, bubble: 2048, relation: 4096, waterfall: 8192, pareto: 16384, sankey: 32768, heatmap: 65536,
  boxplot: 131072, candlestick: 262144, histogram: 524288, treemap: 1048576, sunburst: 2097152, gauge: 4194304, chord: 8388608,
}
const localTypes: Readonly<Record<string, ChartType>> = { columnStacked: 'stacked-column', bar: 'bar-horizontal', donut: 'doughnut' }
/** Dialog defaults and public snapshots use the same type mapping. */
export function documentChartTypeFromPublicValue(value: unknown): ChartType {
  if (!Number.isSafeInteger(value)) throw new TypeError('文档图表类型必须是受支持的公开枚举值。')
  const id = Object.keys(types).find(key => types[key] === value && key !== 'pieOfPie' && key !== 'barOfPie')
  if (!id) throw new RangeError('文档图表类型不受支持。')
  return localTypes[id] ?? id as ChartType
}
const compact = <T>(value: T): T => JSON.parse(JSON.stringify(value)) as T
const fontKeys = ['color', 'fontSize', 'bold', 'italic', 'family']
function pick(record: UniverBodyRecord, keys: readonly string[]): UniverBodyRecord { return Object.fromEntries(keys.filter(key => record[key] !== undefined).map(key => [key, record[key]])) }
function font(record: UniverBodyRecord) { return pick(record, fontKeys) }
function line(record: UniverBodyRecord) { return pick(record, ['visible', 'color', 'width', 'opacity', 'dashType']) }
function axisPublic(axis: ChartAxisOptions): UniverBodyRecord {
  const { title: _title, titleStyle: _titleStyle, titleAlignment: _titleAlignment, line: stroke, tick, ...rest } = axis
  return compact({ ...rest, lineVisible: stroke?.visible, lineStyle: stroke, tick: tick ? { ...tick, lineWidth: tick.width, lineColor: tick.color, position: tick.position } : undefined })
}
function axisLocal(raw: UniverBodyRecord, title: UniverBodyRecord): ChartAxisOptions {
  const stroke = bodyRecord(raw.lineStyle), tick = bodyRecord(raw.tick)
  return compact({ ...pick(raw, ['scaleType', 'logBase', 'min', 'max', 'baseTimeUnit', 'majorTimeUnit', 'majorUnit', 'reverse', 'format']), scaleType: raw.scaleType ?? 'linear',
    title: typeof title.content === 'string' ? title.content : undefined, titleStyle: Object.keys(font(title)).length ? font(title) : undefined, titleAlignment: title.axisTitleAlign,
    line: Object.keys(stroke).length || raw.lineVisible !== undefined ? { ...line(stroke), ...(raw.lineVisible === undefined ? {} : { visible: raw.lineVisible }) } : undefined,
    label: raw.label ? { ...font(bodyRecord(raw.label)), ...pick(bodyRecord(raw.label), ['visible', 'rotate']) } : undefined,
    gridLine: raw.gridLine ? line(bodyRecord(raw.gridLine)) : undefined, tick: raw.tick ? { ...line(tick), width: tick.lineWidth, color: tick.lineColor, length: tick.length, position: tick.position } : undefined }) as ChartAxisOptions
}
function seriesPublic(style: ChartSeriesOptions): UniverBodyRecord {
  const { type, rightAxis, waterfallStyles, label, ...rest } = style
  const contents = { value: 8, category: 2, series: 4, percentage: 16 }
  return compact({ ...rest, chartType: type ? types[type] : undefined, rightYAxis: rightAxis,
    waterfall: waterfallStyles && Object.fromEntries(Object.entries(waterfallStyles).map(([key, value]) => [key, seriesPublic(value)])),
    label: label ? { ...label, contentType: typeof label.contentType === 'string' ? contents[label.contentType] : label.contentType } : undefined })
}
function seriesLocal(raw: UniverBodyRecord): UniverBodyRecord {
  const type = Object.keys(types).find(key => types[key] === raw.chartType)
  return compact({ ...pick(raw, ['color', 'fillOpacity', 'fillPattern', 'border', 'point', 'dataPoints']), rightAxis: raw.rightYAxis,
    type: type && ['column', 'columnStacked', 'line', 'area', 'areaStacked'].includes(type) ? type : undefined,
    label: raw.label ? pick(bodyRecord(raw.label), [...fontKeys, 'visible', 'position', 'contentType', 'format']) : undefined,
    waterfallStyles: raw.waterfall ? Object.fromEntries(Object.entries(bodyRecord(raw.waterfall)).map(([key, value]) => [key, seriesLocal(bodyRecord(value))])) : undefined })
}
export function documentChartPublicResource(chart: DocumentDrawingChartDTO): UniverBodyRecord {
  const ids = documentChartResourceIds(chart), options = chart.options ?? {}, title = options.titleStyle, subtitle = options.subtitleStyle, appearance = options.appearance,
    source = bodyRecord(chart.metadata?.publicChartSource), sourceStyle = bodyRecord(source.style), descriptor = resolveChartType(chart.type)
  const style = compact({ ...sourceStyle, theme: chart.theme, palette: chart.palette, invalidValueType: options.invalidValueStrategy, gradientFill: options.autoGradientFill,
    backgroundColor: appearance?.background, borderColor: appearance?.border?.color, borderWidth: appearance?.border?.width,
    fontSize: appearance?.font?.fontSize, fontColor: appearance?.font?.color, fontFamily: appearance?.font?.family,
    titles: { title: { ...title, content: chart.title, align: title?.alignment }, subtitle: { ...subtitle, content: chart.subtitle, align: subtitle?.alignment }, titlePosition: title?.visible === false ? 'hide' : title?.position,
      xAxisTitle: { ...chart.xAxis.titleStyle, content: chart.xAxis.title, axisTitleAlign: chart.xAxis.titleAlignment }, yAxisTitle: { ...chart.yAxis.titleStyle, content: chart.yAxis.title, axisTitleAlign: chart.yAxis.titleAlignment },
      rightYAxisTitle: options.rightYAxis ? { ...options.rightYAxis.titleStyle, content: options.rightYAxis.title, axisTitleAlign: options.rightYAxis.titleAlignment } : undefined,
      rightXAxisTitle: options.rightXAxis ? { ...options.rightXAxis.titleStyle, content: options.rightXAxis.title, axisTitleAlign: options.rightXAxis.titleAlignment } : undefined },
    legend: { ...chart.legend, position: chart.legend.visible ? chart.legend.position : 'hide', label: chart.legend.font }, xAxis: axisPublic(chart.xAxis), yAxis: axisPublic(chart.yAxis), rightYAxis: options.rightYAxis ? axisPublic(options.rightYAxis) : undefined,
    rightXAxis: options.rightXAxis ? axisPublic(options.rightXAxis) : undefined,
    allSeriesStyle: options.allSeriesStyle ? seriesPublic(options.allSeriesStyle) : undefined,
    seriesStyleMap: Object.fromEntries([...(Object.entries(options.series ?? {}).map(([key, value]) => [key, seriesPublic(value)])), ...(options.namedSeries ?? []).map(entry => [entry.name, seriesPublic(entry.style)])]),
    ...Object.fromEntries(['threeD', 'depthAxis', 'plotArea', 'bar', 'area', 'radar', 'bubble', 'relation', 'waterfall', 'heatmap', 'candlestick', 'histogram', 'treemap', 'sunburst', 'gauge', 'chord', 'wordCloud', 'trendlines', 'errorBars'].map(key => [key, Reflect.get(options, key)])),
    tooltip: options.axisPointer, funnel: options.funnel ? { ...options.funnel, useAbsValue: options.funnel.useAbsoluteValue } : undefined,
    pie: options.pie || descriptor.id === 'pieOfPie' || descriptor.id === 'barOfPie' ? { ...options.pie, labelStyle: options.pie?.label,
      composite: descriptor.id === 'pieOfPie' || descriptor.id === 'barOfPie' ? { ...options.pie?.secondaryPlot, type: descriptor.id === 'barOfPie' ? 'bar' : 'pie' } : options.pie?.secondaryPlot } : undefined,
    pareto: options.pareto })
  const context = { header: { band: { startOffset: 0, endOffset: 0 } }, orient: 'column', chartContext: { ...options.mapping, categoryIndexes: options.mapping?.categoryIndexes ?? [chart.categoryField], seriesIndexes: chart.valueFields, seriesToCategory: chart.seriesToCategory, plotVisibleOnly: options.plotVisibleOnly } }
  return compact({ ...source, id: ids.chartId, dataSourceId: ids.dataSourceId, chartType: types[descriptor.id], context, style, dataAggregation: options.aggregation })
}
export function documentChartPublicDataSource(chart: DocumentDrawingChartDTO): UniverBodyRecord {
  return { id: documentChartResourceIds(chart).dataSourceId, values: documentChartDataToValues(chart.data) }
}
export function documentChartDataFromPublic(source: UniverBodyRecord, chart: UniverBodyRecord): DocumentChartData {
  if (!Array.isArray(source.values)) throw new RangeError('图表引用的数据源尚未解析到可编辑矩阵。')
  let values: unknown[][] = source.values
  if (values.some(row => !Array.isArray(row))) throw new TypeError('图表数据源必须为矩阵。')
  const context = bodyRecord(chart.context), header = bodyRecord(context.header), band = bodyRecord(header.band)
  if (context.orient === 'row') { const width = Math.max(0, ...values.map(row => row.length)); values = Array.from({ length: width }, (_row, index) => values.map(row => row[index] ?? null)) }
  const end = header.band === undefined ? 0 : band.endOffset
  if (end !== undefined && (!Number.isSafeInteger(end) || Number(end) < 0 || Number(end) >= values.length)) throw new RangeError('图表标题带超出数据源。')
  const width = Math.max(0, ...values.map(row => row.length)), last = end === undefined ? undefined : values[Number(end)], rows = values.slice(end === undefined ? 0 : Number(end) + 1),
    titles = bodyRecord(header.titles), titleValues = bodyRecord(titles.values), fields = Array.from({ length: width }, (_value, index) => {
      const title = titleValues[index]
      if (titles.type === 'literals' && typeof title === 'string') return title
      if (titles.type === 'mixed') { const item = bodyRecord(title); if (item.type === 'literal' && typeof item.value === 'string') return item.value; if (item.type === 'none') return '' }
      return last?.[index] === undefined || last[index] === null ? '' : String(last[index])
    })
  return documentChartDataFromValues([fields, ...rows.map(row => Array.from({ length: width }, (_value, index) => row[index] ?? null))] as Parameters<typeof documentChartDataFromValues>[0])
}
export function documentChartPresentationFromPublic(chart: UniverBodyRecord, data: DocumentChartData, diagnostics: string[]): UniverBodyRecord {
  const style = bodyRecord(chart.style), titles = bodyRecord(style.titles), category = bodyRecord(bodyRecord(chart.context).chartContext), rawType = Object.keys(types).find(key => types[key] === chart.chartType && !['pieOfPie', 'barOfPie'].includes(key))
  if (!rawType) throw new TypeError('图表资源的固定类型无效。')
  const composite = bodyRecord(bodyRecord(style.pie).composite), type = rawType === 'pie' && composite.type ? composite.type === 'bar' ? 'barOfPie' : 'pieOfPie' : localTypes[rawType] ?? rawType,
    options: ChartSemanticOptions = {}, raw: UniverBodyRecord = {
      invalidValueStrategy: style.invalidValueType, autoGradientFill: style.gradientFill, appearance: compact({ background: style.backgroundColor ?? undefined, border: style.borderColor === undefined && style.borderWidth === undefined ? undefined : { color: style.borderColor ?? undefined, width: style.borderWidth },
        font: style.fontSize === undefined && style.fontColor === undefined && style.fontFamily === undefined ? undefined : { fontSize: style.fontSize, color: style.fontColor, family: style.fontFamily } }),
      titleStyle: compact({ ...font(bodyRecord(titles.title)), ...pick(bodyRecord(titles.title), ['manualLayout', 'rotate']), alignment: bodyRecord(titles.title).align, position: titles.titlePosition, visible: titles.titlePosition === 'hide' ? false : undefined }),
      subtitleStyle: compact({ ...font(bodyRecord(titles.subtitle)), ...pick(bodyRecord(titles.subtitle), ['manualLayout', 'rotate']), alignment: bodyRecord(titles.subtitle).align }),
      allSeriesStyle: style.allSeriesStyle ? seriesLocal(bodyRecord(style.allSeriesStyle)) : undefined,
      series: Object.fromEntries(Object.entries(bodyRecord(style.seriesStyleMap)).filter(([key]) => /^\d+$/.test(key)).map(([key, value]) => [key, seriesLocal(bodyRecord(value))])),
      namedSeries: Object.entries(bodyRecord(style.seriesStyleMap)).filter(([key]) => !/^\d+$/.test(key)).map(([name, value]) => ({ name, style: seriesLocal(bodyRecord(value)) })),
      rightYAxis: style.rightYAxis ? axisLocal(bodyRecord(style.rightYAxis), bodyRecord(titles.rightYAxisTitle)) : undefined,
      rightXAxis: style.rightXAxis ? axisLocal(bodyRecord(style.rightXAxis), bodyRecord(titles.rightXAxisTitle)) : undefined,
      mapping: pick(category, ['useDateAxis', 'categoryIndexes', 'hierarchyIndexes', 'bubble', 'edge', 'relationFormat', 'chord', 'candlestick', 'gauge']), plotVisibleOnly: category.plotVisibleOnly,
      axisPointer: style.tooltip, aggregation: chart.dataAggregation,
    }
  for (const key of ['threeD', 'depthAxis', 'plotArea', 'bar', 'area', 'radar', 'bubble', 'relation', 'waterfall', 'heatmap', 'candlestick', 'histogram', 'treemap', 'sunburst', 'gauge', 'chord', 'wordCloud', 'trendlines', 'errorBars', 'pareto']) raw[key] = style[key]
  if (style.funnel) { const funnel = bodyRecord(style.funnel); raw.funnel = { ...pick(funnel, ['gap', 'sort']), useAbsoluteValue: funnel.useAbsValue } }
  if (style.pie) { const pie = bodyRecord(style.pie); raw.pie = { ...pick(pie, ['startAngle', 'doughnutHole', 'explosion', 'rosePie', 'isHalfPie', 'showLabelLine', 'sliceStyles']), label: pie.labelStyle,
    secondaryPlot: Object.keys(composite).length ? composite : undefined } }
  for (const [key, value] of Object.entries(compact(raw))) {
    try { validateChartOptions({ [key]: value }); Object.assign(options, { [key]: cloneModel(value) }) }
    catch { diagnostics.push(`图表公开样式 ${key} 包含尚未投影的字段；完整来源已保留。`) }
  }
  const bound = (value: unknown): value is number => Number.isSafeInteger(value) && Number(value) >= 0 && Number(value) < data.fields.length,
    categories = Array.isArray(category.categoryIndexes) ? category.categoryIndexes : [], numeric = data.fields.map((_field, index) => index).filter(index => data.records.some(row => typeof row[index] === 'number')),
    values = Array.isArray(category.seriesIndexes) ? category.seriesIndexes : numeric.filter(index => index !== (categories[0] ?? 0)), legend = bodyRecord(style.legend)
  if (categories.some(value => !bound(value)) || values.some(value => !bound(value))) throw new RangeError('图表公开字段绑定超出数据源。')
  return compact({ type, title: bodyRecord(titles.title).content, subtitle: bodyRecord(titles.subtitle).content, theme: style.theme, palette: style.palette, options,
    categoryField: categories[0] ?? 0, valueFields: values, seriesToCategory: category.seriesToCategory,
    legend: { visible: legend.position !== 'hide', position: legend.position === undefined || legend.position === 'hide' ? 'bottom' : legend.position, font: legend.label ? font(bodyRecord(legend.label)) : undefined, ...pick(legend, ['selectMode', 'wrap']) },
    xAxis: axisLocal(bodyRecord(style.xAxis), bodyRecord(titles.xAxisTitle)), yAxis: axisLocal(bodyRecord(style.yAxis), bodyRecord(titles.yAxisTitle)), revision: 0 })
}
