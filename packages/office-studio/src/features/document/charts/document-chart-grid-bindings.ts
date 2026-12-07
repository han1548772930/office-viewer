import type { DocumentDrawingChartDTO } from '../../../domain/document-charts'
import type { ChartSemanticOptions, ChartSeriesOptions } from '../../../domain/model'

type ChartBindings = Pick<DocumentDrawingChartDTO, 'categoryField' | 'valueFields' | 'seriesToCategory' | 'options'>

/** Sheet structural edits preserve original axis identities. Apply those
 * identities to every chart selector whose index denotes a source field. */
export function remapDocumentChartGridBindings(chart: DocumentDrawingChartDTO, fields: ReadonlyMap<number, number>,
  rows: ReadonlyMap<number, number>): ChartBindings {
  const field = (index: number | undefined) => index === undefined ? undefined : fields.get(index)
  const fieldsAt = (indexes: readonly number[]) => indexes.flatMap(index => {
    const target = field(index)
    return target === undefined ? [] : [target]
  })
  const point = (index: number) => {
    const row = rows.get(index + 1)
    return row === undefined || row === 0 ? undefined : row - 1
  }
  const byIndex = <T>(values: Record<number, T>, map: (index: number) => number | undefined, project: (entry: T) => T) =>
    Object.fromEntries(Object.entries(values).flatMap(([index, entry]) => {
      const target = map(Number(index))
      return target === undefined ? [] : [[target, project(entry)]]
    }))
  const seriesStyle = (value: ChartSeriesOptions): ChartSeriesOptions => {
    const { nameField, dataPoints, ...style } = value
    const nextName = field(nameField)
    return { ...style, ...(nextName === undefined ? {} : { nameField: nextName }),
      ...(dataPoints ? { dataPoints: byIndex(dataPoints, point, entry => entry) } : {}) }
  }

  const valueFields = fieldsAt(chart.valueFields)
  const categoryField = field(chart.categoryField) ?? 0
  const seriesToCategory = chart.seriesToCategory && byIndex(chart.seriesToCategory, field, indexes => fieldsAt(indexes))
  const categoryMaps = seriesToCategory && Object.fromEntries(Object.entries(seriesToCategory).filter(([, indexes]) => indexes.length))
  if (!chart.options) return { categoryField, valueFields, ...(categoryMaps ? { seriesToCategory: categoryMaps } : {}) }

  const options: ChartSemanticOptions = { ...chart.options }
  if (options.allSeriesStyle) options.allSeriesStyle = seriesStyle(options.allSeriesStyle)
  if (options.series) options.series = byIndex(options.series, field, seriesStyle)
  if (options.namedSeries) options.namedSeries = options.namedSeries.map(entry => ({ ...entry, style: seriesStyle(entry.style) }))
  if (options.trendlines) options.trendlines = options.trendlines.flatMap(entry => {
    const seriesIndex = field(entry.seriesIndex)
    return seriesIndex === undefined ? [] : [{ ...entry, seriesIndex }]
  })
  if (options.errorBars) options.errorBars = options.errorBars.flatMap(entry => {
    const { plusIndex, minusIndex, ...style } = entry
    const seriesIndex = field(entry.seriesIndex), plus = field(plusIndex), minus = field(minusIndex)
    if (seriesIndex === undefined || entry.valueType === 'cust'
      && (entry.type !== 'minus' && plus === undefined || entry.type !== 'plus' && minus === undefined)) return []
    return [{ ...style, seriesIndex, ...(plus === undefined ? {} : { plusIndex: plus }), ...(minus === undefined ? {} : { minusIndex: minus }) }]
  })
  if (options.waterfall?.pointRoles) options.waterfall = { ...options.waterfall, pointRoles: options.waterfall.pointRoles.flatMap(entry => {
    const seriesIndex = field(entry.seriesIndex), dataPointIndex = point(entry.dataPointIndex)
    return seriesIndex === undefined || dataPointIndex === undefined ? [] : [{ ...entry, seriesIndex, dataPointIndex }]
  }) }
  if (options.pie?.sliceStyles) options.pie = { ...options.pie, sliceStyles: byIndex(options.pie.sliceStyles, point, entry => entry) }
  const secondaryPlot = options.pie?.secondaryPlot, split = secondaryPlot?.split
  if (options.pie && secondaryPlot && split?.pointIndexes) options.pie = { ...options.pie, secondaryPlot: { ...secondaryPlot,
    split: { ...split, pointIndexes: split.pointIndexes.flatMap(index => {
      const target = point(index)
      return target === undefined ? [] : [target]
    }) } } }
  if (options.mapping) {
    const { categoryIndexes, hierarchyIndexes, bubble, edge, chord, candlestick, gauge, ...retainedMapping } = options.mapping
    const mapping: NonNullable<ChartSemanticOptions['mapping']> = retainedMapping
    options.mapping = mapping
    const categories = categoryIndexes && fieldsAt(categoryIndexes)
    const hierarchy = hierarchyIndexes && fieldsAt(hierarchyIndexes)
    if (categories?.length) mapping.categoryIndexes = categories
    if (hierarchy?.length) mapping.hierarchyIndexes = hierarchy
    if (bubble) {
      const xIndex = field(bubble.xIndex), yIndex = field(bubble.yIndex), sizeIndex = field(bubble.sizeIndex)
      const labelIndex = field(bubble.labelIndex), seriesIndex = field(bubble.seriesIndex)
      if (xIndex !== undefined && yIndex !== undefined) mapping.bubble = { xIndex, yIndex,
        ...(sizeIndex === undefined ? {} : { sizeIndex }), ...(labelIndex === undefined ? {} : { labelIndex }),
        ...(seriesIndex === undefined ? {} : { seriesIndex }) }
    }
    for (const [kind, entry] of [['edge', edge], ['chord', chord]] as const) {
      if (!entry) continue
      const sourceIndex = field(entry.sourceIndex), targetIndex = field(entry.targetIndex), valueIndex = field(entry.valueIndex)
      if (sourceIndex !== undefined && targetIndex !== undefined) mapping[kind] = { sourceIndex, targetIndex,
        ...(valueIndex === undefined ? {} : { valueIndex }) }
    }
    if (candlestick) {
      const openIndex = field(candlestick.openIndex), highIndex = field(candlestick.highIndex)
      const lowIndex = field(candlestick.lowIndex), closeIndex = field(candlestick.closeIndex)
      if (highIndex !== undefined && lowIndex !== undefined && closeIndex !== undefined) mapping.candlestick = { highIndex, lowIndex, closeIndex,
        ...(openIndex === undefined ? {} : { openIndex }) }
    }
    if (gauge) {
      const valueIndex = field(gauge.valueIndex), labelIndex = field(gauge.labelIndex)
      if (valueIndex !== undefined) mapping.gauge = { valueIndex, ...(labelIndex === undefined ? {} : { labelIndex }) }
    }
  }
  return { categoryField, valueFields, ...(categoryMaps ? { seriesToCategory: categoryMaps } : {}), options }
}
