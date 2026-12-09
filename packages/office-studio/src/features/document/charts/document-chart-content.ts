import type { ChartRenderInput } from '../../../domain/chart-render'
import type { DrawCommand } from '../../../rendering/contracts'
import type { ChartData, ChartLayout, ChartPoint } from '../../charts/chart-engine'
import { deriveChartData, chartHierarchyPointStyle, chartPointStyle, chartSeriesKind, type ChartComputedStatistics, type ChartDerivedData } from '../../charts/chart-derived'
import { layoutDerivedChartData } from '../../charts/chart-layout'
import { drawDerivedChartData } from '../../charts/chart-draw'
import { chartPalette, chartSeriesStyle } from '../../charts/chart-options'
import { resolveChartType } from '../../charts/chart-catalog'
import { chartPieAggregateStyle, chartPieSliceStyle, isChartCompoundPie } from '../../charts/chart-pie'
import { chartCandlestickState, chartCandlestickStyle } from '../../charts/chart-candlestick'
import { chartArc, formatChartNumber, type ChartVector } from '../../charts/chart-geometry'
import { chartAxisPointerCommands, chartAxisPointerGeometry, supportsChartAxisPointer } from '../../charts/chart-axis-pointer'
import { chartCanvasCommandElement, chartCanvasContentPoint, type ChartCanvasElement } from '../../charts/chart-element-interaction'
import { chartSunburstContentTooltip, chartTreemapContentTooltip, type ChartContentTooltip } from '../../charts/chart-content-tooltip'
import { chartSunburstTotal, resolveChartSunburstLabel } from '../../charts/chart-sunburst'
import { createChartSankeyScene } from '../../charts/chart-sankey-draw'
import { createChartChordScene } from '../../charts/chart-chord-draw'
import { createChartRelationScene } from '../../charts/chart-relation-draw'
import { chartChordContentTooltip } from '../../charts/chart-chord-interaction'
import { chartRelationContentTooltip } from '../../charts/chart-relation-interaction'
import { CHART_WATERFALL_GLOBAL_SERIES } from '../../charts/chart-statistics'
import type { ChartRenderTheme } from '../../charts/chart-theme'
import { assertChartPreparationCurrent, assertChartPreparationMemory, type ChartComputePreparationContext } from '../../charts/chart-compute-lifecycle'
import { DocumentChartHitIndex, type DocumentChartContentHit } from './document-chart-hit'

export interface DocumentChartHoverContent { content?: ChartContentTooltip; commands: readonly DrawCommand[] }
export interface DocumentChartContentFrame {
  commands: DrawCommand[]
  data: ChartData
  derived: ChartDerivedData
  layout: ChartLayout
  estimatedInteractionBytes: number
  contentAt(point: ChartVector): DocumentChartHoverContent
}
export interface DocumentChartContentPreparationContext extends ChartComputePreparationContext {
  /** The owner can evict older frames before admitting more retained facts.
   * Bytes include the commands and interaction index of this frame only. */
  reserveMemory?: (bytes: number) => void
}

/** The editor retains the very same derived data, layout and scene that it
 * paints. Hover only queries indexed commands and already formatted facts;
 * it never reads the embedded records or runs a second chart engine. */
export function prepareDocumentChartContent(source: ChartData, chart: ChartRenderInput, theme: ChartRenderTheme = {}, statistics?: ChartComputedStatistics, context: DocumentChartContentPreparationContext = {}): DocumentChartContentFrame {
  assertChartPreparationCurrent(context)
  const derived = deriveChartData(source, chart, statistics), data = derived.data, palette = chartPalette(chart, theme.palette),
    layout = layoutDerivedChartData(derived, chart, palette), index = new DocumentChartHitIndex(layout.frame),
    textColor = chart.options?.appearance?.font?.color ?? theme.textColor ?? '#334155',
    sankey = layout.sankey ? createChartSankeyScene(data, chart, layout.sankey, textColor, palette, layout.frame) : undefined,
    chord = layout.chord ? createChartChordScene(data, chart, layout.chord, theme, palette, layout.frame) : undefined,
    relation = layout.relation ? createChartRelationScene(data, chart, layout.relation, theme, palette, layout.frame) : undefined,
    commands = drawDerivedChartData(derived, chart, theme, palette, layout, sankey, chord, relation),
    pointer = supportsChartAxisPointer(chart) ? chartAxisPointerGeometry(data, chart, layout, theme) : undefined
  const descriptor = resolveChartType(chart.type), facts = new Map<string, ChartContentTooltip | undefined>(),
    pointMaps = layout.series.map(series => new Map(series.points.map(point => [point.categoryIndex, point]))),
    candles = new Map((data.candles ?? []).flatMap(candle => candle ? [[candle.categoryIndex, candle] as const] : [])),
    boxes = new Map(derived.boxes?.map(box => [box.seriesPosition, box])),
    sampleData = statistics?.preparedData ?? source
  let factBytes = 0, lookupBytes = layout.series.reduce((bytes, series) => bytes + series.points.length * 64, 0) + (candles.size + boxes.size) * 64
  let sceneBytes = commands.length * 256
  for (const command of commands) {
    if (command.kind === 'text') sceneBytes += (command.text.length + command.font.length + command.color.length) * 2
    else if (command.kind === 'polygon') sceneBytes += command.points.length * 48
    else if (command.kind === 'image') throw new TypeError('文档图表场景包含尚未计量的位图资源。')
  }
  const pointerBytes = (pointer?.categories.length ?? 0) * 48, guard = () => {
    const bytes = sceneBytes + index.estimatedBytes + factBytes + lookupBytes + pointerBytes
    assertChartPreparationMemory(bytes, context); context.reserveMemory?.(bytes); assertChartPreparationCurrent(context)
  }
  guard(); assertChartPreparationCurrent(context)
  const remember = (key: string, build: () => ChartContentTooltip | undefined): ChartContentTooltip | undefined => {
    if (!facts.has(key)) {
      const value = build(); facts.set(key, value)
      factBytes += 96 + key.length * 2 + (value ? 64 + value.title.length * 2 + value.lines.reduce((bytes, line) => bytes + 32 + line.length * 2, 0) : 0)
      guard()
    }
    return facts.get(key)
  }
  const pointFact = (position: number, categoryIndex: number): ChartContentTooltip | undefined => remember(`point:${position}:${categoryIndex}`, () => {
    if (chart.type === 'boxplot') {
      const box = boxes.get(position), sample = sampleData.series[position], value = sample?.values[categoryIndex]
      if (!box || !sample || value == null || !Number.isFinite(value)) return
      const format = chartSeriesStyle(chart, box.field, box.seriesPosition, palette, box.sourceName).label?.format
      return { title: sample.categories?.[categoryIndex] ?? sampleData.categories[categoryIndex] ?? box.name,
        lines: [`${box.name}: ${format ? formatChartNumber(value, format) : sample.formattedValues?.[categoryIndex] ?? formatChartNumber(value)}`, '异常值'] }
    }
    const series = data.series[position], point = pointMaps[position]?.get(categoryIndex), candle = chart.type === 'candlestick' ? candles.get(categoryIndex) : undefined,
      value = candle?.close ?? point?.value ?? series?.values[categoryIndex]
    if (!series || value == null || !Number.isFinite(value)) return
    const sourceName = series.sourceName ?? series.name, perCategory = ['pie', 'wordCloud', 'gauge', 'funnel'].includes(descriptor.family),
      base = chartSeriesStyle(chart, series.field, perCategory ? categoryIndex : position, palette, sourceName),
      style = chart.type === 'candlestick' && candle ? chartCandlestickStyle(chart, series.field, categoryIndex, chartCandlestickState(candle), palette, sourceName)
        : descriptor.family === 'pie' && !descriptor.threeD ? isChartCompoundPie(chart.type) && categoryIndex === data.categories.length
          ? chartPieAggregateStyle(chart, series, categoryIndex, palette) : chartPieSliceStyle(chart, series, categoryIndex, palette)
          : chartPointStyle(base, categoryIndex, chart.type),
      name = style.name ?? series.name, title = point?.category ?? series.categories?.[categoryIndex] ?? data.categories[categoryIndex] ?? '',
      format = chart.type === 'gauge' ? chart.options?.gauge?.detail?.format ?? chart.options?.gauge?.label?.format ?? style.label?.format
        : descriptor.family === 'pie' && !descriptor.threeD ? chart.options?.pie?.label?.format ?? style.label?.format : style.label?.format,
      formatted = format ? formatChartNumber(value, format) : series.formattedValues?.[categoryIndex] ?? formatChartNumber(value), lines: string[] = []
    if (chart.type === 'candlestick') {
      if (!candle) return
      if (candle.open !== undefined) lines.push(`开盘: ${formatChartNumber(candle.open, format)}`)
      lines.push(`最高: ${formatChartNumber(candle.high, format)}`, `最低: ${formatChartNumber(candle.low, format)}`, `收盘: ${formatChartNumber(candle.close, format)}`)
    } else {
      if (chart.type === 'scatter' || chart.type === 'bubble') { const x = series.xValues?.[categoryIndex]; if (x != null) lines.push(`X: ${formatChartNumber(x, chart.xAxis.format)}`) }
      lines.push(`${name}: ${formatted}`)
      if (chart.type === 'bubble') { const size = series.sizeValues?.[categoryIndex]; if (size != null) lines.push(`大小: ${formatChartNumber(size)}`) }
    }
    return { title, lines }
  })
  const seriesFacts = new Map<number, (point: ChartVector) => ChartContentTooltip | undefined>()
  const seriesFact = (position: number) => {
    let query = seriesFacts.get(position)
    if (!query) {
      const values = (layout.series[position]?.points ?? []).map(point => ({ point, content: pointFact(position, point.categoryIndex) }))
      values.sort((a, b) => (layout.horizontal ? a.point.y - b.point.y : a.point.x - b.point.x) || a.point.categoryIndex - b.point.categoryIndex)
      const series = data.series[position], spatial = descriptor.family === 'radar' || !!series && chartSeriesKind(chart, series.field, position, series.sourceName ?? series.name).threeD
      lookupBytes += values.length * (spatial ? 144 : 48)
      guard()
      query = spatial ? spatialFacts(values) : point => nearest(values, point, layout.horizontal)?.content
      seriesFacts.set(position, query)
    }
    return query
  }
  const waterfallFacts = new Map<string, (point: ChartVector) => ChartContentTooltip | undefined>()
  let paretoQuery: ((point: ChartVector) => ChartContentTooltip | undefined) | undefined
  const forElement = (element: ChartCanvasElement): ((point: ChartVector) => ChartContentTooltip | undefined) | undefined => {
    if (element.kind === 'dataPoint' || element.kind === 'dataLabel') { const content = pointFact(element.binding.sourcePosition, element.dataIndex); return content ? () => content : undefined }
    const direct = element.kind === 'mark' ? element.directEdit : element.kind === 'series' ? { kind: 'seriesStyle' as const, binding: element.binding } : undefined
    if (!direct) return
    if (direct.kind === 'seriesStyle') {
      if (chart.type !== 'boxplot') return seriesFact(direct.binding.sourcePosition)
      const content = remember(`box:${direct.binding.sourcePosition}`, () => {
        const box = boxes.get(direct.binding.sourcePosition), values = box?.statistics
        if (!box || !values) return
        const format = chartSeriesStyle(chart, box.field, box.seriesPosition, palette, box.sourceName).label?.format
        return { title: box.name, lines: ([['最小值', values.min], ['第一四分位数', values.q1], ['中位数', values.median], ['第三四分位数', values.q3], ['最大值', values.max]] as const)
          .map(([name, value]) => `${name}: ${formatChartNumber(value, format)}`) }
      })
      return content ? () => content : undefined
    }
    if (direct.kind === 'pieSliceStyle' || direct.kind === 'pieAggregateStyle') {
      const categoryIndex = direct.kind === 'pieSliceStyle' ? direct.sourcePointIndex : direct.aggregateIndex, content = pointFact(0, categoryIndex)
      return content ? () => content : undefined
    }
    if (direct.kind === 'paretoStyle') {
      if (direct.part === 'bar') return seriesFact(0)
      if (!paretoQuery) {
        const rows = (layout.series[0]?.points ?? []).map(point => ({ point, content: remember(`pareto:${point.categoryIndex}`, () => ({ title: point.category,
          lines: [`累计百分比: ${formatChartNumber(derived.pareto?.cumulativePercent[point.categoryIndex] ?? 0)}%`] })) }))
        rows.sort((a, b) => a.point.x - b.point.x); lookupBytes += rows.length * 48; guard()
        paretoQuery = point => nearest(rows, point)?.content
      }
      return paretoQuery
    }
    if (direct.kind === 'waterfallStyle') {
      const position = direct.binding?.sourcePosition ?? CHART_WATERFALL_GLOBAL_SERIES, key = `${position}:${direct.part}`
      let query = waterfallFacts.get(key)
      if (!query) {
        const rows = (layout.waterfall?.points ?? []).filter(point => point.seriesPosition === position && point.waterfallRole === direct.part).map(point => ({ point,
          content: remember(`waterfall:${position}:${point.categoryIndex}:${point.dataPointIndex}`, () => {
            const series = data.series[position], style = series && chartSeriesStyle(chart, series.field, position, palette, series.sourceName ?? series.name)
            return { title: point.category, lines: [`${style?.name ?? series?.name ?? '小计'}: ${formatChartNumber(point.value, style?.label?.format)}`] }
          }) }))
        rows.sort((a, b) => a.point.x - b.point.x); lookupBytes += rows.length * 48; guard()
        query = point => nearest(rows, point)?.content; waterfallFacts.set(key, query)
      }
      return query
    }
  }
  const hierarchyTotal = layout.sunburst ? chartSunburstTotal(data.hierarchy ?? []) : 0
  const hierarchyFact = (mode: 'treemap' | 'sunburst', layoutIndex: number) => remember(`${mode}:${layoutIndex}`, () => {
    const source = data.series[0], fieldName = data.hierarchyValueFieldName ?? source?.name ?? ''
    if (mode === 'treemap') { const rect = layout.treemap?.[layoutIndex]; return rect && chartTreemapContentTooltip({ semanticNode: rect.node }, { fieldName }) }
    const sector = layout.sunburst?.[layoutIndex]
    if (!source || !sector) return
    const style = chartHierarchyPointStyle(chart, source.field, sector, palette, source.sourceName ?? source.name), label = resolveChartSunburstLabel(chart, style.label),
      item = sector.renderNode, selfValue = item.node.selfValue ?? item.node.value
    return chartSunburstContentTooltip({ value: item.value, formattedValue: item.formattedValue, semanticPath: item.path,
      semanticSelfValue: selfValue, semanticChildValue: item.node.value - selfValue },
    { fieldName, total: hierarchyTotal, format: label.format, date1904: data.date1904 })
  })
  const sceneFacts = new Map<DrawCommand, ChartContentTooltip>()
  const sankeyNodes = new Map(sankey?.layout.nodes.map(node => [node.index, node])), sankeyLinks = new Map(sankey?.layout.links.map(link => [link.index, link]))
  for (const scene of [sankey, chord, relation]) if (scene) for (const mark of scene.marks) {
    const content = scene === chord ? chartChordContentTooltip(chord!, mark) : scene === relation ? chartRelationContentTooltip(relation!, mark) : (() => {
      const node = sankeyNodes.get(mark.index), link = sankeyLinks.get(mark.index),
        value = mark.kind === 'node' ? node?.value : link?.value, title = mark.kind === 'node' ? node?.name : link ? `${link.source} → ${link.target}` : undefined
      return value === undefined || title === undefined ? undefined : { title, lines: [`${data.series[0]?.name ?? '权重'}: ${formatChartNumber(value)}`] }
    })()
    if (content) {
      factBytes += 128 + content.title.length * 2 + content.lines.reduce((bytes, line) => bytes + 32 + line.length * 2, 0)
      lookupBytes += mark.commands.length * 64; guard()
      for (const command of mark.commands) sceneFacts.set(command, content)
    }
  }
  for (const command of commands) {
    const point = chartCanvasContentPoint(command), content = sceneFacts.get(command) ?? (point?.kind === 'point' ? pointFact(point.sourcePosition, point.dataIndex)
      : point?.kind === 'hierarchy' ? hierarchyFact(point.mode, point.layoutIndex) : undefined),
      element = chartCanvasCommandElement(command), provider = content ? () => content : point?.kind === 'series' ? seriesFact(point.sourcePosition)
        : !('chartCanvasContentPoint' in command) && element ? forElement(element) : undefined
    if (provider) { index.add(command, provider); guard() }
  }
  assertChartPreparationCurrent(context)
  return { commands, data, derived, layout, estimatedInteractionBytes: index.estimatedBytes + factBytes + lookupBytes + pointerBytes,
    contentAt(point) {
      const hit = index.hit(point), guides = pointer ? chartAxisPointerCommands(pointer, point) : []
      return { content: hit?.content, commands: [...guides, ...highlight(hit, theme.axisColor ?? '#64748b')].map(command => ({ ...command, drawingOverlay: true })) }
    } }
}

/** Radar and projected 3D paths are not monotone in their base-axis coordinate.
 * Build a balanced spatial index once, then query only accepted layout points. */
function spatialFacts(rows: Array<{ point: ChartPoint; content?: ChartContentTooltip }>): (point: ChartVector) => ChartContentTooltip | undefined {
  interface Node { row: typeof rows[number]; axis: 'x' | 'y'; left?: Node; right?: Node }
  const build = (items: typeof rows, depth: number): Node | undefined => {
    if (!items.length) return
    const axis = depth % 2 ? 'y' : 'x', middle = items.length >>> 1
    items.sort((a, b) => a.point[axis] - b.point[axis] || a.point.categoryIndex - b.point.categoryIndex)
    return { row: items[middle]!, axis, left: build(items.slice(0, middle), depth + 1), right: build(items.slice(middle + 1), depth + 1) }
  }
  const root = build(rows.filter(row => row.content && Number.isFinite(row.point.x) && Number.isFinite(row.point.y)), 0)
  return point => {
    let best: Node | undefined, distance = Infinity
    const visit = (node: Node | undefined): void => {
      if (!node) return
      const dx = node.row.point.x - point.x, dy = node.row.point.y - point.y, candidate = dx * dx + dy * dy
      if (candidate < distance || candidate === distance && node.row.point.categoryIndex < (best?.row.point.categoryIndex ?? Infinity)) { best = node; distance = candidate }
      const delta = point[node.axis] - node.row.point[node.axis], near = delta < 0 ? node.left : node.right, far = delta < 0 ? node.right : node.left
      visit(near); if (delta * delta <= distance) visit(far)
    }
    visit(root); return best?.row.content
  }
}

function nearest<T extends { point: Pick<ChartPoint, 'x' | 'y'> }>(rows: readonly T[], point: ChartVector, horizontal = false): T | undefined {
  const value = horizontal ? point.y : point.x, coordinate = (row: T) => horizontal ? row.point.y : row.point.x
  let low = 0, high = rows.length
  while (low < high) { const mid = (low + high) >>> 1; if (coordinate(rows[mid]!) < value) low = mid + 1; else high = mid }
  const left = rows[low - 1], right = rows[low]
  return left && (!right || Math.abs(coordinate(left) - value) <= Math.abs(coordinate(right) - value)) ? left : right
}
function highlight(hit: DocumentChartContentHit | undefined, color: string): DrawCommand[] {
  if (!hit) return []
  const shape = hit.shape, commands: DrawCommand[] = []
  const line = (first: ChartVector, last: ChartVector) => commands.push({ kind: 'line', x1: first.x, y1: first.y, x2: last.x, y2: last.y, color, width: 1.5,
    clip: shape.clip, ...('matrix' in shape ? { matrix: shape.matrix, localClip: shape.localClip } : {}) })
  if (shape.kind === 'sector') {
    for (const radius of [shape.inner, shape.outer]) { const arc = chartArc(shape.center, radius, shape.start, Math.min(shape.end, shape.start + Math.PI * 2)); for (let i = 1; i < arc.length; i++) line(arc[i-1]!, arc[i]!) }
  } else if (shape.kind === 'polygon') for (let i = 0; i < shape.points.length; i++) line(shape.points[i]!, shape.points[(i+1)%shape.points.length]!)
  else if (shape.kind === 'rect') commands.push({ ...shape, fill: 'transparent', stroke: color, strokeWidth: 1.5 })
  else if (shape.kind === 'line') commands.push({ ...shape, color, width: (shape.width ?? 1) + 1 })
  else commands.push({ kind: 'rect', ...hit.bounds, fill: 'transparent', stroke: color, strokeWidth: 1, clip: shape.clip })
  return commands
}
