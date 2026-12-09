import type { ChartRenderInput } from '../../domain/chart-render'
import type { ChartAxisOptions, ChartLineOptions, ChartSeriesFillPattern, ChartPointShape } from '../../domain/model';
import type { DrawCommand, RenderRect } from '../../rendering/contracts'
import type { ChartData, ChartLayout, ChartPoint } from './chart-engine'
import { resolveChartType } from './chart-catalog'
import { chartMarkerBorder, chartPalette, chartSeriesStyle, definedChartStyleFields } from './chart-options'
import { chartPointStyle } from './chart-derived'
import {
  chartAxisExtent, chartAxisRatio, chartAxisTicks, chartColorOpacity, chartFont, chartLine, chartPolygon, chartShade, chartSymbol, formatChartNumber,
  type ChartVector3,
} from './chart-geometry'
import { chartInterpolate, finiteChartValue } from './chart-math'
import { chartAxisTitleCommand, chartAxisTitleFont } from './chart-axis-title'
import { chartDateAxisLabel, chartDateCoordinate } from './chart-date-axis'
import { chartXAxisSelection } from './chart-x-axis'
import { chartFillPatternPaint } from './chart-fill-pattern'
import type { ChartAutomaticGradient } from './chart-auto-gradient'
import { isChartGradient } from './chart-color'
import { chartGradientPointBounds, chartMarkerPathPaint, createChartMarkGradient } from './chart-gradient'
import { resolveChartAreaLineStyle } from './chart-line-and-area'
import { chartLineSegment, type ChartLinePathPoint } from './chart-line-path'
import { chartAxisBands, chartAxisGridLine } from './chart-axis-bands'
import { tagChartCanvasContentCommands, type ChartCanvasContentPoint } from './chart-element-interaction'

interface Chart3DFace { points: ChartVector3[]; color: string; border?: ChartLineOptions; pattern?: ChartSeriesFillPattern; gradient?: ChartAutomaticGradient; line?: boolean; marker?: { size: number; shape: ChartPointShape }; content?: ChartCanvasContentPoint }
interface Chart3DSeriesPoint extends ChartLinePathPoint { value: number; base: number; baseY: number; sequenceIndex: number }
export interface Chart3DScene { commands: DrawCommand[]; points: ChartPoint[][] }

/** Applies camera rotation and perspective to authored geometry; it does not change source values. */
export function chart3DScene(data: ChartData, chart: ChartRenderInput, layout: ChartLayout, textColor = '#64748b', palette = chartPalette(chart), emitCommands = true): Chart3DScene {
  const descriptor = resolveChartType(chart.type), { plot } = layout, project = chart3DProjector(plot, chart)
  const commands: DrawCommand[] = [], faces: Chart3DFace[] = [], points: ChartPoint[][] = data.series.map(() => [])
  if (!data.categories.length || !data.series.length) return { commands, points }
  let faceContent: ChartCanvasContentPoint | undefined
  const descriptors = data.series.map((source, index) => chart.type === 'combination'
    ? resolveChartType(chartSeriesStyle(chart, source.field, index, palette, source.sourceName ?? source.name).type ?? (index === 0 ? 'column' : 'line')) : descriptor)
  const depthSeries = descriptors.flatMap((kind, index) => kind.threeD ? [index] : [])
  const flatBars = descriptors.flatMap((kind, index) => !kind.threeD && (kind.family === 'bar' || kind.family === 'column') && !kind.stacked ? [index] : [])
  const horizontal = layout.horizontal, count = Math.max(1, data.categories.length), seriesCount = Math.max(1, depthSeries.length)
  const xSelection = chartXAxisSelection(chart, data.series)
  const ratio = (value: number): number => chartAxisRatio(value, layout.min, layout.max, chart.yAxis)
  const categoryRatio = (index: number): number => layout.categoryPositions ? layout.categoryPositions[index] ?? NaN : chart.xAxis.reverse ? 1 - (index + 0.5) / count : (index + 0.5) / count
  const seriesCategoryRatio = (seriesIndex: number, index: number): number => {
    const source = data.series[seriesIndex]!, secondary = xSelection.secondary[seriesIndex], axis = xSelection.axes[seriesIndex]!
    const numeric = secondary ? xSelection.secondaryNumeric : xSelection.numeric
    if (!numeric) {
      const ratio = (index + 0.5) / Math.max(1, source.categories?.length ?? count)
      return axis.reverse ? 1 - ratio : ratio
    }
    const min = secondary ? layout.secondaryXMin : layout.xMin, max = secondary ? layout.secondaryXMax : layout.xMax
    const dates = secondary ? layout.secondaryDateAxis : layout.dateAxis
    const serial = (source.categoryDateValues ?? data.categoryDateValues)?.[index]
    const value = dates ? serial == null ? NaN : chartDateCoordinate(serial, axis.baseTimeUnit, Boolean(data.date1904)) ?? NaN : source.xValues?.[index] ?? NaN
    return min === undefined || max === undefined ? NaN : chartAxisRatio(value, min, max, axis)
  }
  const depthRatio = (value: number): number => chart.options?.depthAxis?.reverse ? 1 - value : value
  const world = (category: number, value: number, depth: number): ChartVector3 => horizontal ? { x: value, y: 1 - category, z: depth } : { x: category, y: value, z: depth }
  const addFace = (vertices: ChartVector3[], color: string, border?: ChartLineOptions, pattern?: ChartSeriesFillPattern, gradient?: ChartAutomaticGradient): void => { if (emitCommands) faces.push({ points: vertices.map(project), color, border, pattern, gradient, content: faceContent }) }
  const baseline = chart.yAxis.scaleType === 'log' ? layout.min : Math.max(layout.min, Math.min(layout.max, 0))
  if (descriptor.family === 'pie') {
    const source = data.series[0]!, scale = source.values.reduce<number>((max, value) => Math.max(max, value ?? 0), 0) || 1
    const total = source.values.reduce<number>((sum, value) => sum + Math.max(0, (value ?? 0) / scale), 0)
    let start = (chart.options?.pie?.startAngle ?? -90) * Math.PI / 180
    const height = Math.max(0.04, Math.min(0.38, (chart.options?.threeD?.view?.depthPercent ?? 100) / 500))
    source.values.forEach((value, categoryIndex) => {
      if (value === null || value <= 0 || total <= 0) return
      faceContent = { kind: 'point', sourcePosition: 0, dataIndex: categoryIndex }
      const end = start + (value / scale) / total * Math.PI * 2, middle = (start + end) / 2
      const style = chartPointStyle(chartSeriesStyle(chart, source.field, categoryIndex, palette, source.sourceName ?? source.name), categoryIndex, chart.type)
      const color = chartColorOpacity(style.color ?? palette[categoryIndex % palette.length]!, style.fillOpacity ?? 1)
      const pattern = (shade = 1) => chartFillPatternPaint(style.fillPattern, style.fillOpacity ?? 1, shade)
      const explosion = Math.min(0.18, (chart.options?.pie?.explosion ?? 0) / 100 * 0.5)
      const cx = 0.5 + Math.cos(middle) * explosion, cz = 0.5 + Math.sin(middle) * explosion
      const radial = (angle: number, level: number): ChartVector3 => ({ x: cx + Math.cos(angle) * 0.43, y: level, z: cz + Math.sin(angle) * 0.43 })
      const steps = Math.max(2, Math.ceil((end - start) / (Math.PI / 48)))
      const markBounds = emitCommands && isChartGradient(style.color) ? chartGradientPointBounds((function* (): Generator<ChartVector3> {
        yield project({ x: cx, y: 0, z: cz }); yield project({ x: cx, y: height, z: cz })
        for (let index = 0; index <= steps; index++) {
          const angle = start + (end - start) * index / steps
          yield project(radial(angle, 0)); yield project(radial(angle, height))
        }
      })()) : plot
      const gradient = (shade = 1) => createChartMarkGradient(chart, { ...style, color: style.color ?? palette[categoryIndex % palette.length]! }, 'pie', { shade }, markBounds)
      if (emitCommands) {
        for (let index = 0; index < steps; index++) {
          const a = start + (end - start) * index / steps, b = start + (end - start) * (index + 1) / steps
          addFace([radial(a, 0), radial(b, 0), radial(b, height), radial(a, height)], chartShade(color, 0.67), style.border, pattern(0.67), gradient(0.67))
          addFace([{ x: cx, y: height, z: cz }, radial(a, height), radial(b, height)], color, undefined, pattern(), gradient())
        }
        addFace([{ x: cx, y: 0, z: cz }, radial(start, 0), radial(start, height), { x: cx, y: height, z: cz }], chartShade(color, 0.8), style.border, pattern(0.8), gradient(0.8))
        addFace([{ x: cx, y: 0, z: cz }, radial(end, 0), radial(end, height), { x: cx, y: height, z: cz }], chartShade(color, 0.74), style.border, pattern(0.74), gradient(0.74))
      }
      const anchor = project({ x: cx + Math.cos(middle) * 0.28, y: height, z: cz + Math.sin(middle) * 0.28 })
      points[0]!.push({ x: anchor.x, y: anchor.y, value, category: data.categories[categoryIndex] ?? '', categoryIndex })
      start = end
    })
  } else {
    const rightAxis: ChartAxisOptions = chart.options?.rightYAxis ?? { scaleType: 'linear' }
    const rightExtent = layout.rightMin === undefined || layout.rightMax === undefined ? chartAxisExtent([], rightAxis) : { min: layout.rightMin, max: layout.rightMax }
    if (emitCommands) {
      const front = depthRatio(0), back = depthRatio(1), floorRatio = ratio(baseline)
      const floor = [world(0, floorRatio, front), world(1, floorRatio, front), world(1, floorRatio, back), world(0, floorRatio, back)].map(project)
      chartPolygon(commands, floor, chart.options?.appearance?.background ?? 'rgba(148, 163, 184, 0.06)', undefined, plot)
      const categoryBoundaries = layout.dateAxis ? (layout.dateTicks ?? []).map(tick => chartAxisRatio(tick.value, layout.xMin!, layout.xMax!, chart.xAxis))
        : Array.from({ length: count + 1 }, (_unused, index) => index / count)
      for (const { start, end, fill } of chartAxisBands(chart.xAxis, categoryBoundaries)) {
        chartPolygon(commands, [world(start, floorRatio, front), world(end, floorRatio, front),
          world(end, floorRatio, back), world(start, floorRatio, back)].map(project), fill, undefined, plot)
      }
      const depthAxis = chart.options?.depthAxis ?? {}
      for (const { start, end, fill } of chartAxisBands(depthAxis, Array.from({ length: seriesCount + 1 }, (_unused, index) => depthRatio(index / seriesCount)))) {
        chartPolygon(commands, [world(0, floorRatio, start), world(1, floorRatio, start),
          world(1, floorRatio, end), world(0, floorRatio, end)].map(project), fill, undefined, plot)
      }
      const axisScene = (axis: ChartAxisOptions, min: number, max: number, right = false): void => {
        const axisRatio = (value: number): number => chartAxisRatio(value, min, max, axis)
        const category = horizontal ? right ? 0 : 1 : right ? 1 : 0
        const ticks = chartAxisTicks(min, max, axis)
        for (const { start, end, fill } of chartAxisBands(axis, ticks.map(axisRatio))) {
          chartPolygon(commands, [world(0, start, back), world(1, start, back),
            world(1, end, back), world(0, end, back)].map(project), fill, undefined, plot)
          chartPolygon(commands, [world(category, start, front), world(category, start, back),
            world(category, end, back), world(category, end, front)].map(project), fill, undefined, plot)
        }
        chartLine(commands, project(world(category, axisRatio(min), front)), project(world(category, axisRatio(max), front)), axis.line, textColor, plot)
        for (const [index, value] of ticks.entries()) {
          const a = project(world(category, axisRatio(value), front)), b = project(world(1 - category, axisRatio(value), front)), c = project(world(category, axisRatio(value), back))
          chartLine(commands, a, b, chartAxisGridLine(axis, index), '#cbd5e1', plot)
          chartLine(commands, a, c, chartAxisGridLine(axis, index), '#cbd5e1', plot)
          if (axis.tick?.visible) {
            const length = (axis.tick.length ?? 4) * (axis.tick.position === 'inside' ? -1 : 1)
            chartLine(commands, a, { x: a.x + (horizontal ? 0 : length * (right ? 1 : -1)), y: a.y + (horizontal ? length * (right ? -1 : 1) : 0) }, axis.tick, textColor)
          }
          if (axis.label?.visible !== false) commands.push({ kind: 'text', x: a.x + (horizontal ? 0 : right ? 6 : -6), y: a.y + (horizontal ? right ? -6 : 6 : 0),
            text: `${formatChartNumber(value, axis.format)}${descriptor.percent && !axis.format ? '%' : ''}`, font: chartFont({ ...chart.options?.appearance?.font, ...axis.label }, 10), color: axis.label?.color ?? textColor,
            align: horizontal ? 'center' : right ? 'left' : 'right', baseline: horizontal ? right ? 'bottom' : 'top' : 'middle', rotation: axis.label?.rotate, clip: layout.frame })
        }
        const offset = Math.max(28, (chartAxisTitleFont(chart, axis).fontSize ?? 11) + 17)
        const titlePoint = (value: number): { x: number; y: number } => {
          const anchor = project(world(category, value, front))
          return { x: anchor.x + (horizontal ? 0 : right ? offset : -offset), y: anchor.y + (horizontal ? right ? -offset : offset : 0) }
        }
        const title = chartAxisTitleCommand(chart, axis, titlePoint(0), titlePoint(1), textColor, horizontal ? 0 : right ? 90 : -90, layout.frame)
        if (title) commands.push(title)
      }
      axisScene(chart.yAxis, layout.min, layout.max)
      if (data.series.some((source, index) => chartSeriesStyle(chart, source.field, index, palette, source.sourceName ?? source.name).rightAxis)) axisScene(rightAxis, rightExtent.min, rightExtent.max, true)
      chartLine(commands, project(world(0, floorRatio, front)), project(world(1, floorRatio, front)), chart.xAxis.line, textColor, plot)
      const categoryTicks = layout.dateAxis ? (layout.dateTicks ?? []).map(tick => ({
        category: chartDateAxisLabel(tick.serial, chart.xAxis, layout.date1904, (layout.dateSourceMax ?? 1) - (layout.dateSourceMin ?? 0)), coordinate: chartAxisRatio(tick.value, layout.xMin!, layout.xMax!, chart.xAxis) }))
        : data.categories.map((category, index) => ({ category, coordinate: categoryRatio(index) }))
      categoryTicks.forEach(({ category, coordinate }, index) => {
        if (!Number.isFinite(coordinate)) return
        const point = project(world(coordinate, floorRatio, front))
        const gridLine = chartAxisGridLine(chart.xAxis, index)
        chartLine(commands, point, project(world(coordinate, floorRatio, back)), layout.dateAxis ? { visible: false, ...definedChartStyleFields(gridLine) } : gridLine, '#cbd5e1', plot)
        if (chart.xAxis.tick?.visible) {
          const length = (chart.xAxis.tick.length ?? 4) * (chart.xAxis.tick.position === 'inside' ? -1 : 1)
          chartLine(commands, point, { x: point.x + (horizontal ? -length : 0), y: point.y + (horizontal ? 0 : length) }, chart.xAxis.tick, textColor)
        }
        if (chart.xAxis.label?.visible !== false) commands.push({ kind: 'text', x: point.x + (horizontal ? -8 : 0), y: point.y + (horizontal ? 0 : 12), text: category,
          font: chartFont({ ...chart.options?.appearance?.font, ...chart.xAxis.label }, 10), color: chart.xAxis.label?.color ?? textColor, align: horizontal ? 'right' : 'center', baseline: 'middle', rotation: chart.xAxis.label?.rotate,
          maxWidth: horizontal ? Math.max(12, plot.x - layout.frame.x - 12) : Math.max(12, plot.width / (layout.dateAxis ? Math.max(1, categoryTicks.length) : count)), clip: layout.frame })
      })
      const xTitleOffset = Math.max(32, (chartAxisTitleFont(chart, chart.xAxis).fontSize ?? 11) + 21)
      const xTitlePoint = (value: number): { x: number; y: number } => {
        const point = project(world(value, floorRatio, front))
        return { x: point.x + (horizontal ? -xTitleOffset : 0), y: point.y + (horizontal ? 0 : xTitleOffset) }
      }
      const xTitle = chartAxisTitleCommand(chart, chart.xAxis, xTitlePoint(0), xTitlePoint(1), textColor, horizontal ? -90 : 0, layout.frame)
      if (xTitle) commands.push(xTitle)
      chartLine(commands, project(world(1, floorRatio, front)), project(world(1, floorRatio, back)), depthAxis.line, textColor, plot)
      depthSeries.forEach((seriesIndex, index) => {
        const source = data.series[seriesIndex]!, depth = depthRatio((index + 0.5) / seriesCount), point = project(world(1, floorRatio, depth))
        chartLine(commands, point, project(world(0, floorRatio, depth)), chartAxisGridLine({ scaleType: 'linear', ...depthAxis }, index), '#cbd5e1', plot)
        if (depthAxis.tick?.visible) {
          const length = (depthAxis.tick.length ?? 4) * (depthAxis.tick.position === 'inside' ? -1 : 1)
          chartLine(commands, point, { x: point.x + length, y: point.y }, depthAxis.tick, textColor)
        }
        if (depthAxis.label?.visible !== false) commands.push({ kind: 'text', x: point.x + 8, y: point.y, text: chartSeriesStyle(chart, source.field, seriesIndex, palette, source.sourceName ?? source.name).name ?? source.name,
          font: chartFont({ ...chart.options?.appearance?.font, ...depthAxis.label }, 10), color: depthAxis.label?.color ?? textColor, baseline: 'middle', rotation: depthAxis.label?.rotate, maxWidth: Math.max(12, plot.width / seriesCount), clip: layout.frame })
      })
      const depthTitlePoint = (value: number): { x: number; y: number } => {
        const point = project(world(1, floorRatio, value))
        return { x: point.x + 24, y: point.y + 20 }
      }
      const depthTitle = chartAxisTitleCommand(chart, depthAxis, depthTitlePoint(0), depthTitlePoint(1), textColor, 0, layout.frame)
      if (depthTitle) commands.push(depthTitle)
    }
    const positive = new Map<string, number[]>(), negative = new Map<string, number[]>()
    const gapRatio = 1 / (1 + (chart.options?.bar?.gapWidth ?? 150) / 100), overlap = (chart.options?.bar?.overlap ?? 0) / 100
    for (const [seriesIndex, source] of data.series.entries()) {
      const firstFace = faces.length
      const style = chartSeriesStyle(chart, source.field, seriesIndex, palette, source.sourceName ?? source.name)
      const descriptor = descriptors[seriesIndex]!, extruded = Boolean(descriptor.threeD)
      const axis = style.rightAxis ? rightAxis : chart.yAxis, extent = style.rightAxis ? rightExtent : { min: layout.min, max: layout.max }
      const valueRatio = (value: number): number => chartAxisRatio(value, extent.min, extent.max, axis)
      const seriesBaseline = axis.scaleType === 'log' ? extent.min : Math.max(extent.min, Math.min(extent.max, 0))
      const grouped = !descriptor.stacked && (extruded ? chart.options?.threeD?.grouping === 'clustered' : flatBars.length > 1)
      const groupCount = extruded ? seriesCount : Math.max(1, flatBars.length)
      const groupIndex = extruded ? Math.max(0, depthSeries.indexOf(seriesIndex)) : Math.max(0, flatBars.indexOf(seriesIndex))
      const depthGap = Math.max(0, (chart.options?.threeD?.gapDepth ?? 150) / 100)
      const depthWidth = extruded ? Math.max(0.02, 0.75 / (descriptor.stacked || grouped ? 1 : seriesCount) / (1 + depthGap * 0.3)) : 0
      const depth = depthRatio(extruded ? descriptor.stacked || grouped ? 0.35 : (groupIndex + 0.5) / seriesCount : 0)
      const band = gapRatio * (layout.categoryBandwidth === undefined ? 1 / count : layout.categoryBandwidth / (horizontal ? plot.height : plot.width))
      const width = grouped ? band / Math.max(1, groupCount - (groupCount - 1) * overlap) : band
      const ownDates = source.categoryDateValues ?? data.categoryDateValues
      const order = ownDates ? ownDates.flatMap((value, index) => value === null ? [] : [index]) : source.values.map((_value, categoryIndex) => categoryIndex)
      if (ownDates && chart.type !== 'pareto') order.sort((a, b) => ownDates[a]! - ownDates[b]! || a - b)
      const seriesPoints: Chart3DSeriesPoint[] = []
      order.forEach((categoryIndex, sequenceIndex) => {
        const value = source.values[categoryIndex] ?? null
        if (value === null || !Number.isFinite(value) || !Number.isFinite(seriesCategoryRatio(seriesIndex, categoryIndex)) || axis.scaleType === 'log' && value <= 0) return
        const stackKey = `${style.rightAxis ? 'right' : 'left'}:${descriptor.family}:${descriptor.percent}:${extruded}`, stacks = value >= 0 ? positive : negative
        const stack = descriptor.stacked ? stacks.get(stackKey) ?? Array(count).fill(0) as number[] : undefined
        const base = stack?.[categoryIndex] ?? seriesBaseline
        const end = descriptor.stacked ? finiteChartValue(base + value, '三维堆积合计') : value
        if (stack) { stack[categoryIndex] = end; stacks.set(stackKey, stack) }
        const center = seriesCategoryRatio(seriesIndex, categoryIndex) + (grouped ? (groupIndex - (groupCount - 1) / 2) * width * (1 - overlap) : 0)
        seriesPoints.push({ x: center, y: valueRatio(end), baseY: valueRatio(base), value, base, categoryIndex, sequenceIndex })
      })
      const lineStyle = resolveChartAreaLineStyle(chart, descriptor.family === 'area' ? 'area' : 'line')
      seriesPoints.forEach((sample, pointIndex) => {
        const { categoryIndex, sequenceIndex, value, base, x: center, y: top, baseY: bottom } = sample
        const pointContent: ChartCanvasContentPoint = { kind: 'point', sourcePosition: seriesIndex, dataIndex: categoryIndex }
        faceContent = descriptor.family === 'line' || descriptor.family === 'area' ? { kind: 'series', sourcePosition: seriesIndex } : pointContent
        const point = project(world(center, top, depth)), basePoint = project(world(center, bottom, depth))
        points[seriesIndex]!.push({ x: point.x, y: point.y, value, category: source.categories?.[categoryIndex] ?? data.categories[categoryIndex] ?? '', categoryIndex, baseY: basePoint.y, baseX: basePoint.x, baseValue: base,
          ...((xSelection.secondary[seriesIndex] ? layout.secondaryDateAxis : layout.dateAxis) ? { xValue: ownDates?.[categoryIndex] ?? undefined, sequenceIndex } : {}) })
        if (!emitCommands) return
        const pointStyle = chartPointStyle(style, categoryIndex, chart.type), color = chartColorOpacity(pointStyle.color ?? palette[seriesIndex % palette.length]!, pointStyle.fillOpacity ?? 1)
        const pattern = (shade = 1) => chartFillPatternPaint(pointStyle.fillPattern, pointStyle.fillOpacity ?? 1, shade)
        let markBounds: RenderRect | undefined = plot
        const gradient = (shade = 1): ChartAutomaticGradient | undefined => {
          const mark = descriptor.family === 'area' ? 'area' : descriptor.family === 'line' ? 'line' : horizontal ? 'bar' : 'column'
          const paint = createChartMarkGradient(chart, { ...pointStyle, color: pointStyle.color ?? palette[seriesIndex % palette.length]! }, mark,
            { reverse: axis.reverse, horizontal, shade }, isChartGradient(pointStyle.color) ? markBounds : plot)
          if (!paint || paint.authored || descriptor.family !== 'bar' && descriptor.family !== 'column') return paint
          // Projected base/tip anchors keep all six faces aligned as the camera changes.
          return { ...paint, start: { x: (basePoint.x - plot.x) / plot.width, y: (basePoint.y - plot.y) / plot.height },
            end: { x: (point.x - plot.x) / plot.width, y: (point.y - plot.y) / plot.height } }
        }
        if (descriptor.family === 'column' || descriptor.family === 'bar') {
          const a = world(center - width / 2, bottom, depth - depthWidth / 2), b = world(center + width / 2, bottom, depth - depthWidth / 2)
          const c = world(center + width / 2, top, depth - depthWidth / 2), d = world(center - width / 2, top, depth - depthWidth / 2)
          const e = { ...a, z: depth + depthWidth / 2 }, f = { ...b, z: depth + depthWidth / 2 }, g = { ...c, z: depth + depthWidth / 2 }, h = { ...d, z: depth + depthWidth / 2 }
          if (isChartGradient(pointStyle.color)) markBounds = chartGradientPointBounds([a, b, c, d, e, f, g, h].map(project))
          addFace([a, b, c, d], color, pointStyle.border, pattern(), gradient())
          if (!extruded) return
          addFace([e, f, g, h], chartShade(color, 0.76), pointStyle.border, pattern(0.76), gradient(0.76))
          addFace([a, e, h, d], chartShade(color, 0.68), pointStyle.border, pattern(0.68), gradient(0.68)); addFace([b, f, g, c], chartShade(color, 0.88), pointStyle.border, pattern(0.88), gradient(0.88))
          addFace([d, c, g, h], chartShade(color, 1.18), pointStyle.border, pattern(1.18), gradient(1.18)); addFace([a, b, f, e], chartShade(color, 0.6), pointStyle.border, pattern(0.6), gradient(0.6))
        } else if (descriptor.family === 'scatter') {
          if (pointStyle.point?.visible !== false) faces.push({ points: [point], color: chartColorOpacity(pointStyle.point?.color ?? pointStyle.color ?? palette[seriesIndex % palette.length]!, pointStyle.fillOpacity ?? 1), border: chartMarkerBorder(pointStyle), pattern: pattern(), gradient: chartMarkerPathPaint(pointStyle),
            marker: { size: pointStyle.point?.size ?? 8, shape: pointStyle.point?.shape ?? 'circle' }, content: pointContent })
        } else if (pointIndex > 0) {
          const path = chartLineSegment(seriesPoints, pointIndex, lineStyle, chart.options?.invalidValueStrategy)
          for (let step = 1; step < path.length; step++) {
            const previous = path[step - 1]!, current = path[step]!
            const a = world(previous.x, previous.y, depth - depthWidth / 2), b = world(current.x, current.y, depth - depthWidth / 2)
            const c = { ...b, z: depth + depthWidth / 2 }, d = { ...a, z: depth + depthWidth / 2 }
            if (extruded && (descriptor.family === 'area' || pointStyle.border?.visible !== false && pointStyle.border?.width !== 0)) addFace([a, b, c, d], color, undefined, pattern(), gradient())
            // chartLine applies the authored opacity once when emitting edges.
            const lineColor = chartColorOpacity(pointStyle.border?.color ?? pointStyle.color ?? palette[seriesIndex % palette.length]!, 1)
            const lineGradient = createChartMarkGradient(chart, { ...pointStyle, color: pointStyle.border?.color ?? pointStyle.color,
              fillOpacity: pointStyle.border?.opacity ?? 1 }, 'line', { reverse: axis.reverse }, plot)
            // Draw only the two lengthwise edges, not subdivision seams.
            for (const edge of extruded ? [[a, b], [d, c]] : [[a, b]]) faces.push({ points: edge.map(project), color: lineColor,
              border: { ...pointStyle.border, width: pointStyle.border?.width ?? 2 }, gradient: lineGradient, line: true, content: faceContent })
            if (descriptor.family === 'area') {
              const aBase = world(previous.x, previous.baseY, depth - depthWidth / 2), bBase = world(current.x, current.baseY, depth - depthWidth / 2)
              if ((previous.y - previous.baseY) * (current.y - current.baseY) < 0) {
                const aWeight = Math.abs(previous.y - previous.baseY), bWeight = Math.abs(current.y - current.baseY), t = aWeight / (aWeight + bWeight)
                const crossing = world(chartInterpolate(previous.x, current.x, t), chartInterpolate(previous.baseY, current.baseY, t), depth - depthWidth / 2)
                addFace([aBase, a, crossing], chartShade(color, 0.84), undefined, pattern(0.84), gradient(0.84)); addFace([crossing, b, bBase], chartShade(color, 0.84), undefined, pattern(0.84), gradient(0.84))
                if (extruded) {
                  addFace([{ ...aBase, z: depth + depthWidth / 2 }, d, { ...crossing, z: depth + depthWidth / 2 }], chartShade(color, 0.68), undefined, pattern(0.68), gradient(0.68))
                  addFace([{ ...crossing, z: depth + depthWidth / 2 }, c, { ...bBase, z: depth + depthWidth / 2 }], chartShade(color, 0.68), undefined, pattern(0.68), gradient(0.68))
                }
              } else {
                addFace([aBase, a, b, bBase], chartShade(color, 0.84), undefined, pattern(0.84), gradient(0.84))
                if (extruded) addFace([{ ...aBase, z: depth + depthWidth / 2 }, d, c, { ...bBase, z: depth + depthWidth / 2 }], chartShade(color, 0.68), undefined, pattern(0.68), gradient(0.68))
              }
            }
          }
        }
        if ((descriptor.family === 'line' || descriptor.family === 'area' && pointStyle.point?.shape !== undefined)
          && pointStyle.point?.visible !== false) faces.push({ points: [point], color: chartColorOpacity(pointStyle.point?.color ?? pointStyle.color!, pointStyle.fillOpacity ?? 1), border: chartMarkerBorder(pointStyle), pattern: pattern(),
          gradient: chartMarkerPathPaint(pointStyle) ?? createChartMarkGradient(chart, { ...pointStyle, color: pointStyle.point?.color ?? pointStyle.color }, 'line', { reverse: axis.reverse, symbol: true }, plot),
          marker: { size: pointStyle.point?.size ?? 5, shape: pointStyle.point?.shape ?? 'circle' }, content: pointContent })
      })
      if (descriptor.family === 'line' || descriptor.family === 'area') {
        const bounds = chartGradientPointBounds((function* (): Generator<ChartVector3> {
          for (let index = firstFace; index < faces.length; index++) if (!faces[index]!.marker) yield* faces[index]!.points
        })())
        if (bounds) for (let index = firstFace; index < faces.length; index++) {
          const face = faces[index]!
          if (face.gradient?.authored && !face.marker) face.gradient = { ...face.gradient, bounds: { ...bounds } }
        }
      }
    }
  }
  faces.sort((a, b) => a.points.reduce((sum, point) => sum + point.z, 0) / a.points.length - b.points.reduce((sum, point) => sum + point.z, 0) / b.points.length)
  for (const face of faces) {
    const first = commands.length
    if (face.marker) chartSymbol(commands, face.points[0]!, face.marker.size, face.color, face.marker.shape, face.border, plot, face.pattern, face.gradient)
    else if (face.line) chartLine(commands, face.points[0]!, face.points[1]!, face.border, face.color, plot, face.gradient)
    else chartPolygon(commands, face.points, face.color, face.border, plot, face.pattern, face.gradient)
    if (face.content) tagChartCanvasContentCommands(commands, first, face.content)
  }
  return { commands, points }
}

function chart3DProjector(plot: RenderRect, chart: ChartRenderInput): (point: ChartVector3) => ChartVector3 {
  const view = chart.options?.threeD?.view, pitch = (view?.rotX ?? 28) * Math.PI / 180, yaw = (view?.rotY ?? 28) * Math.PI / 180
  const height = (view?.heightPercent ?? 100) / 100, depth = (view?.depthPercent ?? 100) / 100 * 0.65, perspective = view?.rightAngleAxes ? 0 : view?.perspective ?? 30
  const distance = 2 + 90 / Math.max(1, perspective)
  const rotate = (point: ChartVector3): ChartVector3 => {
    const x = point.x - 0.5, y = (point.y - 0.5) * height, z = (point.z - 0.5) * depth
    const rx = x * Math.cos(yaw) + z * Math.sin(yaw), rz = -x * Math.sin(yaw) + z * Math.cos(yaw)
    const ry = y * Math.cos(pitch) - rz * Math.sin(pitch), cameraZ = y * Math.sin(pitch) + rz * Math.cos(pitch)
    const scale = perspective ? distance / Math.max(0.1, distance - cameraZ) : 1
    return { x: rx * scale, y: ry * scale, z: cameraZ }
  }
  const corners = [0, 1].flatMap(x => [0, 1].flatMap(y => [0, 1].map(z => rotate({ x, y, z }))))
  const minX = Math.min(...corners.map(point => point.x)), maxX = Math.max(...corners.map(point => point.x)), minY = Math.min(...corners.map(point => point.y)), maxY = Math.max(...corners.map(point => point.y))
  return point => {
    const rotated = rotate(point)
    return { x: plot.x + (rotated.x - minX) / Math.max(1e-9, maxX - minX) * plot.width, y: plot.y + plot.height - (rotated.y - minY) / Math.max(1e-9, maxY - minY) * plot.height, z: rotated.z }
  }
}
