import type { ChartAxisOptions, ChartColor, ChartFontOptions, ChartLabelOptions, ChartLineOptions, ChartPointShape, ChartSeriesFillPattern } from '../../domain/model'
import type { DrawCommand, RenderRect } from '../../rendering/contracts'
import { chartColorChannels, chartColorRepresentative, normalizeChartColor } from './chart-color'
import { chartInterpolate, chartLinearRatio, finiteChartValue } from './chart-math'
import { appendChartFillPattern } from './chart-fill-pattern-geometry'
import type { ChartAutomaticGradient } from './chart-auto-gradient'
import { appendChartGradient, appendChartGradientLine } from './chart-gradient-geometry'
import { chartFillPatternPaint } from './chart-fill-pattern.ts'
import { chartLabelContentValues } from './chart-labels'
import { chartMarkerPoints, chartMarkerShape } from './chart-markers'

export interface ChartVector { x: number; y: number }
export interface ChartVector3 extends ChartVector { z: number }
/** Fallback stroke paint may derive from a fill; persisted border.color is solid-only. */
type ChartPaintLineOptions = Omit<ChartLineOptions, 'color'> & { color?: ChartColor }

export function chartFont(font: ChartFontOptions = {}, size = 11): string {
  return `${font.italic ? 'italic ' : ''}${font.bold ? '600 ' : ''}${font.fontSize ?? size}px ${font.family ?? 'Aptos, Arial, sans-serif'}`
}

export function chartColorOpacity(color: ChartColor, opacity = 1): string {
  const solid = chartColorRepresentative(color)
  if (opacity >= 1) return normalizeChartColor(solid)
  const [r, g, b, a] = chartColorChannels(solid)
  return `rgba(${Math.round(r * 255)}, ${Math.round(g * 255)}, ${Math.round(b * 255)}, ${a * opacity})`
}

export function chartShade(color: ChartColor, factor: number): string {
  const [r, g, b, a] = chartColorChannels(chartColorRepresentative(color))
  return `rgba(${Math.round(Math.min(1, r * factor) * 255)}, ${Math.round(Math.min(1, g * factor) * 255)}, ${Math.round(Math.min(1, b * factor) * 255)}, ${a})`
}

/** A requested filled-mark outline defaults to 1px in its raw source color.
 * An empty border retains the renderer's no-outline default. */
export function chartFilledMarkBorder(color: ChartColor, border?: ChartLineOptions): ChartLineOptions | undefined {
  if (!border || border.visible === false || !Object.values(border).some(value => value !== undefined)) return undefined
  return { ...border, color: border.color ?? chartColorRepresentative(color), width: border.width ?? 1 }
}

/** A small, deterministic numeric-format subset; the authored format is retained in the model. */
export function formatChartNumber(value: number, format?: string): string {
  if (!Number.isFinite(value)) return ''
  if (!format || format === 'General') { const rounded = Number(value.toPrecision(5)); return String(Number.isFinite(rounded) ? rounded : value) }
  const section = format.split(';')[value < 0 ? 1 : 0] ?? format.split(';')[0]!
  const decimal = /[0#][.]([0#]+)/.exec(section)?.[1]?.length ?? 0
  const percent = section.includes('%')
  const numeric = (percent ? value * 100 : value).toLocaleString('en-US', {
    useGrouping: /[0#],[0#]/.test(section), minimumFractionDigits: Math.min(20, decimal), maximumFractionDigits: Math.min(20, decimal),
  })
  const currency = /[$€£¥￥]/.exec(section)?.[0] ?? ''
  const prefix = section.startsWith('(') && value < 0 ? '(' : ''
  const suffix = prefix ? ')' : ''
  return `${prefix}${currency}${prefix ? numeric.replace(/^-/, '') : numeric}${percent ? '%' : ''}${suffix}`
}

export function chartLabelText(label: ChartLabelOptions | undefined, value: number, category: string, series: string, percentage?: number, bubbleSize?: number): string {
  const parts: string[] = []
  for (const content of chartLabelContentValues(label?.contentType)) {
    if (content === 'series') parts.push(series)
    else if (content === 'category') parts.push(category)
    else if (content === 'value') parts.push(formatChartNumber(value, label?.format))
    else if (content === 'percentage') parts.push(label?.format?.includes('%') ? formatChartNumber((percentage ?? 0) / 100, label.format)
      : `${formatChartNumber(percentage ?? 0, label?.format)}%`)
    else if (bubbleSize !== undefined) parts.push(formatChartNumber(bubbleSize, label?.format))
  }
  return parts.join(',')
}

export function chartAxisExtent(values: Iterable<number>, axis: ChartAxisOptions): { min: number; max: number } {
  const logarithmic = axis.scaleType === 'log', base = axis.logBase ?? 10
  for (const value of [axis.min, axis.max]) if (value !== undefined) {
    finiteChartValue(value, '坐标轴边界')
    if (logarithmic && value <= 0) throw new RangeError('对数轴边界须为正数。')
  }
  if (logarithmic && (!Number.isFinite(base) || base < 2 || base > 1000)) throw new RangeError('对数轴底数须位于 2 到 1000。')
  if (axis.min !== undefined && axis.max !== undefined && axis.min >= axis.max) throw new RangeError('坐标轴最小边界须小于最大边界。')
  let min = Infinity, max = -Infinity
  for (const value of values) {
    if (!Number.isFinite(value) || logarithmic && value <= 0) continue
    min = Math.min(min, value); max = Math.max(max, value)
  }
  if (!Number.isFinite(min)) { min = logarithmic ? 1 : 0; max = logarithmic ? base : 1 }
  if (!logarithmic) { min = Math.min(0, min); max = Math.max(0, max) }
  min = axis.min ?? min; max = axis.max ?? max
  if (min >= max) {
    const above = (value: number): number | undefined => {
      const candidate = logarithmic ? value * base : value + Math.max(1, Math.abs(value) * 0.1)
      return Number.isFinite(candidate) && candidate > value ? candidate : value < Number.MAX_VALUE ? Number.MAX_VALUE : undefined
    }
    const below = (value: number): number | undefined => {
      const candidate = logarithmic ? value / base : value - Math.max(1, Math.abs(value) * 0.1)
      if (Number.isFinite(candidate) && candidate < value && (!logarithmic || candidate > 0)) return candidate
      const limit = logarithmic ? Number.MIN_VALUE : -Number.MAX_VALUE
      return value > limit ? limit : undefined
    }
    if (axis.max !== undefined && axis.min === undefined) {
      const lower = below(max)
      if (lower === undefined) throw new RangeError('无法为固定的最大边界生成有限坐标轴区间。')
      min = lower
    } else {
      const upper = above(min)
      if (upper !== undefined) max = upper
      else if (axis.min === undefined) {
        const lower = below(max)
        if (lower === undefined) throw new RangeError('无法生成有限坐标轴区间。')
        min = lower
      } else throw new RangeError('无法为固定的最小边界生成有限坐标轴区间。')
    }
  }
  return { min, max }
}

export function chartAxisRatio(value: number, min: number, max: number, axis: ChartAxisOptions): number {
  const logDistance = (last: number, first: number): number => {
    const relative = (last - first) / first
    return Number.isFinite(relative) && relative > -1 ? Math.log1p(relative) : Math.log(last) - Math.log(first)
  }
  const ratio = axis.scaleType === 'log'
    ? logDistance(value, min) / logDistance(max, min)
    : chartLinearRatio(value, min, max)
  return axis.reverse ? 1 - ratio : ratio
}

export const CHART_NUMERIC_TICK_LIMIT = 3000

export function chartAxisTicks(min: number, max: number, axis: ChartAxisOptions): number[] {
  if (axis.majorUnit !== undefined) {
    const interval = finiteChartValue(axis.majorUnit, '主刻度间隔')
    if (interval <= 0) throw new RangeError('主刻度间隔须为正数。')
    const logarithmic = axis.scaleType === 'log', base = axis.logBase ?? 10
    const lower = logarithmic ? Math.log(min) / Math.log(base) : min
    const upper = logarithmic ? Math.log(max) / Math.log(base) : max
    const count = Math.floor((upper - lower) / interval)
    // Tick density is a rendering concern. Keep authoring intact and sample
    // every n-th exact interval when drawing a physically dense scale.
    if (!Number.isFinite(count)) return [min, max]
    const stride = Math.max(1, Math.ceil((count + 1) / (CHART_NUMERIC_TICK_LIMIT - 2)))
    const ticks: number[] = [min]
    for (let index = stride; index <= count; index += stride) {
      const raw = logarithmic ? Math.pow(base, lower + index * interval) : min + index * interval
      const value = Number.isFinite(raw) ? Number(raw.toPrecision(15)) : raw
      if (Number.isFinite(value) && value > ticks.at(-1)! && value < max) ticks.push(value)
    }
    if (max > ticks.at(-1)!) ticks.push(max)
    return ticks
  }
  return Array.from({ length: 5 }, (_unused, index) => index === 0 ? min : index === 4 ? max : axis.scaleType === 'log'
    ? Math.exp(Math.log(min) + (Math.log(max) - Math.log(min)) * index / 4)
    : chartInterpolate(min, max, index / 4))
}

export function chartLine(commands: DrawCommand[], start: ChartVector, end: ChartVector, style: ChartPaintLineOptions = {}, fallback: ChartColor = '#94a3b8', clip?: RenderRect, gradient?: ChartAutomaticGradient): void {
  if (style.visible === false) return
  const color = chartColorOpacity(style.color ?? fallback, style.opacity ?? 1), width = style.width ?? 1
  if (width <= 0) return
  const draw = (a: ChartVector, b: ChartVector): void => {
    if (style.fillPattern) {
      const length = Math.hypot(b.x - a.x, b.y - a.y)
      if (!length) return
      const dx = (b.y - a.y) * width / length / 2, dy = (a.x - b.x) * width / length / 2
      const p = { x: a.x + dx, y: a.y + dy }, q = { x: b.x + dx, y: b.y + dy },
        r = { x: b.x - dx, y: b.y - dy }, s = { x: a.x - dx, y: a.y - dy }
      const generated: DrawCommand[] = []
      appendChartFillPattern(generated, [[p, q, r], [p, r, s]], chartFillPatternPaint(style.fillPattern, style.opacity ?? 1)!, clip)
      if (commands.length + generated.length > 262_144) throw new RangeError('图表纹理线条超出绘制指令预算。')
      for (const command of generated) commands.push(command)
    } else if (gradient) appendChartGradientLine(commands, a, b, width, gradient, clip)
    else commands.push({ kind: 'line', x1: a.x, y1: a.y, x2: b.x, y2: b.y, color, width, ...(clip ? { clip } : {}) })
  }
  if (!style.dashType || style.dashType === 'solid') {
    draw(start, end); return
  }
  const distance = Math.hypot(end.x - start.x, end.y - start.y)
  const length = style.dashType === 'dotted' ? Math.max(1, width) : Math.max(4, width * 4)
  const gap = Math.max(2, width * 2)
  for (let offset = 0; offset < distance; offset += length + gap) {
    const a = offset / distance, b = Math.min(distance, offset + length) / distance
    draw({ x: start.x + (end.x - start.x) * a, y: start.y + (end.y - start.y) * a }, { x: start.x + (end.x - start.x) * b, y: start.y + (end.y - start.y) * b })
  }
}

export function chartPolygon(commands: DrawCommand[], points: ChartVector[], fill: string, border?: ChartPaintLineOptions, clip?: RenderRect, pattern?: ChartSeriesFillPattern, gradient?: ChartAutomaticGradient): void {
  if (points.length < 3) return
  // The shared WebGPU driver accepts triangle fans. Emit explicit triangles for
  // concave ribbons and annular sectors so both backends receive the same fill.
  const triangles = triangulateChartPolygon(points)
  if (pattern) appendChartFillPattern(commands, triangles, pattern, clip)
  else if (gradient) appendChartGradient(commands, triangles, gradient, clip)
  else for (const triangle of triangles) commands.push({ kind: 'polygon', points: triangle, fill, ...(clip ? { clip } : {}) })
  if (border && border.visible !== false) points.forEach((point, index) => chartLine(commands, point, points[(index + 1) % points.length]!, border, fill, clip))
}

export function triangulateChartPolygon(input: readonly ChartVector[]): ChartVector[][] {
  const points = input.filter((point, index) => index === 0 || Math.hypot(point.x - input[index - 1]!.x, point.y - input[index - 1]!.y) > 1e-8)
  if (points.length > 1 && Math.hypot(points[0]!.x - points.at(-1)!.x, points[0]!.y - points.at(-1)!.y) < 1e-8) points.pop()
  if (points.length < 3) return []
  const cross = (a: ChartVector, b: ChartVector, c: ChartVector): number => (b.x - a.x) * (c.y - a.y) - (b.y - a.y) * (c.x - a.x)
  const area = points.reduce((sum, point, index) => { const next = points[(index + 1) % points.length]!; return sum + point.x * next.y - next.x * point.y }, 0)
  const sign = area < 0 ? -1 : 1, indices = points.map((_point, index) => index), triangles: ChartVector[][] = []
  let attempts = 0
  while (indices.length > 3 && attempts < points.length * points.length) {
    let found = false
    for (let index = 0; index < indices.length; index++) {
      attempts++
      const aIndex = indices[(index + indices.length - 1) % indices.length]!, bIndex = indices[index]!, cIndex = indices[(index + 1) % indices.length]!
      const a = points[aIndex]!, b = points[bIndex]!, c = points[cIndex]!, turn = cross(a, b, c) * sign
      if (Math.abs(turn) < 1e-8) { indices.splice(index, 1); found = true; break }
      if (turn < 0) continue
      const occupied = indices.some(candidate => candidate !== aIndex && candidate !== bIndex && candidate !== cIndex
        && ![a, b, c].some(vertex => Math.hypot(vertex.x - points[candidate]!.x, vertex.y - points[candidate]!.y) < 1e-8)
        && cross(a, b, points[candidate]!) * sign >= -1e-8 && cross(b, c, points[candidate]!) * sign >= -1e-8 && cross(c, a, points[candidate]!) * sign >= -1e-8)
      if (occupied) continue
      triangles.push([a, b, c]); indices.splice(index, 1); found = true; break
    }
    if (!found) throw new RangeError('图表多边形无法三角化。')
  }
  if (indices.length === 3) triangles.push(indices.map(index => points[index]!))
  return triangles
}

export function chartCircle(commands: DrawCommand[], center: ChartVector, radius: number, fill: string, border?: ChartPaintLineOptions, clip?: RenderRect, pattern?: ChartSeriesFillPattern, gradient?: ChartAutomaticGradient): void {
  if (radius <= 0) return
  chartPolygon(commands, Array.from({ length: 36 }, (_unused, index) => chartPolar(center, radius, index * Math.PI / 18)), fill, border, clip, pattern, gradient)
}

export function chartRect(commands: DrawCommand[], rectangle: RenderRect, fill: string, border?: ChartPaintLineOptions, clip?: RenderRect, pattern?: ChartSeriesFillPattern, gradient?: ChartAutomaticGradient): void {
  if (pattern || gradient || border?.fillPattern || border?.dashType && border.dashType !== 'solid') {
    const { x, y, width, height } = rectangle
    chartPolygon(commands, [{ x, y }, { x: x + width, y }, { x: x + width, y: y + height }, { x, y: y + height }], fill,
      border?.color !== undefined || border?.width !== undefined || border?.fillPattern ? border : undefined, clip, pattern, gradient)
    return
  }
  commands.push({ kind: 'rect', ...rectangle, fill, ...(border?.visible === false || (border?.width ?? 1) <= 0 ? {} : { stroke: border?.color === undefined ? undefined : chartColorOpacity(border.color, border.opacity ?? 1), strokeWidth: border?.width }), ...(clip ? { clip } : {}) })
}

export function chartPolar(center: ChartVector, radius: number, angle: number): ChartVector {
  return { x: center.x + radius * Math.cos(angle), y: center.y + radius * Math.sin(angle) }
}

export function chartArc(center: ChartVector, radius: number, start: number, end: number): ChartVector[] {
  const count = Math.max(2, Math.ceil(Math.abs(end - start) / (Math.PI / 48)))
  return Array.from({ length: count + 1 }, (_unused, index) => chartPolar(center, radius, start + (end - start) * index / count))
}

export function chartSector(center: ChartVector, inner: number, outer: number, start: number, end: number): ChartVector[] {
  return [...chartArc(center, outer, start, end), ...(inner > 0 ? chartArc(center, inner, end, start) : [center])]
}

export function chartBezier(start: ChartVector, first: ChartVector, second: ChartVector, end: ChartVector, count = 32): ChartVector[] {
  return Array.from({ length: count + 1 }, (_unused, index) => {
    const t = index / count, u = 1 - t
    return { x: u ** 3 * start.x + 3 * u * u * t * first.x + 3 * u * t * t * second.x + t ** 3 * end.x, y: u ** 3 * start.y + 3 * u * u * t * first.y + 3 * u * t * t * second.y + t ** 3 * end.y }
  })
}

export function chartSymbol(commands: DrawCommand[], point: ChartVector, size: number, color: string, shape: ChartPointShape = 'rect', border?: ChartPaintLineOptions, clip?: RenderRect, pattern?: ChartSeriesFillPattern, gradient?: ChartAutomaticGradient): void {
  const marker = chartMarkerShape(shape), points = chartMarkerPoints(point, size, shape)
  if (!points.length) return
  if (marker.hollow) {
    const outline = { color, width: 1, ...border }
    points.forEach((current, index) => chartLine(commands, current, points[(index + 1) % points.length]!, outline, color, clip))
  } else if (marker.base === 'rect') {
    chartRect(commands, { x: point.x - size / 2, y: point.y - size / 2, width: size, height: size }, color, border, clip, pattern, gradient)
  } else chartPolygon(commands, points, color, border, clip, pattern, gradient)
}
