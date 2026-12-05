import type { CellRange, SparklineSpec } from '../../domain/model.ts'
import type { SheetTableModel, WorkbookModel } from '../../domain/model.ts'
import type { ExcelCellView, ExcelSheetView } from '../../services/excelViewAdapter.ts'
import type { DrawCommand, RenderRect } from '../../rendering/contracts.ts'
import { resolveSparklineSettings, type ResolvedSparklineSettings } from './sparkline-model.ts'
import { parseSparklineReference } from './sparkline-reference.ts'
import { readSparklineSeries } from './sparkline-read-series.ts'
import type { SparklineExternalWorkbook, SparklinePreparedSamples } from './sparkline-compute-types.ts'
import type { SparklineSourceArea } from './sparkline-source.ts'
import type { FormulaCustomFunctionSnapshot } from '../formula/formula-custom-functions.ts'

interface SparklineRange { startRow: number; endRow: number; startColumn: number; endColumn: number }
interface SparklinePoint { x: number; y: number; value: number; sourceIndex: number }
export type SparklineSample = number | 'gap' | 'connect'
export interface SparklineExtrema { min: number; max: number }
interface SparklineFrameGroupState {
  members: Map<string, SparklineSpec[]>
  extrema: Map<string, SparklineExtrema | undefined>
}
export interface SparklineRenderContext {
  sheets?: readonly ExcelSheetView[]
  /** Existing workbook name definitions; no second name or formula engine is maintained here. */
  metadata?: Record<string, unknown>
  tables?: readonly SheetTableModel[]
  formulaWorkbook?: WorkbookModel
  customFunctions?: FormulaCustomFunctionSnapshot
  userId?: string
  externalWorkbooks?: readonly SparklineExternalWorkbook[]
  preparedSamples?: ReadonlyMap<SparklineSpec, SparklinePreparedSamples>
  preparedGroups?: ReadonlyMap<string, SparklineExtrema>
  suppressUnprepared?: boolean
  suppressUnpreparedHeavy?: boolean
  seriesCache?: Map<SparklineSpec, SparklinePreparedSamples>
  /** Frame-scoped caches: rebuilding the scene or changing source permissions requires a fresh context. */
  groupCache?: Map<string, SparklineExtrema>
  sampleCache?: Map<SparklineSpec, SparklineSample[]>
  /** Optional only for a context created for this frame; never reuse after ACL or model changes. */
  sourceReadCache?: Map<readonly SparklineSourceArea<ExcelSheetView>[], boolean>
  /** Opt-in single-paint lifetime, identical to sourceReadCache. Replace on any
   * model/ACL change; generic callers retain per-call permission checks. */
  frameGroups?: Map<ExcelSheetView, SparklineFrameGroupState>
  canReadSource?: (sheet: ExcelSheetView, range: CellRange, unitId?: string) => boolean
}

export function parseSparklineRange(sourceRange: string): SparklineRange | undefined {
  const reference = parseSparklineReference(sourceRange)
  return reference ? { startRow: reference.range.startRow, endRow: reference.range.endRow,
    startColumn: reference.range.startCol, endColumn: reference.range.endCol } : undefined
}

function missing(mode: 'gap' | 'zero' | 'connect'): SparklineSample { return mode === 'zero' ? 0 : mode }

export function readSparklineSamples(spec: SparklineSpec, sheet: ExcelSheetView, context: SparklineRenderContext = {}): SparklineSample[] {
  return readSparklineSeries(spec, sheet, context)?.samples ?? []
}

/** Compatibility read exposes missing points as null; the renderer keeps gap and connect distinct. */
export function readSparklineValues(spec: SparklineSpec, sheet: ExcelSheetView, context: SparklineRenderContext = {}): Array<number | null> {
  return readSparklineSamples(spec, sheet, context).map(value => typeof value === 'number' ? value : null)
}
function extrema(values: readonly SparklineSample[], winloss: boolean): SparklineExtrema | undefined {
  let min = Infinity, max = -Infinity
  for (const value of values) if (typeof value === 'number' && Number.isFinite(value)) {
    const point = winloss ? Math.sign(value) : value
    min = Math.min(min, point); max = Math.max(max, point)
  }
  return min === Infinity ? undefined : { min, max }
}
function groupExtrema(spec: SparklineSpec, sheet: ExcelSheetView, context: SparklineRenderContext): SparklineExtrema | undefined {
  if (!spec.groupId) return undefined
  // ONLYOFFICE VRj/DYj (cell/sdk-all.js:4948-4949, 99dbe255) computes
  // a group's scale before drawing its members. Canvas owns this frame cache.
  let frame = context.frameGroups?.get(sheet)
  if (!frame && context.frameGroups) {
    frame = { members: new Map(), extrema: new Map() }
    for (const key in sheet.cells) {
      if (!Object.hasOwn(sheet.cells, key)) continue
      const member = sheet.cells[key]?.sparkline
      if (!member?.groupId) continue
      let group = frame.members.get(member.groupId)
      if (!group) { group = []; frame.members.set(member.groupId, group) }
      group.push(member)
    }
    context.frameGroups.set(sheet, frame)
  }
  if (frame?.extrema.has(spec.groupId)) return frame.extrema.get(spec.groupId)
  const members: SparklineSpec[] = frame?.members.get(spec.groupId) ?? []
  if (!frame) for (const key in sheet.cells) {
    if (!Object.hasOwn(sheet.cells, key)) continue
    const member = sheet.cells[key]?.sparkline
    if (member?.groupId === spec.groupId) members.push(member)
  }
  const retain = (value: SparklineExtrema | undefined) => { frame?.extrema.set(spec.groupId!, value); return value }
  const data = members.map(member => readSparklineSeries(member, sheet, context))
  const permissionMask = data.map(value => value ? '1' : '0').join('')
  const key = `${sheet.id}:${spec.groupId}:${permissionMask}`, cached = context.groupCache?.get(key)
  if (cached) return retain(cached)
  const prepared = context.preparedGroups?.get(`${sheet.id}:${spec.groupId}`)
  if (prepared && data.every(Boolean)) { context.groupCache?.set(key, prepared); return retain(prepared) }
  let min = Infinity, max = -Infinity
  for (const member of data) {
    const range = member?.extrema ?? (member ? extrema(member.samples, spec.type === 'winloss') : undefined)
    if (range) { min = Math.min(min, range.min); max = Math.max(max, range.max) }
  }
  if (min === Infinity) return retain(undefined)
  const result = { min, max }
  context.groupCache?.set(key, result)
  return retain(result)
}

export function createSparklineCommands(spec: SparklineSpec, input: readonly (SparklineSample | null)[], bounds: RenderRect,
  options: { groupExtrema?: SparklineExtrema; extrema?: SparklineExtrema; x?: ArrayLike<number>; flags?: ArrayLike<number>; sampleCount?: number } = {}): DrawCommand[] {
  if (spec.axis === 'custom' && spec.extremumMin === undefined && spec.extremumMax === undefined && Number.isFinite(spec.min) && Number.isFinite(spec.max) && spec.min! >= spec.max!) return []
  const settings = resolveSparklineSettings(spec), inset = Math.min(4, bounds.width / 8, bounds.height / 8)
  const rect = { x: bounds.x + inset, y: bounds.y + inset, width: Math.max(0, bounds.width - inset * 2), height: Math.max(0, bounds.height - inset * 2) }
  if (rect.width < 2 || rect.height < 2 || !input.length) return []
  const values: SparklineSample[] = input.map(value => value === null ? missing(settings.emptyCells) : typeof value === 'number' && !Number.isFinite(value) ? missing(settings.nonNumericCells) : value)
  if (settings.type === 'pie') return pieCommands(values, rect, options.flags)
  const transformed = settings.type === 'winloss' ? values.map(value => typeof value === 'number' ? Math.sign(value) : value) : values
  const own = options.extrema ?? extrema(transformed, false)
  if (!own) return []
  const extent = (end: 'Min' | 'Max') => {
    const axis = settings[`extremum${end}`], property = end === 'Min' ? 'min' : 'max'
    return axis.type === 'custom' ? axis.value! : axis.type === 'group' ? options.groupExtrema?.[property] ?? own[property] : own[property]
  }
  let min = extent('Min'), max = extent('Max')
  const showZeroAxis = min <= 0 && max >= 0
  if (settings.type !== 'line') {
    if (settings.extremumMin.type !== 'custom') min = Math.min(0, min)
    if (settings.extremumMax.type !== 'custom') max = Math.max(0, max)
  }
  if (settings.type === 'winloss' && settings.extremumMin.type !== 'custom' && settings.extremumMax.type !== 'custom') { min = -1; max = 1 }
  if (!Number.isFinite(min) || !Number.isFinite(max) || min > max) return []
  const span = max - min, yFor = (value: number) => {
    if (span === 0) return rect.y + rect.height / 2
    const ratio = Number.isFinite(span) ? (value - min) / span : (value / 2 - min / 2) / (max / 2 - min / 2)
    const finiteRatio = Number.isFinite(ratio) ? Math.max(-1_000_000, Math.min(1_000_000, ratio)) : value > max ? 1_000_000 : -1_000_000
    return rect.y + rect.height - finiteRatio * rect.height
  }
  const commands = settings.type === 'line' ? lineCommands(settings, transformed, rect, yFor, options.x, options.flags, own)
    : columnCommands(settings, transformed, rect, min, max, yFor, options.x, options.flags, own, options.sampleCount)
  // ONLYOFFICE xyf/kRk (cell/sdk-all.js:4988,4993) hides the horizontal
  // zero axis when the effective scale lies entirely on one side of zero.
  if (settings.axisOptions.visible && showZeroAxis) {
    const zero = yFor(0)
    commands.push({ kind: 'line', x1: rect.x, y1: zero, x2: rect.x + rect.width, y2: zero, color: settings.axisOptions.color, width: 1, clip: rect })
  }
  return commands
}

export function sparklineCommandsForCell(sheet: ExcelSheetView, cell: ExcelCellView | undefined, bounds: RenderRect, context: SparklineRenderContext = {}): DrawCommand[] {
  if (!cell?.sparkline) return []
  const spec = cell.sparkline, data = readSparklineSeries(spec, sheet, context), settings = resolveSparklineSettings(spec)
  if (!data) return []
  const group = settings.extremumMin.type === 'group' || settings.extremumMax.type === 'group' ? groupExtrema(spec, sheet, context) : undefined
  return createSparklineCommands(spec, data.samples, bounds, { groupExtrema: group, extrema: data.extrema, x: data.x, flags: data.flags, sampleCount: data.sampleCount })
}

function lineCommands(settings: ResolvedSparklineSettings, values: readonly SparklineSample[], rect: RenderRect, yFor: (value: number) => number,
  positions?: ArrayLike<number>, flags?: ArrayLike<number>, extent?: SparklineExtrema): DrawCommand[] {
  const points: SparklinePoint[] = []
  values.forEach((value, sourceIndex) => {
    if (typeof value !== 'number') return
    const ratio = positions?.[sourceIndex] ?? (values.length === 1 ? .5 : sourceIndex / (values.length - 1))
    points.push({ x: rect.x + (settings.axisOptions.reverse ? 1 - ratio : ratio) * rect.width, y: yFor(value), value, sourceIndex })
  })
  if (!points.length) return []
  const strokes: DrawCommand[] = [], fills: DrawCommand[] = []
  for (let index = 1; index < points.length; index += 1) {
    const previous = points[index - 1]!, current = points[index]!
    let disconnected = Boolean((flags?.[current.sourceIndex] ?? 0) & 4)
    for (let offset = previous.sourceIndex + 1; offset < current.sourceIndex; offset += 1) if (values[offset] === 'gap') { disconnected = true; break }
    if (disconnected) continue
    if (settings.showGradient) fills.push(...gradientSegment(previous, current, rect, settings.color))
    strokes.push({ kind: 'line', x1: previous.x, y1: previous.y, x2: current.x, y2: current.y, color: settings.color, width: settings.lineWidth, clip: rect })
  }
  const commands = [...fills, ...strokes], range = extent ?? extrema(values, false)!
  for (const point of points) {
    const color = sparklinePointColor(settings, point.value, range,
      flags?.[point.sourceIndex] ? Boolean(flags[point.sourceIndex]! & 8) : point === points[0],
      flags?.[point.sourceIndex] ? Boolean(flags[point.sourceIndex]! & 16) : point === points[points.length - 1],
      settings.points.markersPoint.visible ? settings.points.markersPoint.color : undefined)
    if (color !== undefined) commands.push({ kind: 'polygon', points: circlePoints(point.x, point.y, 2, 12), fill: color, clip: rect })
  }
  return commands
}

/** ONLYOFFICE applies per-point colors in this order (xyf, lines 4986-4988).
 * Highest/lowest and endpoint colors override negative/default markers. One
 * point gets one final marker, avoiding overlapping translucent circles. */
function sparklinePointColor(settings: ResolvedSparklineSettings, value: number, range: SparklineExtrema,
  first: boolean, last: boolean, fallback?: string): string | undefined {
  let color = fallback
  for (const name of ['negativePoint', 'lastPoint', 'firstPoint', 'highPoint', 'lowPoint'] as const) {
    if (!settings.points[name].visible) continue
    if (name === 'negativePoint' && value < 0 || name === 'lastPoint' && last || name === 'firstPoint' && first
      || name === 'highPoint' && value === range.max || name === 'lowPoint' && value === range.min) color = settings.points[name].color
  }
  return color
}

function columnCommands(settings: ResolvedSparklineSettings, values: readonly SparklineSample[], rect: RenderRect, min: number, max: number,
  yFor: (value: number) => number, positions?: ArrayLike<number>, flags?: ArrayLike<number>, extent?: SparklineExtrema, sampleCount?: number): DrawCommand[] {
  const zero = min <= 0 && max >= 0 ? yFor(0) : min >= 0 ? rect.y + rect.height : rect.y
  const step = rect.width / (sampleCount ?? values.length), width = Math.min(Math.max(.5, step), Math.max(.5, step * .66)), range = extent ?? extrema(values, false)!
  const first = values.findIndex(value => typeof value === 'number'), commands: DrawCommand[] = []
  let last = -1
  for (let index = values.length - 1; index >= 0; index -= 1) if (typeof values[index] === 'number') { last = index; break }
  values.forEach((value, index) => {
    if (typeof value !== 'number' || value === 0) return
    const y = yFor(value), top = Math.min(zero, y), height = Math.max(.5, Math.abs(zero - y)), position = settings.axisOptions.reverse ? values.length - index - 1 : index
    const color = sparklinePointColor(settings, value, range,
      flags?.[index] ? Boolean(flags[index]! & 8) : index === first,
      flags?.[index] ? Boolean(flags[index]! & 16) : index === last, settings.color)!
    const ratio = positions?.[index]
    const center = ratio === undefined ? position * step + step / 2 : (settings.axisOptions.reverse ? 1 - ratio : ratio) * (rect.width - step) + step / 2
    const bar = { x: rect.x + center - width / 2, y: top, width, height }
    commands.push(settings.showRadius ? { kind: 'polygon', points: roundedRectPoints(bar, Math.min(2, width / 2, height / 2)), fill: color, clip: rect }
      : { kind: 'rect', ...bar, fill: color, clip: rect })
  })
  return commands
}
function circlePoints(x: number, y: number, radius: number, count: number): Array<{ x: number; y: number }> {
  return Array.from({ length: count }, (_, index) => { const angle = index / count * Math.PI * 2; return { x: x + Math.cos(angle) * radius, y: y + Math.sin(angle) * radius } })
}
function roundedRectPoints(rect: RenderRect, radius: number): Array<{ x: number; y: number }> {
  const corners = [
    { x: rect.x + rect.width - radius, y: rect.y + radius, angle: -Math.PI / 2 },
    { x: rect.x + rect.width - radius, y: rect.y + rect.height - radius, angle: 0 },
    { x: rect.x + radius, y: rect.y + rect.height - radius, angle: Math.PI / 2 },
    { x: rect.x + radius, y: rect.y + radius, angle: Math.PI },
  ]
  return corners.flatMap(corner => Array.from({ length: 4 }, (_, index) => { const angle = corner.angle + index / 3 * Math.PI / 2; return { x: corner.x + Math.cos(angle) * radius, y: corner.y + Math.sin(angle) * radius } }))
}
function clippedY(points: readonly { x: number; y: number }[], edge: number, below: boolean): Array<{ x: number; y: number }> {
  const output: Array<{ x: number; y: number }> = []
  if (!points.length) return output
  for (let index = 0; index < points.length; index += 1) {
    const a = points[index]!, b = points[(index + 1) % points.length]!, insideA = below ? a.y >= edge : a.y <= edge, insideB = below ? b.y >= edge : b.y <= edge
    if (insideA) output.push(a)
    if (insideA !== insideB) { const ratio = (edge - a.y) / (b.y - a.y); output.push({ x: a.x + (b.x - a.x) * ratio, y: edge }) }
  }
  return output
}
function alphaColor(color: string, alpha: number): string {
  if (color === 'transparent') return color
  const hex = /^#([0-9a-f]{3,8})$/i.exec(color)
  if (hex) {
    const expanded = hex[1]!.length === 3 || hex[1]!.length === 4 ? [...hex[1]!].map(character => character + character).join('') : hex[1]!
    const ownAlpha = expanded.length === 8 ? Number.parseInt(expanded.slice(6), 16) / 255 : 1
    return `rgba(${Number.parseInt(expanded.slice(0, 2), 16)},${Number.parseInt(expanded.slice(2, 4), 16)},${Number.parseInt(expanded.slice(4, 6), 16)},${alpha * ownAlpha})`
  }
  const rgb = /^rgba?\(\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)(?:\s*,\s*([\d.]+))?\s*\)$/i.exec(color)
  return rgb ? `rgba(${rgb[1]},${rgb[2]},${rgb[3]},${alpha * Number(rgb[4] ?? 1)})` : color
}
function gradientSegment(a: SparklinePoint, b: SparklinePoint, rect: RenderRect, color: string): DrawCommand[] {
  const polygon = [{ x: a.x, y: a.y }, { x: b.x, y: b.y }, { x: b.x, y: rect.y + rect.height }, { x: a.x, y: rect.y + rect.height }], output: DrawCommand[] = []
  // Shared polygons give both backends the same area; 12 bands approximate the public .20 -> .05 alpha gradient.
  for (let band = 0; band < 12; band += 1) {
    const start = rect.y + band / 12 * rect.height, end = rect.y + (band + 1) / 12 * rect.height
    const points = clippedY(clippedY(polygon, start, true), end, false)
    if (points.length >= 3) output.push({ kind: 'polygon', points, fill: alphaColor(color, .2 - (band + .5) / 12 * .15), clip: rect })
  }
  return output
}
function pieCommands(values: readonly SparklineSample[], rect: RenderRect, flags?: ArrayLike<number>): DrawCommand[] {
  const slices = values.flatMap((value, index) => typeof value === 'number' && value !== 0 ? [{ value: Math.abs(value), sourceIndex: index }] : [])
  const scale = slices.reduce((maximum, value) => Math.max(maximum, value.value), 0)
  const total = slices.reduce((sum, value) => sum + value.value / scale, 0)
  if (!Number.isFinite(total) || total === 0) return []
  const palette = ['#FF6384', '#36A2EB', '#FFCE56', '#4BC0C0', '#9966FF', '#FF9F40', '#E7E9ED', '#B4A0E5'], radius = Math.min(rect.width, rect.height) / 2
  const center = { x: rect.x + rect.width / 2, y: rect.y + rect.height / 2 }, output: DrawCommand[] = []
  let angle = -Math.PI / 2
  slices.forEach((value, index) => {
    const sweep = value.value / scale / total * Math.PI * 2, segments = Math.max(2, Math.ceil(sweep / (Math.PI * 2) * 64)), points = [center]
    for (let step = 0; step <= segments; step += 1) { const next = angle + sweep * step / segments; points.push({ x: center.x + Math.cos(next) * radius, y: center.y + Math.sin(next) * radius }) }
    output.push({ kind: 'polygon', points, fill: palette[flags ? ((flags[value.sourceIndex] ?? 0) >> 2) & 7 : index % palette.length]!, clip: rect })
    if (slices.length > 1) output.push({ kind: 'line', x1: center.x, y1: center.y, x2: points[1]!.x, y2: points[1]!.y, color: '#ffffff', width: 1, clip: rect })
    angle += sweep
  })
  return output
}
