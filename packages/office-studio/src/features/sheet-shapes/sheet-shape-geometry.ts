import type { ShapeRenderInput, SheetShapeAdjustHandle, SheetShapePresetGeometry, SheetShapeGuideValue, SheetShapeGeometryPath } from '../../domain/sheet-shapes.ts'
import presets from './data/drawingml-presets.json'
import { SheetShapeError } from './sheet-shape-model.ts'
import { parseSheetShapeSvgPath } from './sheet-shape-svg.ts'

/** Generated data is pinned standard DrawingML; no commercial engine code. */
export const SHEET_SHAPE_PRESET_GEOMETRY = presets as Readonly<Record<string, SheetShapePresetGeometry>>
export type SheetShapeResolvedCommand =
  | { kind: 'move' | 'line'; x: number; y: number }
  | { kind: 'cubic'; x1: number; y1: number; x2: number; y2: number; x: number; y: number }
  | { kind: 'quadratic'; x1: number; y1: number; x: number; y: number }
  | { kind: 'arc'; cx: number; cy: number; rx: number; ry: number; start: number; end: number; anticlockwise: boolean }
  | { kind: 'close' }
export interface SheetShapeResolvedPath { fill: SheetShapeGeometryPath['fill']; stroke: boolean; extrusion: boolean; commands: SheetShapeResolvedCommand[] }
export interface SheetShapeResolvedHandle extends SheetShapeAdjustHandle {
  position: { x: number; y: number }; limits: { minX?: number; maxX?: number; minY?: number; maxY?: number; minRadius?: number; maxRadius?: number; minAngle?: number; maxAngle?: number }
}
export interface SheetShapeResolvedGeometry {
  paths: SheetShapeResolvedPath[]; textRect: { left: number; top: number; width: number; height: number }
  connections: Array<{ x: number; y: number; angle: number }>; handles: SheetShapeResolvedHandle[]; guides: Readonly<Record<string, number>>
}
const TAU = Math.PI * 2, ANGLE = Math.PI / 10800000
function finite(value: number): number { if (!Number.isFinite(value)) throw new SheetShapeError('SHEET_SHAPE_GEOMETRY', '形状几何产生非有限坐标。'); return value }
function baseGuides(width: number, height: number): Record<string, number> {
  const values: Record<string, number> = Object.create(null), short = Math.min(width, height), long = Math.max(width, height)
  Object.assign(values, { w: width, h: height, l: 0, t: 0, r: width, b: height, hc: width / 2, vc: height / 2, ss: short, ls: long, cd: 21600000, cd2: 10800000, cd4: 5400000, cd8: 2700000, cd16: 1350000, cd32: 675000,
    '3cd4': 16200000, '3cd8': 8100000, '5cd8': 13500000, '7cd8': 18900000 })
  for (const [prefix, size] of [['wd', width], ['hd', height], ['ssd', short], ['lsd', long]] as const) for (const divisor of [2, 3, 4, 5, 6, 8, 10, 12, 16, 32]) values[`${prefix}${divisor}`] = size / divisor
  return values
}
export function evaluateSheetShapeGuide(formula: string, resolve: (value: SheetShapeGuideValue) => number): number {
  const [operation, ...tokens] = formula.trim().split(/\s+/), args = tokens.map(resolve), a = args[0] ?? 0, b = args[1] ?? 0, c = args[2] ?? 0,
    divide = (top: number, bottom: number) => bottom === 0 ? 0 : top / bottom
  const arities: Record<string, number> = { val: 1, '+-': 3, '*/': 3, '+/': 3, '?:': 3, abs: 1, min: 2, max: 2, sqrt: 1, mod: 3, sin: 2, cos: 2, tan: 2, at2: 2, cat2: 3, sat2: 3, pin: 3 }
  if (arities[operation!] !== args.length) throw new SheetShapeError('SHEET_SHAPE_GUIDE', '未知几何运算或参数数量错误。')
  switch (operation) {
    case 'val': return a
    case '+-': return finite(a + b - c)
    case '*/': return finite(divide(a * b, c))
    case '+/': return finite(divide(a + b, c))
    case '?:': return a > 0 ? b : c
    case 'abs': return Math.abs(a)
    case 'min': return Math.min(a, b)
    case 'max': return Math.max(a, b)
    case 'sqrt': return Math.sqrt(Math.max(0, a))
    case 'mod': return Math.hypot(a, b, c)
    case 'sin': return a * Math.sin(b * ANGLE)
    case 'cos': return a * Math.cos(b * ANGLE)
    case 'tan': return finite(a * Math.tan(b * ANGLE))
    case 'at2': return Math.atan2(b, a) / ANGLE
    case 'cat2': return a * Math.cos(Math.atan2(c, b))
    case 'sat2': return a * Math.sin(Math.atan2(c, b))
    case 'pin': return Math.max(a, Math.min(c, b))
    default: throw new SheetShapeError('SHEET_SHAPE_GUIDE', '未知几何运算。')
  }
}
function parametricAngle(angle: number, rx: number, ry: number): number {
  // DrawingML angles identify rays of the unscaled circle. Canvas ellipse uses
  // parametric angles; reconstruct the same ray after unequal axis scaling.
  const reduced = ((angle % TAU) + TAU) % TAU, raw = Math.atan2(rx * Math.sin(reduced), ry * Math.cos(reduced))
  return raw < 0 ? raw + TAU : raw
}
export function resolveSheetShapeGeometry(definition: SheetShapePresetGeometry, width: number, height: number, adjustments: Readonly<Record<string, number>> = {}): SheetShapeResolvedGeometry {
  if (![width, height].every(value => Number.isFinite(value) && value > 0 && value <= 1e9)) throw new SheetShapeError('SHEET_SHAPE_GEOMETRY', '形状尺寸无效。')
  const context = baseGuides(width, height), resolve = (value: SheetShapeGuideValue): number => {
    if (typeof value === 'number') return finite(value)
    if (/^-?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(value)) return finite(Number(value))
    if (!Object.hasOwn(context, value)) throw new SheetShapeError('SHEET_SHAPE_GUIDE_REFERENCE', `形状几何引用不存在：${value}。`)
    return context[value]!
  }
  if (definition.adjustments.length + definition.guides.length > 20000 || definition.paths.reduce((sum, path) => sum + path.commands.length, 0) > 100000) throw new SheetShapeError('SHEET_SHAPE_LIMIT', '形状几何超过计算预算。')
  for (const guide of definition.adjustments) context[guide.name] = Object.hasOwn(adjustments, guide.name) ? finite(adjustments[guide.name]!) : evaluateSheetShapeGuide(guide.formula, resolve)
  for (const guide of definition.guides) context[guide.name] = evaluateSheetShapeGuide(guide.formula, resolve)
  const paths = definition.paths.map<SheetShapeResolvedPath>(path => {
    const sx = path.width ? width / path.width : 1, sy = path.height ? height / path.height : 1, commands: SheetShapeResolvedCommand[] = []
    let x = 0, y = 0, startX = 0, startY = 0
    for (const command of path.commands) {
      const values = command.values.map(resolve), px = (index: number) => finite(values[index]! * sx), py = (index: number) => finite(values[index]! * sy)
      switch (command.kind) {
        case 'move': x = px(0); y = py(1); startX = x; startY = y; commands.push({ kind: 'move', x, y }); break
        case 'line': x = px(0); y = py(1); commands.push({ kind: 'line', x, y }); break
        case 'cubic': x = px(4); y = py(5); commands.push({ kind: 'cubic', x1: px(0), y1: py(1), x2: px(2), y2: py(3), x, y }); break
        case 'quadratic': x = px(2); y = py(3); commands.push({ kind: 'quadratic', x1: px(0), y1: py(1), x, y }); break
        case 'arc': {
          const rawRx = Math.abs(values[0]!), rawRy = Math.abs(values[1]!), rx = rawRx * sx, ry = rawRy * sy, a = values[2]! * ANGLE, sweep = Math.max(-TAU, Math.min(TAU, values[3]! * ANGLE))
          if (rx <= 0 || ry <= 0 || !sweep) break
          const start = parametricAngle(a, rawRx, rawRy), finish = parametricAngle(a + sweep, rawRx, rawRy), anticlockwise = sweep < 0,
            delta = Math.abs(sweep) >= TAU - 1e-9 ? (anticlockwise ? -TAU : TAU) : anticlockwise ? -((start - finish + TAU) % TAU) : (finish - start + TAU) % TAU,
            end = start + delta, cx = x - rx * Math.cos(start), cy = y - ry * Math.sin(start)
          commands.push({ kind: 'arc', cx, cy, rx, ry, start, end, anticlockwise }); x = cx + rx * Math.cos(end); y = cy + ry * Math.sin(end); break
        }
        case 'close': commands.push({ kind: 'close' }); x = startX; y = startY; break
      }
    }
    return { fill: path.fill ?? 'norm', stroke: path.stroke !== false, extrusion: path.extrusion !== false, commands }
  })
  const left = resolve(definition.textRect.left), top = resolve(definition.textRect.top), right = resolve(definition.textRect.right), bottom = resolve(definition.textRect.bottom)
  return { paths, textRect: { left, top, width: Math.max(0, right - left), height: Math.max(0, bottom - top) },
    connections: definition.connections.map(site => ({ x: resolve(site.x), y: resolve(site.y), angle: resolve(site.angle) / 60000 })),
    handles: definition.handles.map(handle => ({ ...handle, position: { x: resolve(handle.x), y: resolve(handle.y) }, limits: Object.fromEntries(
      (['minX', 'maxX', 'minY', 'maxY', 'minRadius', 'maxRadius', 'minAngle', 'maxAngle'] as const).flatMap(key => handle[key] === undefined ? [] : [[key, resolve(handle[key]!)]]) ) })), guides: context }
}
export function sheetShapeGeometry(shape: Pick<ShapeRenderInput, 'source' | 'geometry'>): SheetShapeResolvedGeometry | undefined {
  if (shape.source.kind === 'preset' && (shape.source.preset === 'none' || shape.source.preset === 'smartArt')) return undefined
  const definition = shape.source.kind === 'path' ? parseSheetShapeSvgPath(shape.source.path, shape.source.viewBox)
    : shape.source.kind === 'custom' ? shape.source.geometry : SHEET_SHAPE_PRESET_GEOMETRY[shape.source.preset]
  if (!definition) throw new SheetShapeError('SHEET_SHAPE_PRESET', `未知形状几何：${shape.source.kind === 'preset' ? shape.source.preset : 'custom'}。`)
  return resolveSheetShapeGeometry(definition, shape.geometry.width, shape.geometry.height, shape.source.kind === 'path' ? undefined : shape.source.adjustments)
}
export function sheetShapeCanvasPath(commands: readonly SheetShapeResolvedCommand[]): Path2D {
  const path = new Path2D()
  for (const command of commands) switch (command.kind) {
    case 'move': path.moveTo(command.x, command.y); break
    case 'line': path.lineTo(command.x, command.y); break
    case 'cubic': path.bezierCurveTo(command.x1, command.y1, command.x2, command.y2, command.x, command.y); break
    case 'quadratic': path.quadraticCurveTo(command.x1, command.y1, command.x, command.y); break
    case 'arc': path.ellipse(command.cx, command.cy, command.rx, command.ry, 0, command.start, command.end, command.anticlockwise); break
    case 'close': path.closePath(); break
  }
  return path
}
