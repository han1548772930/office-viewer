import type { SheetShapeGeometryPath, SheetShapePresetGeometry } from '../../domain/sheet-shapes.ts'
import { SheetShapeError } from './sheet-shape-model.ts'

export interface SheetShapeSvgViewBox { left: number; top: number; width: number; height: number }
type Command = SheetShapeGeometryPath['commands'][number]
interface Point { x: number; y: number }
const TAU = Math.PI * 2
const invalid = (message: string): never => { throw new SheetShapeError('SHEET_SHAPE_SVG_PATH', message) }

/** Endpoint-form SVG elliptical arc converted to at most four cubic segments.
 * SVG 2, implementation notes F.6: correct undersized radii before solving the
 * center. Control points remain ordinary, namespace-free DrawingML coordinates. */
function arcCubics(start: Point, end: Point, radiusX: number, radiusY: number, rotation: number, large: boolean, sweep: boolean): number[][] {
  let rx = Math.abs(radiusX), ry = Math.abs(radiusY)
  if (start.x === end.x && start.y === end.y) return []
  if (!rx || !ry) return [[end.x, end.y]]
  const phi = rotation % 360 * Math.PI / 180, cos = Math.cos(phi), sin = Math.sin(phi), dx = (start.x - end.x) / 2, dy = (start.y - end.y) / 2,
    x = cos * dx + sin * dy, y = -sin * dx + cos * dy, scale = Math.hypot(x / rx, y / ry)
  if (scale > 1) { rx *= scale; ry *= scale }
  const nx = x / rx, ny = y / ry, norm = nx * nx + ny * ny, coefficient = (large === sweep ? -1 : 1) * Math.sqrt(Math.max(0, (1 - norm) / Math.max(Number.MIN_VALUE, norm))),
    centerX = coefficient * rx * ny, centerY = -coefficient * ry * nx,
    cx = cos * centerX - sin * centerY + (start.x + end.x) / 2, cy = sin * centerX + cos * centerY + (start.y + end.y) / 2,
    u = { x: (x - centerX) / rx, y: (y - centerY) / ry }, v = { x: (-x - centerX) / rx, y: (-y - centerY) / ry },
    angle = Math.atan2(u.y, u.x)
  let delta = Math.atan2(u.x * v.y - u.y * v.x, u.x * v.x + u.y * v.y)
  if (sweep && delta < 0) delta += TAU
  if (!sweep && delta > 0) delta -= TAU
  const count = Math.max(1, Math.ceil(Math.abs(delta) / (Math.PI / 2))), step = delta / count, result: number[][] = [],
    point = (angle: number): Point => ({ x: cx + cos * rx * Math.cos(angle) - sin * ry * Math.sin(angle), y: cy + sin * rx * Math.cos(angle) + cos * ry * Math.sin(angle) }),
    tangent = (angle: number): Point => ({ x: -cos * rx * Math.sin(angle) - sin * ry * Math.cos(angle), y: -sin * rx * Math.sin(angle) + cos * ry * Math.cos(angle) })
  for (let index = 0; index < count; index++) {
    const a = angle + step * index, b = a + step, p = point(a), q = index === count - 1 ? end : point(b), pDerivative = tangent(a), qDerivative = tangent(b), factor = 4 / 3 * Math.tan(step / 4)
    result.push([p.x + factor * pDerivative.x, p.y + factor * pDerivative.y, q.x - factor * qDerivative.x, q.y - factor * qDerivative.y, q.x, q.y])
  }
  return result
}

/** Parse SVG path data without executing DOM, SVG markup or a commercial SDK.
 * Returned numeric commands are in the viewBox's translated coordinate space;
 * path.width/height apply the same scale in Canvas, Worker and OOXML adapters. */
export function parseSheetShapeSvgPath(source: string, viewBox: SheetShapeSvgViewBox): SheetShapePresetGeometry {
  if (typeof source !== 'string' || source.length > 1000000 || !source.trim()) invalid('SVG路径为空或超过预算。')
  if (![viewBox.left, viewBox.top, viewBox.width, viewBox.height].every(value => Number.isFinite(value) && Math.abs(value) <= 1e9) || viewBox.width <= 0 || viewBox.height <= 0) invalid('SVG viewBox无效。')
  let offset = 0, current: Point = { x: 0, y: 0 }, start: Point = { x: 0, y: 0 }, previous = '', cubicControl: Point | undefined, quadraticControl: Point | undefined
  const commands: Command[] = [], numberPattern = /[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/y,
    skip = () => { while (offset < source.length && /[\s,]/.test(source[offset]!)) offset++ },
    read = (): number => { skip(); numberPattern.lastIndex = offset; const match = numberPattern.exec(source); if (!match) invalid(`SVG路径在${offset}处缺少数字。`); offset = numberPattern.lastIndex; const value = Number(match[0]); if (!Number.isFinite(value) || Math.abs(value) > 1e9) invalid('SVG路径数值超过预算。'); return value },
    flag = (): boolean => { skip(); const value = source[offset++]; if (value !== '0' && value !== '1') invalid('SVG椭圆弧标志必须是0或1。'); return value === '1' },
    translated = (values: number[]): number[] => values.map((value, index) => value - (index % 2 === 0 ? viewBox.left : viewBox.top)),
    push = (kind: Command['kind'], values: number[]) => { if (commands.length >= 100000 || values.some(value => !Number.isFinite(value) || Math.abs(value) > 1e12)) invalid('SVG路径几何超过预算。'); commands.push({ kind, values: translated(values) }) },
    point = (relative: boolean): Point => { const x = read(), y = read(); return { x: x + (relative ? current.x : 0), y: y + (relative ? current.y : 0) } }
  let command = ''
  while (true) {
    skip(); if (offset >= source.length) break
    if (/[A-Za-z]/.test(source[offset]!)) { command = source[offset++]!; if (!/[MLHVCSQTAZmlhvcsqtaz]/.test(command)) invalid('SVG路径包含未知命令。') }
    else if (!command || command.toUpperCase() === 'Z') invalid('SVG路径缺少命令。')
    const kind = command.toUpperCase(), relative = command !== kind
    if (!commands.length && kind !== 'M') invalid('SVG路径必须从move开始。')
    if (kind === 'Z') { if (commands.length >= 100000) invalid('SVG路径命令超过预算。'); commands.push({ kind: 'close', values: [] }); current = { ...start }; cubicControl = quadraticControl = undefined; previous = kind; command = ''; continue }
    if (kind === 'M' || kind === 'L') {
      const target = point(relative); push(kind === 'M' ? 'move' : 'line', [target.x, target.y]); current = target
      if (kind === 'M') { start = { ...target }; command = relative ? 'l' : 'L' }
    } else if (kind === 'H' || kind === 'V') {
      const value = read(); current = kind === 'H' ? { x: value + (relative ? current.x : 0), y: current.y } : { x: current.x, y: value + (relative ? current.y : 0) }; push('line', [current.x, current.y])
    } else if (kind === 'C' || kind === 'S') {
      const first = kind === 'C' ? point(relative) : cubicControl && (previous === 'C' || previous === 'S') ? { x: 2 * current.x - cubicControl.x, y: 2 * current.y - cubicControl.y } : { ...current }, second = point(relative), target = point(relative)
      push('cubic', [first.x, first.y, second.x, second.y, target.x, target.y]); cubicControl = second; current = target
    } else if (kind === 'Q' || kind === 'T') {
      const control = kind === 'Q' ? point(relative) : quadraticControl && (previous === 'Q' || previous === 'T') ? { x: 2 * current.x - quadraticControl.x, y: 2 * current.y - quadraticControl.y } : { ...current }, target = point(relative)
      push('quadratic', [control.x, control.y, target.x, target.y]); quadraticControl = control; current = target
    } else if (kind === 'A') {
      const rx = read(), ry = read(), rotation = read(), large = flag(), sweep = flag(), target = point(relative)
      for (const segment of arcCubics(current, target, rx, ry, rotation, large, sweep)) push(segment.length === 2 ? 'line' : 'cubic', segment)
      current = target
    }
    if (kind !== 'C' && kind !== 'S') cubicControl = undefined
    if (kind !== 'Q' && kind !== 'T') quadraticControl = undefined
    previous = kind
  }
  if (!commands.length) invalid('SVG路径没有几何命令。')
  return { adjustments: [], guides: [], handles: [], connections: [], textRect: { left: 'l', top: 't', right: 'r', bottom: 'b' },
    paths: [{ width: viewBox.width, height: viewBox.height, fill: 'norm', stroke: true, commands }] }
}
