import type { SheetShapeTextWarp } from '../../domain/sheet-shapes.ts'
import { resolveSheetShapeGeometry, type SheetShapeResolvedCommand, type SheetShapeResolvedPath } from './sheet-shape-geometry.ts'
import { normalizeSheetShapeTextWarp, SHEET_SHAPE_TEXT_WARPS } from './sheet-shape-text-warp-model.ts'
import type { ShapeSurfaceBounds } from './sheet-shape-surface-effects.ts'

interface Point { x: number; y: number }
interface Curve { points: Point[]; lengths: number[]; length: number }
export interface SheetShapeTextWarpMapping { point(x: number, y: number): Point }
export interface SheetShapeTextWarpMesh { points: Array<{ source: Point; target: Point }>; columns: number; rows: number; bounds: ShapeSurfaceBounds; draws: number }
function curve(path: SheetShapeResolvedPath): Curve {
  const points: Point[] = []; let current: Point = { x: 0, y: 0 }, start = current
  const append = (point: Point) => { if (!Number.isFinite(point.x + point.y)) throw new RangeError('文字变形路径无法表示。'); points.push(point); current = point }
  const interpolate = (command: SheetShapeResolvedCommand, count: number) => {
    const origin = current
    for (let index = 1; index <= count; index++) {
      const t = index / count, s = 1 - t
      if (command.kind === 'cubic') append({ x: s ** 3 * origin.x + 3 * s * s * t * command.x1 + 3 * s * t * t * command.x2 + t ** 3 * command.x,
        y: s ** 3 * origin.y + 3 * s * s * t * command.y1 + 3 * s * t * t * command.y2 + t ** 3 * command.y })
      else if (command.kind === 'quadratic') append({ x: s * s * origin.x + 2 * s * t * command.x1 + t * t * command.x,
        y: s * s * origin.y + 2 * s * t * command.y1 + t * t * command.y })
      else if (command.kind === 'arc') { const angle = command.start + (command.end - command.start) * t; append({ x: command.cx + command.rx * Math.cos(angle), y: command.cy + command.ry * Math.sin(angle) }) }
    }
  }
  for (const command of path.commands) {
    if (command.kind === 'move') { append({ x: command.x, y: command.y }); start = current }
    else if (command.kind === 'line') append({ x: command.x, y: command.y })
    else if (command.kind === 'close') append(start)
    else interpolate(command, command.kind === 'arc' ? Math.max(8, Math.ceil(Math.abs(command.end - command.start) / (Math.PI / 64))) : 48)
  }
  if (points.length < 2 || points.length > 4096) throw new RangeError('文字变形路径为空或超过采样预算。')
  const lengths = [0]
  for (let index = 1; index < points.length; index++) lengths.push(lengths[index - 1]! + Math.hypot(points[index]!.x - points[index - 1]!.x, points[index]!.y - points[index - 1]!.y))
  return { points, lengths, length: lengths.at(-1)! }
}
function along(curve: Curve, position: number): { point: Point; tangent: Point } {
  const distance = position * curve.length; let low = 0, high = curve.points.length - 1
  while (low + 1 < high) { const middle = (low + high) >>> 1; if (curve.lengths[middle]! <= distance) low = middle; else high = middle }
  const from = curve.points[low]!, to = curve.points[high]!, span = curve.lengths[high]! - curve.lengths[low]!, ratio = span > 1e-9 ? (distance - curve.lengths[low]!) / span : 0
  return { point: { x: from.x + (to.x - from.x) * ratio, y: from.y + (to.y - from.y) * ratio },
    tangent: span > 1e-9 ? { x: (to.x - from.x) / span, y: (to.y - from.y) / span } : { x: 1, y: 0 } }
}
/** The standard warp envelope uses the existing DrawingML guide/path engine.
 * Mapping and raster subdivision do not shape text or evaluate another set of
 * guide formulae; every glyph comes from the shared Docs layout. */
export function sheetShapeTextWarpMapping(raw: SheetShapeTextWarp, width: number, height: number): SheetShapeTextWarpMapping {
  const warp = normalizeSheetShapeTextWarp(raw)
  if (warp.preset === 'textNoShape') return { point: (x, y) => ({ x, y }) }
  const geometry = resolveSheetShapeGeometry(SHEET_SHAPE_TEXT_WARPS[warp.preset]!, width, height, warp.adjustments)
  const curves = geometry.paths.map(curve), paired = curves.length % 2 === 0, bands = paired ? curves.length / 2 : curves.length
  return { point(x, y) {
    const band = Math.max(0, Math.min(bands - 1, Math.floor(y / height * bands))), v = y / height * bands - band, u = x / width
    if (paired) { const top = along(curves[band * 2]!, u).point, bottom = along(curves[band * 2 + 1]!, u).point;
      return { x: top.x + (bottom.x - top.x) * v, y: top.y + (bottom.y - top.y) * v } }
    const { point, tangent } = along(curves[band]!, u), distance = (v - .5) * height / bands
    return { x: point.x - tangent.y * distance, y: point.y + tangent.x * distance }
  } }
}
export function sheetShapeTextWarpMesh(mapping: SheetShapeTextWarpMapping, source: ShapeSurfaceBounds): SheetShapeTextWarpMesh {
  const width = source.right - source.left, height = source.bottom - source.top
  if (!(width > 0 && height > 0)) throw new RangeError('文字变形的源区域无效。')
  const columns = Math.max(12, Math.min(64, Math.ceil(width / 12))), rows = Math.max(4, Math.min(16, Math.ceil(height / 12))), points: SheetShapeTextWarpMesh['points'] = []
  const bounds = { left: Infinity, top: Infinity, right: -Infinity, bottom: -Infinity }
  for (let row = 0; row <= rows; row++) for (let column = 0; column <= columns; column++) {
    const point = { x: source.left + width * column / columns, y: source.top + height * row / rows }, target = mapping.point(point.x, point.y)
    if (!Number.isFinite(target.x + target.y)) throw new RangeError('文字变形产生无效边界。')
    bounds.left = Math.min(bounds.left, target.x); bounds.top = Math.min(bounds.top, target.y); bounds.right = Math.max(bounds.right, target.x); bounds.bottom = Math.max(bounds.bottom, target.y)
    points.push({ source: point, target })
  }
  return { points, columns, rows, bounds: { left: bounds.left - 1, top: bounds.top - 1, right: bounds.right + 1, bottom: bounds.bottom + 1 }, draws: columns * rows * 2 }
}
export function paintSheetShapeTextWarpMesh(context: CanvasRenderingContext2D, source: HTMLCanvasElement, sourceBounds: ShapeSurfaceBounds, mesh: SheetShapeTextWarpMesh, targetOrigin: Point): number {
  const scaleX = source.width / (sourceBounds.right - sourceBounds.left), scaleY = source.height / (sourceBounds.bottom - sourceBounds.top)
  const triangle = (indices: [number, number, number]) => {
    const points = indices.map(index => mesh.points[index]!), from = points.map(point => ({ x: (point.source.x - sourceBounds.left) * scaleX, y: (point.source.y - sourceBounds.top) * scaleY })),
      to = points.map(point => ({ x: point.target.x - targetOrigin.x, y: point.target.y - targetOrigin.y }))
    const [p, q, r] = from as [Point, Point, Point], [a, b, c] = to as [Point, Point, Point], determinant = (q.x - p.x) * (r.y - p.y) - (r.x - p.x) * (q.y - p.y)
    if (Math.abs(determinant) < 1e-12) return
    const m11 = ((b.x - a.x) * (r.y - p.y) - (c.x - a.x) * (q.y - p.y)) / determinant,
      m12 = ((b.y - a.y) * (r.y - p.y) - (c.y - a.y) * (q.y - p.y)) / determinant,
      m21 = ((c.x - a.x) * (q.x - p.x) - (b.x - a.x) * (r.x - p.x)) / determinant,
      m22 = ((c.y - a.y) * (q.x - p.x) - (b.y - a.y) * (r.x - p.x)) / determinant
    context.save()
    try {
      context.beginPath(); context.moveTo(a.x, a.y); context.lineTo(b.x, b.y); context.lineTo(c.x, c.y); context.closePath(); context.clip()
      context.transform(m11, m12, m21, m22, a.x - m11 * p.x - m21 * p.y, a.y - m12 * p.x - m22 * p.y); context.drawImage(source, 0, 0)
    } finally { context.restore() }
  }
  for (let row = 0; row < mesh.rows; row++) for (let column = 0; column < mesh.columns; column++) {
    const a = row * (mesh.columns + 1) + column, b = a + 1, c = a + mesh.columns + 1, d = c + 1
    triangle([a, b, d]); triangle([a, d, c])
  }
  return mesh.draws
}
