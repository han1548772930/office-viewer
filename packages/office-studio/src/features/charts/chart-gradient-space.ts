import type { RenderRect } from '../../rendering/contracts'
import type { ChartAutomaticGradient, ChartGradientPoint } from './chart-auto-gradient'

type Point = ChartGradientPoint

export function chartGradientLocalPoint(point: Point, gradient: ChartAutomaticGradient): Point {
  const matrix = gradient.transform
  if (!matrix) return point
  const determinant = matrix.a * matrix.d - matrix.b * matrix.c
  if (!Number.isFinite(determinant) || Math.abs(determinant) < 1e-12) throw new RangeError('图表渐变变换不可逆。')
  const x = point.x - matrix.e, y = point.y - matrix.f
  return { x: (matrix.d * x - matrix.c * y) / determinant, y: (matrix.a * y - matrix.b * x) / determinant }
}

export function chartGradientWorldPoint(point: Point, gradient: ChartAutomaticGradient): Point {
  const matrix = gradient.transform
  return matrix ? { x: matrix.a * point.x + matrix.c * point.y + matrix.e, y: matrix.b * point.x + matrix.d * point.y + matrix.f } : point
}

/** Native scaled=false keeps the authored vector angle as the mark changes
 * aspect ratio. The normalized midpoint and span remain author controlled. */
export function chartGradientLinearVector(gradient: ChartAutomaticGradient, bounds: RenderRect): { start: Point; vector: Point } {
  const dx = gradient.end.x - gradient.start.x, dy = gradient.end.y - gradient.start.y
  if (gradient.scaled !== false || dx === 0 && dy === 0) return {
    start: { x: bounds.x + gradient.start.x * bounds.width, y: bounds.y + gradient.start.y * bounds.height },
    vector: { x: dx * bounds.width, y: dy * bounds.height },
  }
  const length = Math.hypot(dx, dy), ux = dx / length, uy = dy / length
  const span = (Math.abs(ux) * bounds.width + Math.abs(uy) * bounds.height) * length / (Math.abs(ux) + Math.abs(uy))
  const vector = { x: ux * span, y: uy * span }
  return { vector, start: { x: bounds.x + (gradient.start.x + gradient.end.x) * bounds.width / 2 - vector.x / 2,
    y: bounds.y + (gradient.start.y + gradient.end.y) * bounds.height / 2 - vector.y / 2 } }
}

export interface ChartGradientTile { bounds: RenderRect; flipX: boolean; flipY: boolean }

/** Enumerate only tiles intersecting the actual mark, including negative tile
 * indexes. Callers clip each tile before appending to prevent alpha overlap. */
export function* chartGradientTiles(gradient: ChartAutomaticGradient, mark: RenderRect, coverage: RenderRect, limit: number): Generator<ChartGradientTile> {
  const inset = gradient.tileRect ?? { left: 0, top: 0, right: 0, bottom: 0 }
  const x = mark.x + inset.left * mark.width, y = mark.y + inset.top * mark.height
  const width = (1 - inset.left - inset.right) * mark.width, height = (1 - inset.top - inset.bottom) * mark.height
  if (![x, y, width, height].every(Number.isFinite) || width <= 0 || height <= 0) throw new RangeError('图表渐变平铺矩形须具有有限正宽高。')
  const firstX = Math.floor((coverage.x - x) / width), lastX = Math.ceil((coverage.x + coverage.width - x) / width) - 1
  const firstY = Math.floor((coverage.y - y) / height), lastY = Math.ceil((coverage.y + coverage.height - y) / height) - 1
  const count = Math.max(0, lastX - firstX + 1) * Math.max(0, lastY - firstY + 1)
  if (![firstX, firstY, lastX, lastY, count].every(Number.isSafeInteger) || count > limit) throw new RangeError('图表渐变平铺数量超出几何预算。')
  for (let row = firstY; row <= lastY; row++) for (let column = firstX; column <= lastX; column++) yield {
    bounds: { x: x + column * width, y: y + row * height, width, height },
    flipX: (gradient.flip === 'x' || gradient.flip === 'xy') && Math.abs(column % 2) === 1,
    flipY: (gradient.flip === 'y' || gradient.flip === 'xy') && Math.abs(row % 2) === 1,
  }
}

export function chartGradientTilePaint(gradient: ChartAutomaticGradient, tile: ChartGradientTile): ChartAutomaticGradient {
  const { tileRect: _tileRect, flip: _flip, ...paint } = gradient
  const point = (value: Point) => ({ x: tile.flipX ? 1 - value.x : value.x, y: tile.flipY ? 1 - value.y : value.y })
  const focus = gradient.focus
  return { ...paint, bounds: tile.bounds, start: point(gradient.start), end: point(gradient.end),
    ...(focus ? { focus: { left: tile.flipX ? focus.right : focus.left, right: tile.flipX ? focus.left : focus.right,
      top: tile.flipY ? focus.bottom : focus.top, bottom: tile.flipY ? focus.top : focus.bottom } } : {}) }
}
