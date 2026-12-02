import type { ChartPathGradient } from '../../domain/model'
import type { RenderRect } from '../../rendering/contracts'

interface Point { x: number; y: number }

/** DrawingML path stops run from the outer path (0) to the focus rectangle (1).
 * Coordinates remain mark-local, so clipped fragments share one focus region. */
export function chartPathGradientPosition(point: Point, path: ChartPathGradient['path'], focus: ChartPathGradient['focus'],
  bounds: RenderRect, triangles?: readonly (readonly Point[])[]): number {
  const x = (point.x - bounds.x) / (bounds.width || 1), y = (point.y - bounds.y) / (bounds.height || 1)
  const left = focus.left, top = focus.top, right = 1 - focus.right, bottom = 1 - focus.bottom
  if (x >= left && x <= right && y >= top && y <= bottom) return 1
  if (path === 'rect') {
    const distance = Math.max(x < left ? (left - x) / (left || 1) : x > right ? (x - right) / (1 - right || 1) : 0,
      y < top ? (top - y) / (top || 1) : y > bottom ? (y - bottom) / (1 - bottom || 1) : 0)
    return Math.max(0, Math.min(1, 1 - distance))
  }
  const center = { x: (left + right) / 2, y: (top + bottom) / 2 }
  const dx = x - center.x, dy = y - center.y, length = Math.hypot(dx, dy)
  if (length < 1e-12) return 1
  const ux = dx / length, uy = dy / length
  const focusDistance = Math.min(Math.abs(ux) > 1e-12 ? (right - left) / 2 / Math.abs(ux) : Infinity,
    Math.abs(uy) > 1e-12 ? (bottom - top) / 2 / Math.abs(uy) : Infinity)
  let outerDistance: number
  if (path === 'shape' && triangles?.length) {
    outerDistance = 0
    for (const triangle of triangles) for (let index = 0; index < triangle.length; index++) {
      const a = triangle[index]!, b = triangle[(index + 1) % triangle.length]!
      const ax = (a.x - bounds.x) / (bounds.width || 1), ay = (a.y - bounds.y) / (bounds.height || 1)
      const ex = (b.x - a.x) / (bounds.width || 1), ey = (b.y - a.y) / (bounds.height || 1)
      const denominator = ux * ey - uy * ex
      if (Math.abs(denominator) < 1e-12) continue
      const distance = ((ax - center.x) * ey - (ay - center.y) * ex) / denominator
      const along = ((ax - center.x) * uy - (ay - center.y) * ux) / denominator
      if (distance >= 0 && along >= -1e-9 && along <= 1 + 1e-9) outerDistance = Math.max(outerDistance, distance)
    }
  } else if (path === 'shape') {
    // Open strokes have no filled triangle surface. Their mark rectangle is
    // the available outer path; do not silently substitute a circular field.
    outerDistance = Math.min(ux > 1e-12 ? (1 - center.x) / ux : ux < -1e-12 ? -center.x / ux : Infinity,
      uy > 1e-12 ? (1 - center.y) / uy : uy < -1e-12 ? -center.y / uy : Infinity)
  } else {
    // The outer circle is an ellipse in physical mark space. An offset focus
    // casts rays to this ellipse rather than replacing it with a centered fade.
    const cx = center.x - .5, cy = center.y - .5
    const projection = cx * ux + cy * uy
    outerDistance = -projection + Math.sqrt(Math.max(0, projection * projection - cx * cx - cy * cy + .25))
  }
  if (outerDistance <= focusDistance + 1e-12) return length <= focusDistance ? 1 : 0
  return Math.max(0, Math.min(1, (outerDistance - length) / (outerDistance - focusDistance)))
}
