import type { RenderRect } from '../contracts.ts'
import type { SheetImageResource } from '../../domain/sheet-images.ts'

export interface SheetCellImageHit extends RenderRect {
  id: string
  resource: SheetImageResource
  clip: RenderRect
  matrix?: { a: number; b: number; c: number; d: number; e: number; f: number }
  rotation?: number
}
const inside = (r: RenderRect, x: number, y: number) => x >= r.x && y >= r.y && x < r.x + r.width && y < r.y + r.height

/** Undo cell text and picture rotations in reverse paint order, after the pane clip. */
export function hitSheetCellImage(hits: readonly SheetCellImageHit[], position: { x: number; y: number }) {
  for (let i = hits.length - 1; i >= 0; i--) {
    const hit = hits[i]!, m = hit.matrix
    let { x, y } = position
    if (!inside(hit.clip, x, y)) continue
    if (m) {
      const det = m.a * m.d - m.b * m.c, dx = x - m.e, dy = y - m.f
      if (!det) continue
      x = (m.d * dx - m.c * dy) / det
      y = (m.a * dy - m.b * dx) / det
    }
    if (hit.rotation) {
      const angle = hit.rotation * Math.PI / 180, c = Math.cos(angle), s = Math.sin(angle)
      const cx = hit.x + hit.width / 2, cy = hit.y + hit.height / 2, dx = x - cx, dy = y - cy
      x = cx + c * dx + s * dy; y = cy - s * dx + c * dy
    }
    if (inside(hit, x, y)) return hit
  }
}

export function sheetGalleryZoom(current: number, action: 'in' | 'out' | 'reset' | number) {
  if (action === 'reset') return 1
  const step = typeof action === 'number' ? -action * 0.001 : action === 'in' ? 0.25 : -0.25
  return Number.isFinite(step) ? Math.max(0.5, Math.min(2, current + step)) : current
}
