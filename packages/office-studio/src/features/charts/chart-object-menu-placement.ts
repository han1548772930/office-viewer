import type { RenderRect } from '../../rendering/contracts'
import type { ChartVector } from './chart-geometry'

const MENU_WIDTH = 32, MENU_HEIGHT = 24, MENU_PADDING = 8

/** Keep the untransformed Ant control inside the visible chart/viewport intersection. */
export function chartObjectMenuPosition(bounds: RenderRect, viewport: RenderRect, vertical: 'top' | 'center' = 'top'): ChartVector | undefined {
  if (![bounds.x, bounds.y, bounds.width, bounds.height, viewport.x, viewport.y, viewport.width, viewport.height].every(Number.isFinite)
    || bounds.width <= 0 || bounds.height <= 0 || viewport.width < MENU_WIDTH || viewport.height < MENU_HEIGHT) return undefined
  const left = Math.max(bounds.x, viewport.x), top = Math.max(bounds.y, viewport.y),
    right = Math.min(bounds.x + bounds.width, viewport.x + viewport.width), bottom = Math.min(bounds.y + bounds.height, viewport.y + viewport.height)
  if (right <= left || bottom <= top) return undefined
  // A sliver of a chart can be narrower than the control. In that case its
  // floating control stays in the viewport next to the visible object edge.
  const minimumX = right - left >= MENU_WIDTH ? left : viewport.x,
    maximumX = right - left >= MENU_WIDTH ? right - MENU_WIDTH : viewport.x + viewport.width - MENU_WIDTH,
    minimumY = bottom - top >= MENU_HEIGHT ? top : viewport.y,
    maximumY = bottom - top >= MENU_HEIGHT ? bottom - MENU_HEIGHT : viewport.y + viewport.height - MENU_HEIGHT
  // Pivot field controls occupy both top and bottom edges; keep their labels clickable.
  const preferredY = vertical === 'center' ? (top + bottom - MENU_HEIGHT) / 2 : top + MENU_PADDING
  return { x: Math.min(maximumX, Math.max(minimumX, right - MENU_WIDTH - MENU_PADDING)),
    y: Math.min(maximumY, Math.max(minimumY, preferredY)) }
}
