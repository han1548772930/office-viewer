import type { DrawCommand, RenderRect } from '../../rendering/contracts.ts'
import { editorOutlineCommands } from '../../rendering/editor-outline.ts'
import { chartDrawingWorldPoint, type ChartDrawingProjection } from '../charts/chart-drawing-affine.ts'

/** Fixed Univer 6a0969cc transformer-config.ts and scene.transformer.ts
 * _getOutlinePosition: spacing 2 + stroke 1; path starts at -3.5 and
 * extends by 6. Colors remain under the workbench theme contract.
 * Compute the normal offset in world space so shear, reflection and zoom do
 * not change the screen gap. These are transient drawing overlays only. */
export function sheetChartSelectionCommands(chart: ChartDrawingProjection, chartId: string, zoom: number, color: string): DrawCommand[] {
  const scale = Number.isFinite(zoom) && zoom > 0 ? zoom / 100 : 1,
    origin = chartDrawingWorldPoint(chart, { x: 0, y: 0 }),
    right = chartDrawingWorldPoint(chart, { x: chart.size.width, y: 0 }),
    bottom = chartDrawingWorldPoint(chart, { x: 0, y: chart.size.height }),
    u = { x: right.x - origin.x, y: right.y - origin.y }, v = { x: bottom.x - origin.x, y: bottom.y - origin.y },
    area = Math.abs(u.x * v.y - u.y * v.x), uLength = Math.hypot(u.x, u.y), vLength = Math.hypot(v.x, v.y)
  if (![origin.x, origin.y, area, uLength, vLength].every(Number.isFinite)
    || !uLength || !vLength || area / Math.max(uLength, vLength) < 1e-6) return []
  const before = 3.5 / scale, after = 2.5 / scale,
    du = before * vLength / area, dv = before * uLength / area,
    endU = after * vLength / area, endV = after * uLength / area,
    point = (x: number, y: number) => ({ x: origin.x + u.x * x + v.x * y, y: origin.y + u.y * x + v.y * y })
  return editorOutlineCommands([point(-du, -dv), point(1 + endU, -dv), point(1 + endU, 1 + endV), point(-du, 1 + endV)], color, 1 / scale)
    .map(command => ({ ...command, drawingRef: { kind: 'chart' as const, id: chartId }, drawingOverlay: true }))
}

/** Tooltip portals must not keep an offscreen or header-clipped anchor alive.
 * A zero-sized rectangle represents the actual content pointer. */
export function sheetChartTooltipAnchor(bounds: RenderRect, viewport: RenderRect): { x: number; y: number } | undefined {
  if (![bounds.x, bounds.y, bounds.width, bounds.height, viewport.x, viewport.y, viewport.width, viewport.height].every(Number.isFinite)
    || bounds.width < 0 || bounds.height < 0 || viewport.width <= 0 || viewport.height <= 0) return
  const left = Math.max(bounds.x, viewport.x), top = Math.max(bounds.y, viewport.y),
    right = Math.min(bounds.x + bounds.width, viewport.x + viewport.width), bottom = Math.min(bounds.y + bounds.height, viewport.y + viewport.height)
  if (left > right || top > bottom || left >= viewport.x + viewport.width || top >= viewport.y + viewport.height
    || bounds.width > 0 && left === right || bounds.height > 0 && top === bottom) return
  return { x: (left + right) / 2, y: (top + bottom) / 2 }
}
