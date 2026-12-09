import { drawingAffineBounds, drawingAffineFrame, drawingAffineFromFrame, type DrawingAffineGeometry } from '../../domain/drawing-affine.ts'
import type { DrawCommand } from '../../rendering/contracts.ts'
import { GRID_HEADER_HEIGHT, GRID_HEADER_WIDTH } from '../../rendering/spreadsheet/layout.ts'
import { chartDrawingViewportPoint, type ChartDrawingProjection, type ChartDrawingViewport } from '../charts/chart-drawing-affine.ts'
import { sheetDrawingGestureFrame } from '../sheet-drawings/sheet-drawing-viewport.ts'

// Fixed TransformerManagerTypeArray: left-to-right, top-to-bottom. This also
// determines Ant keyboard focus order and ties between touch hit distances.
export const SHEET_CHART_RESIZE_HANDLES = ['nw', 'n', 'ne', 'w', 'e', 'sw', 's', 'se'] as const
export type SheetChartResizeHandle = typeof SHEET_CHART_RESIZE_HANDLES[number]
type Point = { x: number; y: number }
export interface SheetChartResizeHandleLayout {
  handle: SheetChartResizeHandle
  label: string
  center: Point
  /** Path dimensions in screen CSS pixels; the 1.5px centered stroke is extra. */
  width: number
  height: number
  radius: number
  angle: number
  cursor: string
}
const labels: Record<SheetChartResizeHandle, string> = {
  nw: '左上角调整图表大小', n: '上边调整图表大小', ne: '右上角调整图表大小', e: '右边调整图表大小',
  se: '右下角调整图表大小', s: '下边调整图表大小', sw: '左下角调整图表大小', w: '左边调整图表大小',
}
const strokeWidth = 1.5

/** Fixed Univer 6a0969cc scene.transformer.ts _getResizeAnchorProps and
 * _createResizeAnchor: canva corners are 8px circles, middle handles are
 * 16x5/5x16 capsules, with 1.5px stroke and its -0.75px origin adjustment.
 * Use world edge normals for the gap and orthonormal screen axes for each
 * capsule, retaining this appearance through zoom, shear and reflection. */
export function sheetChartResizeHandleLayouts(chart: ChartDrawingProjection, view: ChartDrawingViewport): SheetChartResizeHandleLayout[] {
  const origin = chartDrawingViewportPoint(chart, { x: 0, y: 0 }, view),
    right = chartDrawingViewportPoint(chart, { x: chart.size.width, y: 0 }, view),
    bottom = chartDrawingViewportPoint(chart, { x: 0, y: chart.size.height }, view),
    u = { x: right.x - origin.x, y: right.y - origin.y }, v = { x: bottom.x - origin.x, y: bottom.y - origin.y },
    area = Math.abs(u.x * v.y - u.y * v.x), uLength = Math.hypot(u.x, u.y), vLength = Math.hypot(v.x, v.y)
  if (![origin.x, origin.y, area, uLength, vLength].every(Number.isFinite)
    || !uLength || !vLength || area / Math.max(uLength, vLength) < 1e-6) return []
  return SHEET_CHART_RESIZE_HANDLES.map(handle => {
    const horizontal = handle === 'n' || handle === 's', vertical = handle === 'e' || handle === 'w',
      x = handle.includes('w') ? 0 : handle.includes('e') ? 1 : 0.5,
      y = handle.includes('n') ? 0 : handle.includes('s') ? 1 : 0.5,
      offsetX = (handle.includes('w') ? -3 : handle.includes('e') ? 3 : 0) - strokeWidth / 2,
      offsetY = (handle.includes('n') ? -3 : handle.includes('s') ? 3 : 0) - strokeWidth / 2,
      du = offsetX * vLength / area, dv = offsetY * uLength / area,
      direction = { x: (x - 0.5) * 2 * u.x / uLength + (y - 0.5) * 2 * v.x / vLength,
        y: (x - 0.5) * 2 * u.y / uLength + (y - 0.5) * 2 * v.y / vLength },
      cursors = ['e', 'se', 's', 'sw', 'w', 'nw', 'n', 'ne'],
      octant = (Math.round(Math.atan2(direction.y, direction.x) / (Math.PI / 4)) + 8) % 8
    return { handle, label: labels[handle], center: { x: origin.x + u.x * (x + du) + v.x * (y + dv),
      y: origin.y + u.y * (x + du) + v.y * (y + dv) },
    width: horizontal ? 16 : vertical ? 5 : 8, height: horizontal ? 5 : vertical ? 16 : 8,
    radius: horizontal || vertical ? 2.5 : 4,
    angle: vertical ? Math.atan2(v.y, v.x) - Math.PI / 2 : Math.atan2(u.y, u.x), cursor: `${cursors[octant]}-resize` }
  })
}

/** Fixed BaseObject.isHit uses the local rectangular bounds plus half the
 * stroke even for rounded artwork. Control.getTouchHitDistance / Scene.pick
 * instead choose the nearest control within 22 screen pixels for touch. */
export function hitSheetChartResizeHandle(handles: readonly SheetChartResizeHandleLayout[], point: Point, pointerType?: string): SheetChartResizeHandleLayout | undefined {
  let nearest: SheetChartResizeHandleLayout | undefined, nearestDistance = Infinity
  for (const handle of [...handles].reverse()) {
    const dx = point.x - handle.center.x, dy = point.y - handle.center.y, cosine = Math.cos(handle.angle), sine = Math.sin(handle.angle),
      x = Math.abs(dx * cosine + dy * sine), y = Math.abs(-dx * sine + dy * cosine),
      hit = x <= handle.width / 2 + strokeWidth / 2 && y <= handle.height / 2 + strokeWidth / 2
    if (pointerType !== 'touch') { if (hit) return handle; continue }
    const distance = Math.hypot(dx, dy)
    if ((distance <= 22 || hit) && distance < nearestDistance) { nearest = handle; nearestDistance = distance }
  }
  return nearest
}

function roundedHandlePolygon(handle: SheetChartResizeHandleLayout, offset: number): Point[] {
  const halfWidth = handle.width / 2 + offset, halfHeight = handle.height / 2 + offset,
    radius = Math.max(0, handle.radius + offset), points: Point[] = [], cosine = Math.cos(handle.angle), sine = Math.sin(handle.angle)
  for (let corner = 0; corner < 4; corner++) {
    const cx = (corner === 0 || corner === 3 ? 1 : -1) * (halfWidth - radius),
      cy = (corner < 2 ? 1 : -1) * (halfHeight - radius)
    for (let step = 0; step <= 8; step++) {
      const angle = corner * Math.PI / 2 + step * Math.PI / 16,
        x = cx + Math.cos(angle) * radius, y = cy + Math.sin(angle) * radius
      points.push({ x: handle.center.x + x * cosine - y * sine, y: handle.center.y + x * sine + y * cosine })
    }
  }
  return points
}

export function sheetChartResizeHandleCommands(chart: ChartDrawingProjection, chartId: string, zoom: number, color: string, fill: string): DrawCommand[] {
  const scale = Number.isFinite(zoom) && zoom > 0 ? zoom / 100 : 1,
    handles = sheetChartResizeHandleLayouts(chart, { zoom, scrollLeft: 0, scrollTop: 0 }),
    world = (point: Point) => ({ x: GRID_HEADER_WIDTH + (point.x - GRID_HEADER_WIDTH) / scale,
      y: GRID_HEADER_HEIGHT + (point.y - GRID_HEADER_HEIGHT) / scale })
  return handles.flatMap(handle => [
    { kind: 'polygon' as const, points: roundedHandlePolygon(handle, strokeWidth / 2).map(world), fill: color,
      drawingRef: { kind: 'chart' as const, id: chartId }, drawingOverlay: true },
    { kind: 'polygon' as const, points: roundedHandlePolygon(handle, -strokeWidth / 2).map(world), fill,
      drawingRef: { kind: 'chart' as const, id: chartId }, drawingOverlay: true },
  ])
}

/** Pure gesture adapter. Fixed canvas-float-dom-manager.service.ts applies
 * SHEET_CHART_TRANSFORMER_CONFIG.keepRatio=false, overriding the generic
 * transformer's true default. Keep free resizing here; Shift ratio and Alt
 * center remain the project's accepted modifier contract.
 * Resizing uses the common retained-basis algorithm;
 * the chart's 160x120 minimum displayed edge lengths are converted to its
 * local CSS pixels. Already smaller imported charts do not jump on the
 * untouched axis. North/west keep their opposite edge, including reflections.
 * Interpolating a boundary-limited pointer preserves that same fixed anchor. */
export function sheetChartPlacementDraft(chart: ChartDrawingProjection, start: Point, point: Point, view: ChartDrawingViewport,
  handle?: SheetChartResizeHandle, modifiers: { shiftKey?: boolean; altKey?: boolean } = {}): ChartDrawingProjection {
  const frame = chart.drawingGeometry ?? drawingAffineFromFrame({ left: chart.position.x - GRID_HEADER_WIDTH,
    top: chart.position.y - GRID_HEADER_HEIGHT, ...chart.size }),
    before = drawingAffineFrame(frame), initialBounds = drawingAffineBounds(frame),
    scale = Number.isFinite(view.zoom) && view.zoom > 0 ? view.zoom / 100 : 1,
    world = (value: Point) => ({ x: (value.x + view.scrollLeft - (view.headerWidth ?? GRID_HEADER_WIDTH)) / scale,
      y: (value.y + view.scrollTop - (view.headerHeight ?? GRID_HEADER_HEIGHT)) / scale }),
    first = world(start), last = world(point),
    minimumSize = { width: frame.width * Math.min(160, before.width) / before.width,
      height: frame.height * Math.min(120, before.height) / before.height },
    candidate = (fraction: number) => sheetDrawingGestureFrame(frame, first,
      { x: first.x + (last.x - first.x) * fraction, y: first.y + (last.y - first.y) * fraction }, handle,
      { ...modifiers, ...(handle ? { minimumSize } : {}) }),
    floor = { x: Math.min(-GRID_HEADER_WIDTH, initialBounds.left), y: Math.min(-GRID_HEADER_HEIGHT, initialBounds.top) },
    inside = (value: DrawingAffineGeometry) => { const bounds = drawingAffineBounds(value); return bounds.left >= floor.x && bounds.top >= floor.y }
  let geometry = candidate(1)
  if (!inside(geometry)) {
    let lower = 0, upper = 1
    for (let step = 0; step < 32; step++) {
      const middle = (lower + upper) / 2
      if (inside(candidate(middle))) lower = middle
      else upper = middle
    }
    geometry = candidate(lower)
  }
  const after = drawingAffineFrame(geometry), bounds = drawingAffineBounds(geometry)
  return { position: { x: Math.max(0, GRID_HEADER_WIDTH + bounds.left), y: Math.max(0, GRID_HEADER_HEIGHT + bounds.top) },
    size: handle ? { width: chart.size.width * after.width / before.width, height: chart.size.height * after.height / before.height } : { ...chart.size },
    ...(chart.drawingGeometry ? { drawingGeometry: geometry } : {}) }
}

/** One author patch carries the origin, renderer size and exact retained
 * matrix together; a west/north resize must never commit a size alone. */
export function sheetChartPlacementPatch(before: ChartDrawingProjection, after: ChartDrawingProjection):
  Partial<ChartDrawingProjection> | undefined {
  const equal = (a: number, b: number) => Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b)),
    sameGeometry = (a?: DrawingAffineGeometry, b?: DrawingAffineGeometry) => !a || !b ? a === b
      : equal(a.width, b.width) && equal(a.height, b.height)
        && (['a', 'b', 'c', 'd', 'e', 'f'] as const).every(key => equal(a.matrix[key], b.matrix[key]))
  if (equal(before.position.x, after.position.x) && equal(before.position.y, after.position.y)
    && equal(before.size.width, after.size.width) && equal(before.size.height, after.size.height)
    && sameGeometry(before.drawingGeometry, after.drawingGeometry)) return
  return { position: { ...after.position }, size: { ...after.size },
    ...(before.drawingGeometry || after.drawingGeometry ? { drawingGeometry: after.drawingGeometry } : {}) }
}
