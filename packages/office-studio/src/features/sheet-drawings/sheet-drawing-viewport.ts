import type { CellRange } from '../../domain/model.ts'
import type { SheetDrawingAffineGeometry, SheetDrawingLeafRef, SheetDrawingRef } from '../../domain/sheet-drawings.ts'
import { drawingAffineBounds, drawingAffinePoint, invertDrawingAffine, multiplyDrawingAffine, normalizeDrawingAffineGeometry } from '../../domain/drawing-affine.ts'
import { drawingGeometryContains, drawingGraph, drawingHitOrder, drawingPickTarget, drawingRefKey, type SheetDrawingSceneInput } from '../drawing-groups/index.ts'
import type { RenderRect } from '../../rendering/contracts.ts'
import { intersectRect } from '../../rendering/geometry.ts'
import { gridViewportHeaders, type GridViewport, type SpreadsheetGeometry } from '../../rendering/spreadsheet/layout.ts'

export const SHEET_DRAWING_HANDLES = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'] as const
export type SheetDrawingHandle = typeof SHEET_DRAWING_HANDLES[number] | 'rotate'
export interface SheetDrawingPaneLayout {
  frame: SheetDrawingAffineGeometry
  bounds: RenderRect
  clip: RenderRect
  frozenX: boolean
  frozenY: boolean
  sheetOriginX?: number
  sheetOriginY?: number
  handles: Record<SheetDrawingHandle, { x: number; y: number }>
}
export function sheetDrawingPaneLayouts(geometry: SpreadsheetGeometry, viewport: GridViewport, frame: SheetDrawingAffineGeometry, includeOutsideFrame = false): SheetDrawingPaneLayout[] {
  return geometry.panes(viewport).flatMap(pane => {
    if (!pane.clip.width || !pane.clip.height) return []
    const frozenX = geometry.frozenColumns > 0 && pane.clip.x === geometry.headerWidth,
      frozenY = geometry.frozenRows > 0 && pane.clip.y === geometry.headerHeight,
      matrix = multiplyDrawingAffine({ a: viewport.zoom, b: 0, c: 0, d: viewport.zoom,
        e: geometry.headerWidth - geometry.sheetOriginX * viewport.zoom - (frozenX ? 0 : viewport.scrollLeft),
        f: geometry.headerHeight - geometry.sheetOriginY * viewport.zoom - (frozenY ? 0 : viewport.scrollTop) }, frame.matrix),
      projected = { ...frame, matrix }, bounds = drawingAffineBounds(projected),
      rect = { x: bounds.left, y: bounds.top, width: bounds.width, height: bounds.height }, visible = intersectRect(rect, pane.clip)
    // Rotation handles can lie just outside the content's visible bounds.
    if (!includeOutsideFrame && (visible.width <= 0 || visible.height <= 0)) return []
    const positions = { nw: [0, 0], n: [frame.width / 2, 0], ne: [frame.width, 0], e: [frame.width, frame.height / 2],
      se: [frame.width, frame.height], s: [frame.width / 2, frame.height], sw: [0, frame.height], w: [0, frame.height / 2] }
    const handles = Object.fromEntries(Object.entries(positions).map(([key, point]) => [key, drawingAffinePoint(matrix, point[0]!, point[1]!)])) as Record<SheetDrawingHandle, { x: number; y: number }>
    const center = drawingAffinePoint(matrix, frame.width / 2, frame.height / 2), top = handles.n,
      length = Math.hypot(top.x - center.x, top.y - center.y)
    handles.rotate = { x: top.x + (top.x - center.x) / length * 24, y: top.y + (top.y - center.y) / length * 24 }
    return [{ frame: projected, bounds: rect, clip: pane.clip, frozenX, frozenY, handles, sheetOriginX: geometry.sheetOriginX, sheetOriginY: geometry.sheetOriginY }]
  })
}
export function sheetDrawingWorldPoint(viewport: GridViewport, position: { x: number; y: number }, pane: Pick<SheetDrawingPaneLayout, 'frozenX' | 'frozenY' | 'sheetOriginX' | 'sheetOriginY'>): { x: number; y: number } {
  const headers = gridViewportHeaders(viewport)
  return { x: (pane.sheetOriginX ?? 0) + (position.x - headers.width + (pane.frozenX ? 0 : viewport.scrollLeft)) / viewport.zoom,
    y: (pane.sheetOriginY ?? 0) + (position.y - headers.height + (pane.frozenY ? 0 : viewport.scrollTop)) / viewport.zoom }
}
export function sheetDrawingGeometryRange(geometry: SpreadsheetGeometry, frame: SheetDrawingAffineGeometry): CellRange {
  const bounds = drawingAffineBounds(frame)
  const locate = (axis: SpreadsheetGeometry['rows'], coordinate: number) => Math.max(0, Math.min(axis.count - 1, axis.locate(Math.max(0, coordinate))))
  const interior = (end: number, start: number) => end > start ? Math.max(start, end - Math.max(1e-7, Math.abs(end) * Number.EPSILON)) : start
  return { startRow: locate(geometry.rows, bounds.top), endRow: locate(geometry.rows, interior(bounds.top + bounds.height, bounds.top)),
    startCol: locate(geometry.columns, bounds.left), endCol: locate(geometry.columns, interior(bounds.left + bounds.width, bounds.left)) }
}
export function sheetDrawingHandleCursor(handle?: SheetDrawingHandle): string {
  return !handle || handle === 'rotate' ? 'move' : `${handle}-resize`
}

export function hitSheetDrawingFrame(layouts: readonly SheetDrawingPaneLayout[], position: { x: number; y: number }, controls = true): { layout: SheetDrawingPaneLayout; handle?: SheetDrawingHandle } | undefined {
  const inside = (clip: RenderRect) => position.x >= clip.x && position.y >= clip.y && position.x < clip.x + clip.width && position.y < clip.y + clip.height
  if (controls) for (const layout of [...layouts].reverse()) {
    if (!inside(layout.clip)) continue
    for (const handle of ['rotate', ...SHEET_DRAWING_HANDLES] as const) {
      const point = layout.handles[handle]
      if (Math.hypot(position.x - point.x, position.y - point.y) <= (handle === 'rotate' ? 7 : 6)) return { layout, handle }
    }
  }
  for (const layout of [...layouts].reverse()) if (inside(layout.clip) && drawingGeometryContains(layout.frame, position.x, position.y)) return { layout }
  return undefined
}
export function pickSheetDrawing(input: SheetDrawingSceneInput, geometry: SpreadsheetGeometry, viewport: GridViewport, position: { x: number; y: number },
  options: { editingGroupId?: string; visible?: (ref: SheetDrawingLeafRef, frame: SheetDrawingAffineGeometry) => boolean; hit?: (ref: SheetDrawingLeafRef, world: { x: number; y: number }) => boolean } = {}): { leaf: SheetDrawingLeafRef; target: SheetDrawingRef; layout: SheetDrawingPaneLayout } | undefined {
  const graph = drawingGraph(input)
  for (const leaf of drawingHitOrder(input)) {
    const object = graph.objects.get(drawingRefKey(leaf))
    if (!object || object.available === false || options.visible && !options.visible(leaf, object.geometry)) continue
    let visible = object.visible !== false && object.selectable !== false, parent = graph.parents.get(drawingRefKey(leaf))
    while (parent && visible) { const group = graph.groups.get(parent); visible = group?.visible !== false && group?.selectable !== false; parent = graph.parents.get(drawingRefKey({ kind: 'group', id: parent })) }
    if (!visible) continue
    // Connector paths can extend far outside the retained author frame. Let
    // the shared numeric-path callback own shape content hits in every pane.
    const customShapeHit = leaf.kind === 'shape' && options.hit,
      hit = customShapeHit ? sheetDrawingPaneLayouts(geometry, viewport, object.geometry, true).reverse().map(layout => ({ layout })).find(({ layout }) =>
        position.x >= layout.clip.x && position.y >= layout.clip.y && position.x < layout.clip.x + layout.clip.width && position.y < layout.clip.y + layout.clip.height
          && customShapeHit(leaf, sheetDrawingWorldPoint(viewport, position, layout))) : hitSheetDrawingFrame(sheetDrawingPaneLayouts(geometry, viewport, object.geometry), position, false)
    if (!hit) continue
    if (!customShapeHit && options.hit && !options.hit(leaf, sheetDrawingWorldPoint(viewport, position, hit.layout))) continue
    try { return { leaf, target: drawingPickTarget(input, leaf, options.editingGroupId), layout: hit.layout } }
    catch (error) {
      // A click outside the active group is handled by the caller when it leaves that editing context.
      if (options.editingGroupId) continue
      throw error
    }
  }
  return undefined
}
/** Resize in the retained local basis; rotation and nonuniform scaling never discard a prior shear. */
export function sheetDrawingGestureFrame(frame: SheetDrawingAffineGeometry, start: { x: number; y: number }, position: { x: number; y: number },
  handle?: SheetDrawingHandle, modifiers: { shiftKey?: boolean; altKey?: boolean;
    /** Minimum lengths in the retained frame's local CSS pixels, before its matrix. */
    minimumSize?: { width: number; height: number } } = {}): SheetDrawingAffineGeometry {
  if (!handle) {
    let dx = position.x - start.x, dy = position.y - start.y
    if (modifiers.shiftKey) { if (Math.abs(dx) >= Math.abs(dy)) dy = 0; else dx = 0 }
    return normalizeDrawingAffineGeometry({ ...frame, matrix: { ...frame.matrix, e: frame.matrix.e + dx, f: frame.matrix.f + dy } })
  }
  if (handle === 'rotate') {
    const center = drawingAffinePoint(frame.matrix, frame.width / 2, frame.height / 2)
    let angle = Math.atan2(position.y - center.y, position.x - center.x) - Math.atan2(start.y - center.y, start.x - center.x)
    if (modifiers.shiftKey) angle = Math.round(angle / (Math.PI / 12)) * Math.PI / 12
    const a = Math.cos(angle), b = Math.sin(angle), delta = { a, b, c: -b, d: a,
      e: center.x - a * center.x + b * center.y, f: center.y - b * center.x - a * center.y }
    return normalizeDrawingAffineGeometry({ ...frame, matrix: multiplyDrawingAffine(delta, frame.matrix) })
  }
  const inverse = invertDrawingAffine(frame.matrix), first = drawingAffinePoint(inverse, start.x, start.y), last = drawingAffinePoint(inverse, position.x, position.y),
    dx = last.x - first.x, dy = last.y - first.y, west = handle.includes('w'), east = handle.includes('e'), north = handle.includes('n'), south = handle.includes('s'),
    center = modifiers.altKey ? 2 : 1,
    minimumWidth = modifiers.minimumSize?.width ?? 0.01,
    minimumHeight = modifiers.minimumSize?.height ?? 0.01
  if (![minimumWidth, minimumHeight].every(value => Number.isFinite(value) && value > 0)) throw new RangeError('绘图最小局部尺寸无效。')
  let width = Math.max(minimumWidth, frame.width + (west ? -dx : east ? dx : 0) * center),
    height = Math.max(minimumHeight, frame.height + (north ? -dy : south ? dy : 0) * center)
  if (modifiers.shiftKey) {
    const ratio = frame.width / frame.height
    if (!north && !south || (east || west) && Math.abs(width / frame.width - 1) >= Math.abs(height / frame.height - 1)) height = width / ratio
    else width = height * ratio
    if (modifiers.minimumSize) {
      // Clamp the limiting axis directly. Rescaling by minimum / size can
      // round back below the minimum and invalidate the submitted frame.
      if (width < minimumWidth) {
        width = minimumWidth
        height = Math.max(minimumHeight, width / ratio)
      } else if (height < minimumHeight) {
        height = minimumHeight
        width = Math.max(minimumWidth, height * ratio)
      }
    }
  }
  const x = modifiers.altKey ? (frame.width - width) / 2 : west ? frame.width - width : 0,
    y = modifiers.altKey ? (frame.height - height) / 2 : north ? frame.height - height : 0
  // Keep the same bounded local size for large selections; put the size ratio into the matrix.
  const localWidth = Math.min(100_000, width), localHeight = Math.min(100_000, height),
    local = { a: width / localWidth, b: 0, c: 0, d: height / localHeight, e: x, f: y }
  return normalizeDrawingAffineGeometry({ width: localWidth, height: localHeight, matrix: multiplyDrawingAffine(frame.matrix, local) })
}
