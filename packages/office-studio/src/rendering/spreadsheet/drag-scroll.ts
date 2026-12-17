import { SheetAxes, type SheetAxis } from '../../domain/sheet-axis-structure.ts'
import type { SpreadsheetGeometry, GridViewport } from './layout.ts'

export const SHEET_DRAG_SCROLL_PADDING = { top: 0, bottom: 15, left: 0, right: 60 } as const
interface SheetDragScrollPane { frozenX: boolean; frozenY: boolean }
export interface SheetDragScrollState { origin: SheetDragScrollPane; current: SheetDragScrollPane }
export interface SheetDragScrollOptions {
  mode: 'selection' | 'header-selection' | 'header-move' | 'fill'
  axis?: SheetAxis
}
function mainPane(geometry: SpreadsheetGeometry, viewport: GridViewport) {
  const left = Math.min(viewport.width, geometry.headerWidth + Math.max(0, geometry.frozenWidth * viewport.zoom)),
    top = Math.min(viewport.height, geometry.headerHeight + Math.max(0, geometry.frozenHeight * viewport.zoom))
  return { left, top, width: Math.max(0, viewport.width - left), height: Math.max(0, viewport.height - top) }
}
function pointerPane(geometry: SpreadsheetGeometry, viewport: GridViewport, pointer: { x: number; y: number }): SheetDragScrollPane {
  const pane = mainPane(geometry, viewport)
  return { frozenX: geometry.frozenColumns > geometry.frozenFirstColumn && pointer.x < pane.left,
    frozenY: geometry.frozenRows > geometry.frozenFirstRow && pointer.y < pane.top }
}
export function createSheetDragScrollState(geometry: SpreadsheetGeometry, viewport: GridViewport, pointer: { x: number; y: number }): SheetDragScrollState {
  const pane = pointerPane(geometry, viewport, pointer)
  return { origin: pane, current: pane }
}
/** Fixed ScrollTimer measures CSS distance past the main viewport thresholds
 * per frame. Frozen panes suppress their own axes; fill/header selection reset
 * the scrolling axis when they first leave a frozen pane. */
export function stepSheetDragScroll(geometry: SpreadsheetGeometry, viewport: GridViewport, pointer: { x: number; y: number },
  state: SheetDragScrollState, options: SheetDragScrollOptions) {
  const idle = { dx: 0, dy: 0, resetLeft: false, resetTop: false, state }
  if (geometry.page || ![viewport.width, viewport.height, viewport.zoom, pointer.x, pointer.y].every(Number.isFinite)
    || viewport.zoom <= 0 || viewport.width <= geometry.headerWidth || viewport.height <= geometry.headerHeight) return idle
  const pane = mainPane(geometry, viewport), current = pointerPane(geometry, viewport, pointer),
    xEnabled = options.axis !== SheetAxes.Row && pane.width > 0 && (options.mode === 'header-move' || !(state.origin.frozenX && current.frozenX)),
    yEnabled = options.axis !== SheetAxes.Column && pane.height > 0 && (options.mode === 'header-move' || !(state.origin.frozenY && current.frozenY)),
    resetOnCrossing = options.mode === 'fill' || options.mode === 'header-selection'
  const delta = (value: number, start: number, size: number, leading: number, trailing: number) => value < start + leading ? value - start - leading
    : value > start + size - trailing ? value - start - size + trailing : 0
  return {
    dx: xEnabled ? delta(pointer.x, pane.left, pane.width, SHEET_DRAG_SCROLL_PADDING.left, SHEET_DRAG_SCROLL_PADDING.right) : 0,
    dy: yEnabled ? delta(pointer.y, pane.top, pane.height, SHEET_DRAG_SCROLL_PADDING.top, SHEET_DRAG_SCROLL_PADDING.bottom) : 0,
    resetLeft: resetOnCrossing && xEnabled && state.current.frozenX && !current.frozenX,
    resetTop: resetOnCrossing && yEnabled && state.current.frozenY && !current.frozenY,
    state: { origin: state.origin, current },
  }
}
