import { SheetAxes, type SheetAxis } from '../../domain/sheet-axis-structure.ts'
import type { DrawCommand } from '../contracts'
import type { GridViewport, SpreadsheetGeometry } from './layout'
import type { SheetFreezeView } from '../../domain/sheet-freeze'
import { interactionTint } from '../interaction-colors'

export type SheetInteractionAxis = SheetAxis
export interface SheetAxisResizeGesture {
  axis: SheetInteractionAxis; index: number; size: number; origin: number; start: number; boundary: number
}
export interface SheetFreezeDragTarget { axis: SheetInteractionAxis; position: number; freeze: SheetFreezeView }
export interface SheetFreezeGuideTheme { normal: string; hover: string; active: string }
export interface SheetAxisResizeTheme { guide: string; handle: string }

/** Fixed header resize controller changes the model only on pointerup. */
export function sheetAxisResizePreview(gesture: SheetAxisResizeGesture, viewport: GridViewport, coordinate: number) {
  const delta = (coordinate - gesture.origin) / viewport.zoom
  const end = gesture.axis === SheetAxes.Row ? viewport.height : viewport.width
  const size = Math.max(0, Math.min(gesture.size + delta, (end - 10 - gesture.start) / viewport.zoom))
  const moved = Math.abs(coordinate - gesture.origin) >= 2
  return { size: moved ? size : gesture.size, position: moved ? gesture.start + size * viewport.zoom : gesture.boundary, moved }
}

export function sheetAxisResizeCommands(geometry: SpreadsheetGeometry, viewport: GridViewport,
  theme: SheetAxisResizeTheme, hover: { axis: SheetInteractionAxis; index: number } | undefined,
  gesture?: SheetAxisResizeGesture, coordinate?: number): DrawCommand[] {
  const target = gesture ?? hover
  if (!target || geometry.page) return []
  const rect = geometry.cellRect(target.axis === SheetAxes.Row ? target.index : 0, target.axis === SheetAxes.Column ? target.index : 0, viewport, false)
  const preview = gesture && coordinate !== undefined ? sheetAxisResizePreview(gesture, viewport, coordinate) : undefined
  const boundary = preview?.moved ? preview.position : target.axis === SheetAxes.Row ? rect.y + rect.height : rect.x + rect.width
  const result: DrawCommand[] = []
  if (gesture) result.push(target.axis === SheetAxes.Row
    ? { kind: 'rect', x: 0, y: boundary - 2, width: viewport.width, height: 4, fill: theme.guide }
    : { kind: 'rect', x: boundary - 2, y: 0, width: 4, height: viewport.height, fill: theme.guide })
  const clip = target.axis === SheetAxes.Row
    ? { x: geometry.rowOutlineGutterWidth, y: geometry.headerHeight, width: geometry.headerWidth - geometry.rowOutlineGutterWidth, height: Math.max(0, viewport.height - geometry.headerHeight) }
    : { x: geometry.headerWidth, y: geometry.columnOutlineGutterHeight, width: Math.max(0, viewport.width - geometry.headerWidth), height: geometry.headerHeight - geometry.columnOutlineGutterHeight }
  for (const offset of [-4, 4]) result.push(target.axis === SheetAxes.Row
    ? { kind: 'line', x1: geometry.rowOutlineGutterWidth + 3, y1: boundary + offset, x2: geometry.headerWidth - 3, y2: boundary + offset,
      width: 4, color: theme.handle, lineCap: 'round', clip }
    : { kind: 'line', x1: boundary + offset, y1: geometry.columnOutlineGutterHeight + 3, x2: boundary + offset, y2: geometry.headerHeight - 3,
      width: 4, color: theme.handle, lineCap: 'round', clip })
  return result
}

function freezeBand(geometry: SpreadsheetGeometry, viewport: GridViewport, axis: SheetInteractionAxis) {
  const rows = axis === SheetAxes.Row
  const frozen = rows ? geometry.frozenRows > geometry.frozenFirstRow : geometry.frozenColumns > geometry.frozenFirstColumn
  const size = 2 * Math.min(1, viewport.zoom) * (frozen ? 1 : 1.5)
  const end = rows ? geometry.headerHeight + geometry.frozenHeight * viewport.zoom : geometry.headerWidth + geometry.frozenWidth * viewport.zoom
  return { frozen, size, end }
}

export function hitSheetFreezeGuide(geometry: SpreadsheetGeometry, viewport: GridViewport, point: { x: number; y: number }): SheetInteractionAxis | undefined {
  if (geometry.page || point.x < geometry.rowOutlineGutterWidth || point.y < geometry.columnOutlineGutterHeight
    || point.x >= viewport.width || point.y >= viewport.height) return
  for (const axis of ['row', 'column'] as const) {
    const { size, end } = freezeBand(geometry, viewport, axis)
    const coordinate = axis === SheetAxes.Row ? point.y : point.x
    if (coordinate >= end - size && coordinate <= end) return axis
  }
}

export function sheetFreezeGuideCommands(geometry: SpreadsheetGeometry, viewport: GridViewport, theme: SheetFreezeGuideTheme,
  hover?: SheetInteractionAxis, drag?: SheetFreezeDragTarget): DrawCommand[] {
  if (geometry.page) return []
  const result: DrawCommand[] = []
  for (const axis of ['row', 'column'] as const) {
    const band = freezeBand(geometry, viewport, axis), frozen = band.frozen
    const active = drag?.axis === axis
    const size = active ? 2 : band.size
    const position = active ? drag.position : band.end
    const start = position - size * (active ? .5 : 1)
    const header = active ? theme.active : hover === axis ? theme.hover : theme.normal
    const main = active || frozen ? theme.normal : interactionTint(theme.normal, .01)
    if (axis === SheetAxes.Row) result.push({ kind: 'rect', x: 0, y: start, width: geometry.headerWidth, height: size, fill: header },
      { kind: 'rect', x: geometry.headerWidth, y: start, width: Math.max(0, viewport.width - geometry.headerWidth), height: size, fill: main })
    else result.push({ kind: 'rect', x: start, y: 0, width: size, height: geometry.headerHeight, fill: header },
      { kind: 'rect', x: start, y: geometry.headerHeight, width: size, height: Math.max(0, viewport.height - geometry.headerHeight), fill: main })
  }
  return result
}

/** The frozen pane keeps its previous origin. A drag into the main pane uses
 * the visible scroll origin, independently for each axis. */
export function sheetFreezeDragTarget(geometry: SpreadsheetGeometry, viewport: GridViewport, axis: SheetInteractionAxis,
  point: { x: number; y: number }): SheetFreezeDragTarget {
  const rows = axis === SheetAxes.Row, index = rows ? geometry.rows : geometry.columns,
    header = rows ? geometry.headerHeight : geometry.headerWidth, extent = rows ? viewport.height : viewport.width,
    frozenExtent = (rows ? geometry.frozenHeight : geometry.frozenWidth) * viewport.zoom,
    frozenFirst = rows ? geometry.frozenFirstRow : geometry.frozenFirstColumn,
    origin = rows ? geometry.sheetOriginY : geometry.sheetOriginX, scroll = rows ? viewport.scrollTop : viewport.scrollLeft,
    coordinate = Math.max(header, Math.min(extent - 1, rows ? point.y : point.x)), inFrozen = coordinate < header + frozenExtent,
    logical = origin + (coordinate - header + (inFrozen ? 0 : scroll)) / viewport.zoom
  let boundary = index.locate(logical)
  if (Math.abs(index.offset(boundary + 1) - logical) < Math.abs(logical - index.offset(boundary))) boundary++
  const viewStart = origin + scroll / viewport.zoom
  const first = inFrozen || scroll <= 0 ? frozenFirst : Math.max(frozenFirst, index.locate(viewStart))
  // locate() saturates at count - 1 past the data. That slot may belong to a
  // trailing hidden run, leaving no visible cell in the scrolling pane.
  const endIndex = index.locate(viewStart + Math.max(0, extent - header) / viewport.zoom)
  const last = index.nextVisible(endIndex, -1) ?? 0
  boundary = Math.min(last, Math.max(0, boundary))
  const count = coordinate <= header || boundary <= first || index.offset(boundary) <= index.offset(first)
    ? 0 : boundary - first
  const freeze: SheetFreezeView = { rows: geometry.frozenRows - geometry.frozenFirstRow,
    columns: geometry.frozenColumns - geometry.frozenFirstColumn, firstRow: geometry.frozenFirstRow, firstColumn: geometry.frozenFirstColumn }
  if (rows) { freeze.rows = count; freeze.firstRow = count ? first : 0 }
  else { freeze.columns = count; freeze.firstColumn = count ? first : 0 }
  const position = count ? header + (index.offset(boundary) - origin) * viewport.zoom - (inFrozen ? 0 : scroll) : header
  return { axis, position, freeze }
}
