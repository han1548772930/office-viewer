import type { RenderRect } from '../contracts'
import { intersectRect } from '../geometry.ts'
import { parseAddress, type GridRange, type GridViewport, type SpreadsheetGeometry } from './layout.ts'
import { SHEET_SELECTION_HANDLE_SIZE, SHEET_SELECTION_STROKE_WIDTH } from './selection.ts'

export interface CellEditorLayout {
  rect: RenderRect
  fillHandle: RenderRect
  fillHandleClip: RenderRect
  clip: RenderRect
  clipPath: string
  fillHandleClipPath: string
}

export interface CellEditorLayoutOptions { contentHeight?: number }

/** Keep the input bridge at the cell's coordinates, clipped to its frozen pane. */
export function createCellEditorLayout(geometry: SpreadsheetGeometry, address: string, viewport: GridViewport, options: CellEditorLayoutOptions = {}): CellEditorLayout | undefined {
  const point = parseAddress(address)
  if (!point || point.row >= geometry.rows.count || point.column >= geometry.columns.count) return undefined
  const merge = geometry.mergeAt(point.row, point.column)
  const row = merge?.startRow ?? point.row, column = merge?.startColumn ?? point.column
  if (point.row < geometry.frozenFirstRow || point.column < geometry.frozenFirstColumn) return undefined
  const cellRect = geometry.cellRect(row, column, viewport)
  const frozenRight = Math.min(viewport.width, geometry.headerWidth + geometry.frozenWidth * viewport.zoom)
  const frozenBottom = Math.min(viewport.height, geometry.headerHeight + geometry.frozenHeight * viewport.zoom)
  const x = column < geometry.frozenColumns ? geometry.headerWidth : frozenRight
  const y = row < geometry.frozenRows ? geometry.headerHeight : frozenBottom
  const right = column < geometry.frozenColumns ? frozenRight : viewport.width
  const bottom = row < geometry.frozenRows ? frozenBottom : viewport.height
  const pane = { x, y, width: Math.max(0, right - x), height: Math.max(0, bottom - y) }
  const halfStroke = SHEET_SELECTION_STROKE_WIDTH / 2
  const contentHeight = Number.isFinite(options.contentHeight) ? Math.max(cellRect.height, options.contentHeight!) : cellRect.height
  const height = Math.max(cellRect.height + SHEET_SELECTION_STROKE_WIDTH,
    Math.min(contentHeight + SHEET_SELECTION_STROKE_WIDTH, bottom - cellRect.y + halfStroke))
  const rect = {
    x: cellRect.x - halfStroke,
    y: cellRect.y - halfStroke,
    width: cellRect.width + SHEET_SELECTION_STROKE_WIDTH,
    height,
  }
  const clip = intersectRect(rect, pane)
  const handleSize = SHEET_SELECTION_HANDLE_SIZE
  const fillHandle = {
    x: cellRect.x + cellRect.width - handleSize / 2,
    y: cellRect.y + cellRect.height - handleSize / 2,
    width: handleSize,
    height: handleSize,
  }
  const fillHandleClip = intersectRect(fillHandle, pane)
  return {
    rect,
    fillHandle,
    fillHandleClip,
    clip,
    clipPath: clipPathFor(rect, clip),
    fillHandleClipPath: clipPathFor(fillHandle, fillHandleClip),
  }
}

/** Hit only the visible editor handle, including the part lying over the input bridge. */
export function hitCellEditorFillHandle(
  geometry: SpreadsheetGeometry,
  address: string,
  viewport: GridViewport,
  x: number,
  y: number,
): GridRange | undefined {
  const layout = createCellEditorLayout(geometry, address, viewport)
  const clip = layout?.fillHandleClip
  if (!clip || clip.width <= 0 || clip.height <= 0 || !Number.isFinite(x) || !Number.isFinite(y)
    || x < clip.x || x >= clip.x + clip.width || y < clip.y || y >= clip.y + clip.height) return undefined
  const cell = parseAddress(address)
  if (!cell) return undefined
  return geometry.mergeAt(cell.row, cell.column)
    ?? { startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column }
}

function clipPathFor(rect: RenderRect, visible: RenderRect): string {
  if (visible.width <= 0 || visible.height <= 0) return 'inset(50%)'
  return `inset(${Math.max(0, visible.y - rect.y)}px ${Math.max(0, rect.x + rect.width - visible.x - visible.width)}px ${Math.max(0, rect.y + rect.height - visible.y - visible.height)}px ${Math.max(0, visible.x - rect.x)}px)`
}
