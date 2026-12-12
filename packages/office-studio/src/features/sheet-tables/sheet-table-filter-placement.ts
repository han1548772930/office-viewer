import type { SpreadsheetGeometry, GridViewport } from '../../rendering/spreadsheet/layout.ts'
import { intersectRect } from '../../rendering/geometry.ts'

export interface SheetTableFilterAnchor { right: number; top: number; bottom: number }

/** CanvasPopup expands the cell in X. RectPopup's horizontal branch pushes it inside the portal. */
export function placeSheetTableFilter(anchor: SheetTableFilterAnchor, viewport: { width: number; height: number }, contentHeight: number) {
  const gap = 8
  const width = Math.min(400, Math.max(0, viewport.width - gap * 2))
  const maxHeight = Math.max(0, viewport.height - gap * 2)
  const height = Math.min(contentHeight, maxHeight)
  const y = anchor.top + height > viewport.height ? anchor.bottom - height : anchor.top
  return { width, maxHeight, left: Math.max(gap, Math.min(anchor.right + 5, viewport.width - width - gap)),
    top: Math.max(gap, Math.min(y, viewport.height - height - gap)) }
}


/** The popup follows the header cell even when the right-aligned trigger is clipped. */
export function sheetTableHeaderAnchor(geometry: SpreadsheetGeometry, viewport: GridViewport, row: number, column: number,
  origin: { left: number; top: number }): SheetTableFilterAnchor | undefined {
  const pane = geometry.panes(viewport).find(item => item.rows.includes(row) && item.columns.includes(column))
  if (!pane) return
  const cell = geometry.cellRect(row, column, viewport, false)
  const visible = intersectRect(cell, pane.clip)
  if (visible.width <= 0 || visible.height <= 0) return
  return { right: origin.left + cell.x + cell.width, top: origin.top + cell.y, bottom: origin.top + cell.y + cell.height }
}
