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
