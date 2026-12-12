import type { GridRange, GridViewport, SpreadsheetGeometry } from './layout.ts'
import { cellAddress, parseAddress } from './layout.ts'
import { sheetValidationCellVisibleRect } from './validation-cell-layout.ts'

/** Only a single normal cell or the exact merge may persist a selection preview. */
export function sheetNoteSelectionKey(geometry: SpreadsheetGeometry, key: string, selection?: GridRange): string | undefined {
  const cell = parseAddress(key)
  if (!cell || (selection?.rangeType ?? 0) !== 0) return
  const merge = geometry.mergeAt(cell.row, cell.column)
  if (selection) {
    if (cell.row < selection.startRow || cell.row > selection.endRow || cell.column < selection.startColumn || cell.column > selection.endColumn) return
    if (selection.startRow !== selection.endRow || selection.startColumn !== selection.endColumn) {
      if (!merge || selection.startRow !== merge.startRow || selection.startColumn !== merge.startColumn
        || selection.endRow !== merge.endRow || selection.endColumn !== merge.endColumn) return
    }
  }
  return cellAddress(merge?.startRow ?? cell.row, merge?.startColumn ?? cell.column)
}

/** The popup uses CSS pixels. Only its anchor follows sheet zoom and frozen pane clipping. */
export function sheetNotePreviewRect(geometry: SpreadsheetGeometry, viewport: GridViewport, key: string) {
  const gap = 8, width = 160, height = 72
  if (viewport.width < width + 2 * gap || viewport.height < height + 2 * gap) return
  const anchor = sheetValidationCellVisibleRect(geometry, viewport, key)
  if (!anchor) return
  const y = anchor.y + height > viewport.height ? anchor.y + anchor.height - height : anchor.y
  return { x: Math.max(gap, Math.min(anchor.x + anchor.width, viewport.width - width - gap)),
    y: Math.max(gap, Math.min(y, viewport.height - height - gap)), width, height }
}
