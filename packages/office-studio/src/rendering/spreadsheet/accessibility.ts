import { cellAddress, parseAddress, type GridRange, type SpreadsheetGeometry, type SpreadsheetRenderSheet } from './layout.ts'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../../features/sheet-protection/range-protection.ts'
import type { CellRange } from '../../domain/model.ts'

export interface AccessibleSheetCell {
  key: string
  row: number
  column: number
  rowSpan: number
  columnSpan: number
  readable: boolean
}

/** A bounded semantic mirror of the real primary cell, not another grid/model.
 * Read permission covers the entire merged cell before any value is obtained. */
export function accessibleSheetCell(sheet: SpreadsheetRenderSheet, geometry: Pick<SpreadsheetGeometry, 'mergeAt'>,
  key: string, userId: string): AccessibleSheetCell | undefined {
  if (sheet.chartSheet) return
  const position = parseAddress(key)
  if (!position || position.row >= sheet.rowCount || position.column >= sheet.columnCount) return
  const merge = geometry.mergeAt(position.row, position.column)
  const range: CellRange = merge ? { startRow: merge.startRow, endRow: merge.endRow, startCol: merge.startColumn, endCol: merge.endColumn }
    : { startRow: position.row, endRow: position.row, startCol: position.column, endCol: position.column }
  return { key: cellAddress(range.startRow, range.startCol), row: range.startRow, column: range.startCol,
    rowSpan: range.endRow - range.startRow + 1, columnSpan: range.endCol - range.startCol + 1,
    readable: canViewWorksheetProtection(sheet, userId) && canViewProtectedRanges(sheet, [range], userId) }
}

/** Selection speech describes ranges, never enumerates their cells. Keep the
 * full selection in the authoritative selection store; cap only spoken detail. */
export function accessibleSheetRanges(ranges: readonly GridRange[] | undefined, keys: readonly string[] = []): { addresses: string[]; omitted: number } {
  const addresses = ranges ? ranges.slice(0, 8).map(range => {
    const start = cellAddress(range.startRow, range.startColumn), end = cellAddress(range.endRow, range.endColumn)
    return start === end ? start : `${start}:${end}`
  }) : keys.slice(0, 8)
  return { addresses, omitted: Math.max(0, (ranges?.length ?? keys.length) - addresses.length) }
}
