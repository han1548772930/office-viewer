import type { CellRange, SpreadsheetSheet } from '../../domain/model.ts'
import { sheetRangeContainsCell, sheetRangesIntersect, subtractSheetCommandRange } from '../sheet-workbench/sheet-range-command.ts'

export interface WorkbookRevisionMove {
  sourceNativeSheetId: number
  sourceAddress: string
  source: CellRange
  destination: CellRange
  locationsCurrent: boolean
}

export interface WorkbookRevisionMoveTargets {
  sourceSheetId: string
  source: CellRange
  destinationSheetId: string
  destination: CellRange
}

export function workbookReviewMoveRange(range: CellRange): boolean {
  return Number.isSafeInteger(range?.startRow) && Number.isSafeInteger(range?.endRow)
    && Number.isSafeInteger(range?.startCol) && Number.isSafeInteger(range?.endCol)
    && range.startRow >= 0 && range.startRow <= range.endRow && range.endRow < 1_048_576
    && range.startCol >= 0 && range.startCol <= range.endCol && range.endCol < 16_384
}

/** Only the original move's target may contain cells that travel back. */
export function workbookRevisionMoveCanReturn(sourceSheet: SpreadsheetSheet, move: WorkbookRevisionMoveTargets): boolean {
  const { source, destination } = move
  const height = source.endRow - source.startRow + 1, width = source.endCol - source.startCol + 1
  if (height !== destination.endRow - destination.startRow + 1 || width !== destination.endCol - destination.startCol + 1
    || height * width > 250_000) return false
  const cleared = move.sourceSheetId === move.destinationSheetId ? subtractSheetCommandRange(source, destination) : [source]
  if (!cleared.length) return false
  const contains = (row: number, column: number) => cleared.some(range => sheetRangeContainsCell(range, row, column))
  return !Object.values(sourceSheet.cells).some(cell => contains(cell.row, cell.col)
    && (cell.value !== null && cell.value !== undefined || cell.formula || cell.image || cell.richText?.length
      || Object.keys(cell.authoredStyle ?? {}).length || cell.hyperlink))
    && !sourceSheet.cellNotes?.some(note => contains(note.row, note.col))
    && !sourceSheet.cellThreads?.some(thread => contains(thread.row, thread.col))
    && !sourceSheet.mergedRanges.some(merge => cleared.some(range => sheetRangesIntersect(range, merge)))
}
