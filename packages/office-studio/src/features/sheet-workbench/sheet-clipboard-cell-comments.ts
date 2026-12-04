import type { CellRange, SpreadsheetSheet } from '../../domain/model.ts'
import { normalizeSheetCellNotes, rebaseSheetCellNote, SHEET_CELL_NOTE_LIMIT, type SheetCellNote } from '../../domain/sheet-cell-notes.ts'
import { assertNativeSheetOperation } from '../sheet-protection/sheet-native-capabilities.ts'
import type { SheetClipboardTargetGeometry } from './sheet-clipboard-target.ts'
import type { SheetClipboardSnapshot } from './sheet-clipboard-types.ts'
import { sheetRangeContainsCell } from './sheet-range-command.ts'

/** ONLYOFFICE 9.4 cell/sdk-all.js: the native paste properties keep comments
 * independent from values and formatting, including xlPasteComments. */
export function removeSheetClipboardCellComments(sheet: SpreadsheetSheet, range: CellRange): void {
  const notes = sheet.cellNotes?.filter(note => !sheetRangeContainsCell(range, note.row, note.col))
  if (notes && notes.length !== sheet.cellNotes?.length) {
    assertNativeSheetOperation(sheet, 'objects')
    sheet.cellNotes = notes
  }
}

export function pasteSheetClipboardCellComments(sheet: SpreadsheetSheet, snapshot: SheetClipboardSnapshot,
  geometry: SheetClipboardTargetGeometry): void {
  if (!snapshot.cellNotes?.length) return
  assertNativeSheetOperation(sheet, 'objects')
  const rowOffsets = new Map(snapshot.rows.map((row, index) => [row, index]))
  const colOffsets = new Map(snapshot.columns.map((col, index) => [col, index]))
  const byCell = new Map<string, SheetCellNote>((sheet.cellNotes ?? []).map(note => [`${note.row}:${note.col}`, note]))
  for (let row = 0; row < geometry.rows.length; row += snapshot.rows.length) {
    for (let col = 0; col < geometry.columns.length; col += snapshot.columns.length) {
      for (const note of snapshot.cellNotes) {
        const targetRow = geometry.rows[row + rowOffsets.get(note.row)!], targetCol = geometry.columns[col + colOffsets.get(note.col)!]
        if (targetRow === undefined || targetCol === undefined) continue
        byCell.set(`${targetRow}:${targetCol}`, rebaseSheetCellNote(note, targetRow, targetCol))
        if (byCell.size > SHEET_CELL_NOTE_LIMIT) throw new RangeError('粘贴后的单元格批注数量超出上限。')
      }
    }
  }
  sheet.cellNotes = normalizeSheetCellNotes([...byCell.values()])
}
