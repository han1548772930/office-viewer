import type { SpreadsheetSheet } from '../../domain/model.ts'
import { normalizeSheetCellNotes, rebaseSheetCellNote, SHEET_CELL_NOTE_LIMIT, type SheetCellNote } from '../../domain/sheet-cell-notes.ts'
import { copySheetCellThread, normalizeSheetCellThreads, measureSheetCellThread, SHEET_CELL_THREAD_MESSAGE_LIMIT,
  SHEET_CELL_THREAD_BYTE_LIMIT, type SheetCellThread } from '../../domain/sheet-cell-threads.ts'
import { assertNativeSheetOperation } from '../sheet-protection/sheet-native-capabilities.ts'
import type { SheetClipboardTargetGeometry } from './sheet-clipboard-target.ts'
import type { SheetClipboardSnapshot } from './sheet-clipboard-types.ts'

/** ONLYOFFICE 9.4 cell/sdk-all.js: comments travel independently of the value
 * and formatting (including xlPasteComments). Only full cut/paste moves IDs. */
export function pasteSheetClipboardCellComments(sheet: SpreadsheetSheet, snapshot: SheetClipboardSnapshot,
  geometry: SheetClipboardTargetGeometry, moving = false): void {
  if (!snapshot.cellNotes?.length && !snapshot.cellThreads?.length) return
  assertNativeSheetOperation(sheet, 'objects')
  const rowOffsets = new Map(snapshot.rows.map((row, index) => [row, index]))
  const colOffsets = new Map(snapshot.columns.map((col, index) => [col, index]))
  const notes = new Map<string, SheetCellNote>((sheet.cellNotes ?? []).map(item => [`${item.row}:${item.col}`, item]))
  const threads = new Map<string, SheetCellThread>((sheet.cellThreads ?? []).map(item => [`${item.row}:${item.col}`, item]))
  const inputThreads = snapshot.cellThreads ? normalizeSheetCellThreads(snapshot.cellThreads) : []
  const threadSizes = inputThreads.map(thread => measureSheetCellThread(thread))
  let bytes = 0, messages = 0
  const destination = (item: { row: number; col: number }, row: number, col: number) => ({
    targetRow: geometry.rows[row + rowOffsets.get(item.row)!], targetCol: geometry.columns[col + colOffsets.get(item.col)!],
  })
  for (let row = 0; row < geometry.rows.length; row += snapshot.rows.length) {
    for (let col = 0; col < geometry.columns.length; col += snapshot.columns.length) {
      for (const note of snapshot.cellNotes ?? []) {
        const { targetRow, targetCol } = destination(note, row, col)
        if (targetRow === undefined || targetCol === undefined) continue
        const key = `${targetRow}:${targetCol}`
        threads.delete(key)
        notes.set(key, rebaseSheetCellNote(note, targetRow, targetCol))
        if (notes.size > SHEET_CELL_NOTE_LIMIT) throw new RangeError('粘贴后的单元格批注数量超出上限。')
      }
      for (const [index, thread] of inputThreads.entries()) {
        const { targetRow, targetCol } = destination(thread, row, col)
        if (targetRow === undefined || targetCol === undefined) continue
        messages += threadSizes[index]!.messages; bytes += threadSizes[index]!.bytes
        if (messages > SHEET_CELL_THREAD_MESSAGE_LIMIT || bytes > SHEET_CELL_THREAD_BYTE_LIMIT) throw new RangeError('粘贴后的单元格评论内容超出上限。')
        const key = `${targetRow}:${targetCol}`
        notes.delete(key)
        threads.set(key, moving ? { ...thread, row: targetRow, col: targetCol } : copySheetCellThread(thread, targetRow, targetCol))
      }
    }
  }
  if (notes.size || sheet.cellNotes) sheet.cellNotes = normalizeSheetCellNotes([...notes.values()])
  if (threads.size || sheet.cellThreads) sheet.cellThreads = [...threads.values()]
}
