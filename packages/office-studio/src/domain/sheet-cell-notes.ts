/** File-owned worksheet note. Modern threaded comments and server discussions are separate. */
export interface SheetCellNote {
  row: number
  col: number
  author: string
  text: string
  visible: boolean
  /** Native VML rectangle: col, dx, row, dy, col, dx, row, dy. */
  anchor?: [number, number, number, number, number, number, number, number]
  /** Unchanged run markup, checked against text by the native writer. */
  nativeText?: string
}

export const SHEET_CELL_NOTE_LIMIT = 100_000
export const SHEET_CELL_NOTE_BYTES = 64 * 1024 * 1024
export const SHEET_CELL_NOTE_TEXT_LIMIT = 32_767
const MAX_ROWS = 1_048_576, MAX_COLUMNS = 16_384

export function validSheetNoteCell(row: unknown, col: unknown): boolean {
  return typeof row === 'number' && Number.isInteger(row) && row >= 0 && row < MAX_ROWS
    && typeof col === 'number' && Number.isInteger(col) && col >= 0 && col < MAX_COLUMNS
}

export function validSheetNoteAnchor(value: unknown): value is NonNullable<SheetCellNote['anchor']> {
  return Array.isArray(value) && value.length === 8
    && Array.from(value).every(part => Number.isSafeInteger(part) && part >= 0 && part <= 0xffff_ffff)
    && validSheetNoteCell(value[2], value[0]) && validSheetNoteCell(value[6], value[4])
    && (value[0] < value[4] || value[0] === value[4] && value[1] < value[5])
    && (value[2] < value[6] || value[2] === value[6] && value[3] < value[7])
}

export function normalizeSheetCellNotes(value: unknown): SheetCellNote[] {
  if (!Array.isArray(value) || value.length > SHEET_CELL_NOTE_LIMIT) throw new TypeError('工作表批注列表无效或超出上限。')
  const result: SheetCellNote[] = [], occupied = new Set<number>()
  let units = 0
  for (const item of value) {
    if (!item || typeof item !== 'object' || !validSheetNoteCell(item.row, item.col)
      || typeof item.author !== 'string' || typeof item.text !== 'string'
      || item.visible !== undefined && typeof item.visible !== 'boolean'
      || item.nativeText !== undefined && typeof item.nativeText !== 'string'
      || item.anchor !== undefined && !validSheetNoteAnchor(item.anchor)) throw new TypeError('工作表批注包含无效的单元格或批注内容。')
    const note = item as SheetCellNote, key = note.row * MAX_COLUMNS + note.col
    if (occupied.has(key)) throw new RangeError('一个单元格只能包含一条旧式批注。')
    occupied.add(key)
    units += note.author.length + note.text.length + (note.nativeText?.length ?? 0)
    if (units > SHEET_CELL_NOTE_BYTES) throw new RangeError('工作表批注超出内容上限。')
    result.push({ row: note.row, col: note.col, author: note.author, text: note.text, visible: note.visible === true,
      ...(note.anchor ? { anchor: [...note.anchor] } : {}), ...(note.nativeText !== undefined ? { nativeText: note.nativeText } : {}) })
  }
  return result.sort((a, b) => a.row - b.row || a.col - b.col)
}

/** Move a note with its cell. An anchor which would leave the grid is regenerated on export. */
export function rebaseSheetCellNote(note: SheetCellNote, row: number, col: number): SheetCellNote {
  const rowDelta = row - note.row, columnDelta = col - note.col
  const anchor = note.anchor?.map((value, index) => value + (index === 0 || index === 4 ? columnDelta : index === 2 || index === 6 ? rowDelta : 0))
  const { anchor: _oldAnchor, ...content } = note
  return { ...content, row, col, ...(validSheetNoteAnchor(anchor) ? { anchor } : {}) }
}
