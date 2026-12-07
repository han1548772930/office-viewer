import type { CellRange, SpreadsheetCell, SpreadsheetSheet } from '../../domain/model.ts'
import { sheetPublicEmptyRows } from '../../domain/sheet-sparse-storage.ts'
import { SheetCellShiftDimensions, type SheetCellShiftDimension } from './sheet-cell-shift-command.ts'
import { assertSheetCommandRanges, sheetRangeContainsCell } from './sheet-range-command.ts'

export interface SheetDataQueryAccess {
  assertReadable?(range: CellRange): void
  assertCurrent?(): void
  signal?: AbortSignal
}
type SheetDataQuerySheet = Pick<SpreadsheetSheet, 'cells' | 'rowCount' | 'columnCount' | 'metadata'>
type SheetMergeQuerySheet = Pick<SpreadsheetSheet, 'rowCount' | 'columnCount' | 'mergedRanges'>
type SheetDataCell = Pick<SpreadsheetCell, 'value' | 'formula' | 'richText' | 'image' | 'metadata'>
interface StoredPosition { row: number; col: number; key: string }
interface DataAxisEntry { coordinate: number; key: string }
interface DataAxisStrip { entries: DataAxisEntry[]; sorted: boolean }

function assertCurrent(access: SheetDataQueryAccess): void {
  access.signal?.throwIfAborted()
  access.assertCurrent?.()
}
function assertReadable(access: SheetDataQueryAccess, range: CellRange): void {
  assertCurrent(access)
  // A permission callback must not be able to change the query rectangle.
  access.assertReadable?.({ ...range })
  assertCurrent(access)
}
function assertSheetExtent(sheet: Pick<SpreadsheetSheet, 'rowCount' | 'columnCount'>): asserts sheet is { rowCount: number; columnCount: number } {
  if (typeof sheet.rowCount !== 'number' || typeof sheet.columnCount !== 'number' || !Number.isSafeInteger(sheet.rowCount) || sheet.rowCount < 1 || sheet.rowCount > 1_048_576
    || !Number.isSafeInteger(sheet.columnCount) || sheet.columnCount < 1 || sheet.columnCount > 16_384) {
    throw new RangeError('数据查询的工作表行列总数无效。')
  }
}
function checkedRange(sheet: Pick<SpreadsheetSheet, 'rowCount' | 'columnCount'>, range: CellRange): CellRange {
  assertSheetExtent(sheet)
  assertSheetCommandRanges([range])
  if (range.endRow >= sheet.rowCount || range.endCol >= sheet.columnCount) throw new RangeError('数据查询范围超出工作表。')
  return { startRow: range.startRow, endRow: range.endRow, startCol: range.startCol, endCol: range.endCol }
}
function storedPosition(key: string, sheet: SheetDataQuerySheet): StoredPosition {
  assertSheetExtent(sheet)
  const separator = key.indexOf(':'), row = Number(key.slice(0, separator)), col = Number(key.slice(separator + 1))
  if (separator < 1 || key !== `${row}:${col}` || !Number.isSafeInteger(row) || !Number.isSafeInteger(col)
    || row < 0 || col < 0 || row >= sheet.rowCount || col >= sheet.columnCount) throw new RangeError('工作表存储坐标无效。')
  return { row, col, key }
}

/** Fixed isNullCell semantics, mapped to the canonical value/body and retained public formula source. */
export function isBlankSheetDataCell(cell: SheetDataCell | null | undefined): boolean {
  if (cell == null) return true
  if (cell.value != null && cell.value !== '') return false
  if (cell.formula != null && cell.formula.length > 0) return false
  const sharedFormula = cell.metadata?.publicSharedFormulaId
  if (typeof sharedFormula === 'string' && sharedFormula.length > 0) return false
  // p={} and an empty document body remain authored bodies; parser-generated [] does not.
  return cell.metadata?.publicBody == null && cell.image == null && !cell.richText?.length
}

/** Read only stored cells in the requested rectangle, without materializing its empty grid. */
export function sheetRangeIsBlank(sheet: SheetDataQuerySheet, range: CellRange, access: SheetDataQueryAccess = {}): boolean {
  const target = checkedRange(sheet, range)
  assertReadable(access, target)
  let work = 0
  for (const key of Object.keys(sheet.cells)) {
    const position = storedPosition(key, sheet)
    if (sheetRangeContainsCell(target, position.row, position.col) && !isBlankSheetDataCell(sheet.cells[key])) {
      assertCurrent(access)
      return false
    }
    if (++work % 512 === 0) assertCurrent(access)
  }
  assertCurrent(access)
  return true
}

function addAxisEntry(axis: Map<number, DataAxisStrip>, strip: number, coordinate: number, key: string): void {
  let group = axis.get(strip)
  if (!group) { group = { entries: [], sorted: false }; axis.set(strip, group) }
  group.entries.push({ coordinate, key })
}
function axisHasData(sheet: SheetDataQuerySheet, strip: DataAxisStrip | undefined, start: number, end: number,
  access: SheetDataQueryAccess): boolean {
  if (!strip) return false
  if (!strip.sorted) { strip.entries.sort((left, right) => left.coordinate - right.coordinate); strip.sorted = true }
  let low = 0, high = strip.entries.length
  while (low < high) {
    const middle = Math.floor((low + high) / 2)
    if (strip.entries[middle]!.coordinate < start) low = middle + 1
    else high = middle
  }
  let work = 0
  for (let index = low; index < strip.entries.length; index++) {
    const entry = strip.entries[index]!
    if (entry.coordinate > end) break
    if (!isBlankSheetDataCell(sheet.cells[entry.key])) return true
    if (++work % 512 === 0) assertCurrent(access)
  }
  return false
}

/** Expand adjacent strips in the fixed up/down/left/right order until the rectangle reaches a fixed point. */
export function sheetDataRegion(sheet: SheetDataQuerySheet, range: CellRange, dimension?: SheetCellShiftDimension,
  access: SheetDataQueryAccess = {}): CellRange {
  assertSheetExtent(sheet)
  const result = checkedRange(sheet, range)
  if (dimension !== undefined && dimension !== SheetCellShiftDimensions.COLUMNS && dimension !== SheetCellShiftDimensions.ROWS) {
    throw new TypeError('数据区域扩展方向无效。')
  }
  assertReadable(access, result)
  const rows = new Map<number, DataAxisStrip>(), columns = new Map<number, DataAxisStrip>()
  let work = 0
  // Index coordinates only. Reading unrelated protected cell values while building an index would leak data.
  for (const key of Object.keys(sheet.cells)) {
    const position = storedPosition(key, sheet)
    if (dimension !== SheetCellShiftDimensions.COLUMNS) addAxisEntry(rows, position.row, position.col, key)
    if (dimension !== SheetCellShiftDimensions.ROWS) addAxisEntry(columns, position.col, position.row, key)
    if (++work % 512 === 0) assertCurrent(access)
  }
  const rowHasData = (row: number): boolean => {
    assertReadable(access, { startRow: row, endRow: row, startCol: result.startCol, endCol: result.endCol })
    const found = axisHasData(sheet, rows.get(row), result.startCol, result.endCol, access)
    assertCurrent(access)
    return found
  }
  const columnHasData = (col: number): boolean => {
    assertReadable(access, { startRow: result.startRow, endRow: result.endRow, startCol: col, endCol: col })
    const found = axisHasData(sheet, columns.get(col), result.startRow, result.endRow, access)
    assertCurrent(access)
    return found
  }
  let expanded: boolean
  do {
    expanded = false
    while (dimension !== SheetCellShiftDimensions.COLUMNS && result.startRow > 0 && rowHasData(result.startRow - 1)) {
      result.startRow--; expanded = true
    }
    while (dimension !== SheetCellShiftDimensions.COLUMNS && result.endRow < sheet.rowCount - 1 && rowHasData(result.endRow + 1)) {
      result.endRow++; expanded = true
    }
    while (dimension !== SheetCellShiftDimensions.ROWS && result.startCol > 0 && columnHasData(result.startCol - 1)) {
      result.startCol--; expanded = true
    }
    while (dimension !== SheetCellShiftDimensions.ROWS && result.endCol < sheet.columnCount - 1 && columnHasData(result.endCol + 1)) {
      result.endCol++; expanded = true
    }
  } while (expanded)
  assertCurrent(access)
  return result
}

/** ObjectMatrix.getRealRange counts stored formatting cells and starts at their actual minimum coordinates. */
export function sheetStoredDataRange(sheet: SheetDataQuerySheet, access: SheetDataQueryAccess = {}): CellRange {
  assertSheetExtent(sheet)
  // Even the location of a stored cell is content information; validate the full query before enumerating keys.
  assertReadable(access, { startRow: 0, endRow: sheet.rowCount - 1, startCol: 0, endCol: sheet.columnCount - 1 })
  let startRow = sheet.rowCount, endRow = 0, startCol = sheet.columnCount, endCol = 0, hasRows = false, hasColumns = false, work = 0
  for (const row of sheetPublicEmptyRows(sheet)) {
    startRow = Math.min(startRow, row); endRow = Math.max(endRow, row); hasRows = true
    if (++work % 512 === 0) assertCurrent(access)
  }
  for (const key of Object.keys(sheet.cells)) {
    const position = storedPosition(key, sheet)
    startRow = Math.min(startRow, position.row); endRow = Math.max(endRow, position.row)
    startCol = Math.min(startCol, position.col); endCol = Math.max(endCol, position.col)
    hasRows = true; hasColumns = true
    if (++work % 512 === 0) assertCurrent(access)
  }
  assertCurrent(access)
  return { startRow: hasRows ? startRow : 0, endRow, startCol: hasColumns ? startCol : 0, endCol }
}

/** Both worksheet merge-list methods expose every merge in model order, through detached ranges. */
export function sheetMergedData(sheet: SheetMergeQuerySheet, access: SheetDataQueryAccess = {}): CellRange[] {
  assertSheetExtent(sheet)
  assertReadable(access, { startRow: 0, endRow: sheet.rowCount - 1, startCol: 0, endCol: sheet.columnCount - 1 })
  const result = sheet.mergedRanges.map(range => checkedRange(sheet, range))
  assertCurrent(access)
  return result
}

/** A point lookup must authorize the entire matched merge before revealing its topology. */
export function sheetCellMergeData(sheet: SheetMergeQuerySheet, row: number, column: number,
  access: SheetDataQueryAccess = {}): CellRange | undefined {
  const point = checkedRange(sheet, { startRow: row, endRow: row, startCol: column, endCol: column })
  assertReadable(access, point)
  const found = sheet.mergedRanges.find(range => sheetRangeContainsCell(range, row, column))
  if (!found) { assertCurrent(access); return undefined }
  const result = checkedRange(sheet, found)
  assertReadable(access, result)
  return result
}

/** The public offset constructs a detached cell range; zero dimensions retain the source size, as in v1.6.0. */
export function offsetSheetRange(range: CellRange, rowOffset: number, columnOffset: number, numRows?: number, numColumns?: number): CellRange {
  assertSheetCommandRanges([range])
  if (![rowOffset, columnOffset].every(Number.isSafeInteger)) throw new RangeError('范围偏移必须是安全整数。')
  for (const size of [numRows, numColumns]) {
    if (size !== undefined && (!Number.isSafeInteger(size) || size < 0)) throw new RangeError('偏移范围的行列数必须是非负安全整数。')
  }
  const startRow = range.startRow + rowOffset, startCol = range.startCol + columnOffset
  const result = { startRow, startCol,
    endRow: numRows ? startRow + numRows - 1 : range.endRow + rowOffset,
    endCol: numColumns ? startCol + numColumns - 1 : range.endCol + columnOffset }
  assertSheetCommandRanges([result])
  return result
}
