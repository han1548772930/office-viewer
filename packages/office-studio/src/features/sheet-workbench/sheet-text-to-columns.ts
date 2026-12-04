import { createCell, type CellRange, type SpreadsheetCell, type SpreadsheetSheet } from '../../domain/model.ts'
import { clearSpreadsheetCellContent } from './sheet-clear-command.ts'
import { assertFormulaSpillContentEdit, sheetFormulaSpillRanges } from './sheet-formula-spill-protection.ts'
import { assertSheetCommandRanges, assertSheetRangesEditable, sheetRangeContainsCell, sheetRangesIntersect } from './sheet-range-command.ts'
import type { SheetDataQueryAccess } from './sheet-data-region.ts'

/** Fixed SplitDelimiterEnum values are a public bit mask, not ordinal options. */
export enum SheetSplitDelimiterType { Tab = 1, Comma = 2, Semicolon = 4, Space = 8, Custom = 16 }
export interface SheetTextToColumnsOptions { delimiter?: SheetSplitDelimiterType; customDelimiter?: string; treatMultipleDelimitersAsOne?: boolean }
export interface SheetTextToColumnsPlan {
  source: CellRange
  destination?: CellRange
  delimiter: SheetSplitDelimiterType
  rows: Array<{ row: number; values: string[] }>
  affected: CellRange[]
  outputCellCount: number
}
const delimiters = [[SheetSplitDelimiterType.Tab, '\t'], [SheetSplitDelimiterType.Comma, ','],
  [SheetSplitDelimiterType.Semicolon, ';'], [SheetSplitDelimiterType.Space, ' ']] as const
const MAX_OUTPUT_CELLS = 250_000, MAX_TEXT_BYTES = 64 * 1024 * 1024
export function normalizeSheetTextToColumnsOptions(options: SheetTextToColumnsOptions = {}): SheetTextToColumnsOptions {
  if (!options || typeof options !== 'object' || Array.isArray(options)) throw new TypeError('文本分列选项必须是对象。')
  const { delimiter, customDelimiter, treatMultipleDelimitersAsOne } = options
  if (delimiter !== undefined && (!Number.isSafeInteger(delimiter) || delimiter < 0 || delimiter > 31)) throw new RangeError('分隔符必须是有效的位掩码。')
  if (customDelimiter !== undefined && typeof customDelimiter !== 'string') throw new TypeError('自定义分隔符必须是文本。')
  if (delimiter !== undefined && delimiter & SheetSplitDelimiterType.Custom && customDelimiter?.length !== 1) throw new RangeError('自定义分隔符必须是一个 UTF-16 字符。')
  if (treatMultipleDelimitersAsOne !== undefined && typeof treatMultipleDelimitersAsOne !== 'boolean') throw new TypeError('合并连续分隔符选项必须是布尔值。')
  return { delimiter, customDelimiter, treatMultipleDelimitersAsOne: treatMultipleDelimitersAsOne ?? false }
}
/** Public rich body text takes precedence over a stale scalar value, as in the
 * fixed Worksheet reader. Canonical rich runs use their model scalar text. */
export function sheetTextToColumnsCellText(cell: SpreadsheetCell | undefined): string | undefined {
  if (!cell) return undefined
  const publicBody = cell.metadata?.publicBody
  if (publicBody && typeof publicBody === 'object' && !Array.isArray(publicBody)) {
    const body = 'body' in publicBody ? publicBody.body : undefined
    if (body && typeof body === 'object' && !Array.isArray(body)) {
      const data = 'dataStream' in body ? body.dataStream : undefined
      return typeof data === 'string' ? data.replace(/\r\n$/u, '') : ''
    }
    return ''
  }
  if (typeof cell.value === 'string') return cell.value
  if (cell.dataType === 'string' || cell.dataType === 'text' || cell.dataType === 'force_string') return String(cell.value)
  return undefined
}
/** Iterate only stored source cells. A full-column request does not allocate
 * an array for a million blank rows. Output writes remain a bounded sync path. */
export function planSheetTextToColumns(sheet: SpreadsheetSheet, range: CellRange, options: SheetTextToColumnsOptions = {},
  access: SheetDataQueryAccess = {}): SheetTextToColumnsPlan {
  assertSheetCommandRanges([range])
  if (range.startCol !== range.endCol) throw new RangeError('文本分列的源范围必须位于同一列。')
  const normalized = normalizeSheetTextToColumnsOptions(options)
  access.assertCurrent?.(); access.assertReadable?.(range)
  const sourceRows: Array<{ row: number; text: string }> = [], counts = [0, 0, 0, 0]
  let bytes = 0
  for (const cell of Object.values(sheet.cells)) {
    access.signal?.throwIfAborted(); access.assertCurrent?.()
    if (cell.col !== range.startCol || cell.row < range.startRow || cell.row > range.endRow) continue
    const text = sheetTextToColumnsCellText(cell)
    if (text === undefined) continue
    bytes += text.length * 2
    if (bytes > MAX_TEXT_BYTES) throw new RangeError('文本分列的同步输入超过 64 MiB 预算。')
    if (sourceRows.length >= MAX_OUTPUT_CELLS) throw new RangeError('文本分列的同步输出超过 250,000 格预算。')
    sourceRows.push({ row: cell.row, text })
    if (normalized.delimiter === undefined) for (const [index, [, value]] of delimiters.entries()) {
      if ((value === ' ' ? text.trim() : text).includes(value)) counts[index] = counts[index]! + 1
    }
  }
  const delimiter = normalized.delimiter ?? delimiters[counts.indexOf(Math.max(...counts))]![0]
  const selected: string[] = delimiters.filter(([flag]) => delimiter & flag).map(([, character]) => character)
  if (delimiter & SheetSplitDelimiterType.Custom) selected.push(normalized.customDelimiter!)
  const expression = selected.length ? new RegExp(`[${selected.map(character => `\\u${character.charCodeAt(0).toString(16).padStart(4, '0')}`).join('')}]${normalized.treatMultipleDelimitersAsOne ? '+' : ''}`) : undefined
  const rows: SheetTextToColumnsPlan['rows'] = []
  let width = 0, endRow = -1, outputCellCount = 0
  for (const source of sourceRows) {
    const limit = Math.min(16_384 - range.startCol, MAX_OUTPUT_CELLS - outputCellCount) + 1
    const values = expression ? source.text.split(expression, limit) : [source.text]
    if (values.length > 16_384 - range.startCol) throw new RangeError('文本分列的输出超出 Excel 最大列数。')
    outputCellCount += values.length
    if (outputCellCount > MAX_OUTPUT_CELLS) throw new RangeError('文本分列的同步输出超过 250,000 格预算。')
    rows.push({ row: source.row, values }); width = Math.max(width, values.length); endRow = Math.max(endRow, source.row)
  }
  if (range.startCol + width > 16_384) throw new RangeError('文本分列的输出超出 Excel 最大列数。')
  const destination = width ? { startRow: range.startRow, endRow, startCol: range.startCol, endCol: range.startCol + width - 1 } : undefined
  if (destination && sheet.mergedRanges.some(merge => sheetRangesIntersect(merge, destination))) throw new Error('文本分列的目标包含合并单元格，请先取消合并。')
  const affected = destination ? [destination, ...sheetFormulaSpillRanges(sheet).filter(spill => sheetRangeContainsCell(destination, spill.startRow, spill.startCol))] : []
  access.assertCurrent?.(); for (const target of affected) access.assertReadable?.(target)
  return { source: { ...range }, destination, delimiter, rows: rows.sort((a, b) => a.row - b.row), affected, outputCellCount }
}
function outputCell(previous: SpreadsheetCell | undefined, row: number, col: number, value: string): SpreadsheetCell {
  const cell = clearSpreadsheetCellContent(previous ?? createCell(row, col, null))
  if (cell.metadata) {
    delete cell.metadata.publicCustomMetadata
    delete cell.metadata.publicTableValueNull; delete cell.metadata.publicTableValueMissing
    delete cell.metadata.tableCalculatedColumn; delete cell.metadata.nativeFormula; delete cell.metadata.unresolvedNativeFormula
    delete cell.metadata.formulaHyperlink; delete cell.metadata.formulaImage; delete cell.metadata.chartDependencyDateSource
    if (!Object.keys(cell.metadata).length) cell.metadata = undefined
  }
  return { ...cell, value: value || null, formula: null, display: value, dataType: value ? 'string' : 'blank', cachedDataType: null }
}
/** Preserve target formats and non-content provenance. Writes and padding
 * clears are prepared before publication; one-part source cells retain their
 * existing rich text/formula/custom data, also at nonzero source columns. */
export function applySheetTextToColumns(sheet: SpreadsheetSheet, plan: SheetTextToColumnsPlan, userId = 'local-user'): boolean {
  if (!plan.destination) return false
  assertSheetCommandRanges([plan.source, plan.destination])
  assertSheetRangesEditable(sheet, plan.affected, userId)
  assertFormulaSpillContentEdit(sheet, [plan.destination])
  const rows = new Map(plan.rows.map(row => [row.row, row.values])), writes = new Map<string, SpreadsheetCell>()
  for (const [key, cell] of Object.entries(sheet.cells)) {
    if (!sheetRangeContainsCell(plan.destination, cell.row, cell.col)) continue
    const values = rows.get(cell.row), offset = cell.col - plan.source.startCol
    // Keep a nontext source value and the complete author model of an unsplit
    // source. Output padding on its right still belongs to this task.
    if (offset === 0 && (!values || values.length === 1)) continue
    writes.set(key, outputCell(cell, cell.row, cell.col, values?.[offset] ?? ''))
    if (writes.size > MAX_OUTPUT_CELLS) throw new RangeError('文本分列的同步写入超过 250,000 格预算。')
  }
  for (const row of plan.rows) for (let index = 0; index < row.values.length; index++) {
    if (index === 0 && row.values.length === 1) continue
    const column = plan.source.startCol + index, key = `${row.row}:${column}`
    if (row.values[index] || sheet.cells[key]) writes.set(key, outputCell(sheet.cells[key], row.row, column, row.values[index]!))
    if (writes.size > MAX_OUTPUT_CELLS) throw new RangeError('文本分列的同步写入超过 250,000 格预算。')
  }
  let changed = false
  for (const [key, cell] of writes) if (JSON.stringify(sheet.cells[key]) !== JSON.stringify(cell)) { sheet.cells[key] = cell; changed = true }
  const count = plan.destination.endCol + 1
  if ((sheet.columnCount ?? 0) < count) { sheet.columnCount = count; changed = true }
  return changed
}
