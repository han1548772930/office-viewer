import { createCell, type CellRange, type SpreadsheetCell, type SpreadsheetSheet } from '../../domain/model.ts'
import { clearSpreadsheetCellContent } from './sheet-clear-command.ts'
import { assertFormulaSpillContentEdit, sheetFormulaSpillRanges } from './sheet-formula-spill-protection.ts'
import { assertSheetCommandRanges, assertSheetRangesEditable, sheetRangeContainsCell, sheetRangesIntersect } from './sheet-range-command.ts'
import type { SheetDataQueryAccess } from './sheet-data-region.ts'
import { parseNumber } from './number-format-engine/number-input.ts'
import { resolveSheetCellStyle, setSheetCellStyleProperties, type SheetStyleContext } from './sheet-style-inheritance.ts'

/** Fixed SplitDelimiterEnum values are a public bit mask, not ordinal options. */
export const SheetSplitDelimiterType = Object.freeze({ Tab: 1, Comma: 2, Semicolon: 4, Space: 8, Custom: 16 } as const)
/** Combinations of the fixed delimiter bits are accepted and validated at runtime. */
export type SheetSplitDelimiterType = number
export interface SheetTextToColumnsOptions {
  delimiter?: SheetSplitDelimiterType
  customDelimiter?: string
  treatMultipleDelimitersAsOne?: boolean
  /** Omitted preserves the fixed Facade's literal split behavior. */
  textQualifier?: '"' | "'" | ''
  /** Local import extension. Fixed splitTextToColumns keeps literal text. */
  detectNumbers?: boolean
  decimalSeparator?: string
  groupSeparator?: string
  /** ONLYOFFICE import option; kept outside the fixed five-bit public enum. */
  colonDelimiter?: boolean
}
export type SheetTextToColumnsValue = string | { value: number; numberFormat?: string }
export interface SheetTextToColumnsPlan {
  source: CellRange
  destination?: CellRange
  delimiter: SheetSplitDelimiterType
  rows: Array<{ row: number; values: SheetTextToColumnsValue[]; rewriteSource?: boolean }>
  writes: CellRange[]
  affected: CellRange[]
  outputCellCount: number
}
const delimiters = [[SheetSplitDelimiterType.Tab, '\t'], [SheetSplitDelimiterType.Comma, ','],
  [SheetSplitDelimiterType.Semicolon, ';'], [SheetSplitDelimiterType.Space, ' ']] as const
const MAX_OUTPUT_CELLS = 250_000, MAX_TEXT_BYTES = 64 * 1024 * 1024
export function normalizeSheetTextToColumnsOptions(options: SheetTextToColumnsOptions = {}): SheetTextToColumnsOptions {
  if (!options || typeof options !== 'object' || Array.isArray(options)) throw new TypeError('文本分列选项必须是对象。')
  const { delimiter, customDelimiter, treatMultipleDelimitersAsOne, textQualifier, detectNumbers, decimalSeparator, groupSeparator, colonDelimiter } = options
  if (delimiter !== undefined && (!Number.isSafeInteger(delimiter) || delimiter < 0 || delimiter > 31)) throw new RangeError('分隔符必须是有效的位掩码。')
  if (customDelimiter !== undefined && typeof customDelimiter !== 'string') throw new TypeError('自定义分隔符必须是文本。')
  if (delimiter !== undefined && delimiter & SheetSplitDelimiterType.Custom && customDelimiter?.length !== 1) throw new RangeError('自定义分隔符必须是一个 UTF-16 字符。')
  if (treatMultipleDelimitersAsOne !== undefined && typeof treatMultipleDelimitersAsOne !== 'boolean') throw new TypeError('合并连续分隔符选项必须是布尔值。')
  if (textQualifier !== undefined && textQualifier !== '' && textQualifier !== '"' && textQualifier !== "'") throw new TypeError('文本限定符必须为双引号、单引号或无。')
  if (detectNumbers !== undefined && typeof detectNumbers !== 'boolean') throw new TypeError('识别数字选项必须是布尔值。')
  if (colonDelimiter !== undefined && typeof colonDelimiter !== 'boolean') throw new TypeError('冒号分隔符选项必须是布尔值。')
  for (const [label, value, empty] of [['小数分隔符', decimalSeparator, false], ['千位分隔符', groupSeparator, true]] as const) {
    if (value !== undefined && (typeof value !== 'string' || value.length !== 1 && !(empty && value === '')
      || /[\d+\-eE%()\r\n\t\u0000-\u001f\ud800-\udfff]/u.test(value))) throw new TypeError(`${label}必须是一个有效字符${empty ? '或留空' : ''}。`)
  }
  if ((decimalSeparator ?? '.') === (groupSeparator ?? ',')) throw new TypeError('小数分隔符和千位分隔符不能相同。')
  return { delimiter, customDelimiter, treatMultipleDelimitersAsOne: treatMultipleDelimitersAsOne ?? false,
    ...(textQualifier === undefined ? {} : { textQualifier }), ...(detectNumbers === undefined ? {} : { detectNumbers }),
    ...(decimalSeparator === undefined ? {} : { decimalSeparator }), ...(groupSeparator === undefined ? {} : { groupSeparator }),
    ...(colonDelimiter === undefined ? {} : { colonDelimiter }) }
}
/** Reuse the editor's exact decimal reader. Invalid or lossy numeric input
 * remains complete source text; import settings never turn text into formulas. */
export function sheetTextToColumnsValue(text: string, options: SheetTextToColumnsOptions): SheetTextToColumnsValue {
  if (!options.detectNumbers) return text
  const parsed = parseNumber(text, { decimalSeparator: options.decimalSeparator ?? '.', groupSeparator: options.groupSeparator ?? ',' })
  return parsed ? { value: parsed.v, ...(parsed.z ? { numberFormat: parsed.z } : {}) } : text
}
export function sheetTextToColumnsDelimiters(options: SheetTextToColumnsOptions): string[] {
  const selected: string[] = delimiters.filter(([flag]) => (options.delimiter ?? 0) & flag).map(([, character]) => character)
  if ((options.delimiter ?? 0) & SheetSplitDelimiterType.Custom) selected.push(options.customDelimiter!)
  if (options.colonDelimiter) selected.push(':')
  return [...new Set(selected)]
}
/** Cell-local delimited text: quoted separators and doubled qualifiers remain
 * data; line breaks never create additional spreadsheet source rows. */
export function splitSheetTextToColumns(text: string, options: SheetTextToColumnsOptions, maxColumns = 16_384): string[] {
  const separators = new Set(sheetTextToColumnsDelimiters(options)), quote = options.textQualifier ?? ''
  const values: string[] = []
  let value = '', quoted = false, atStart = true
  for (let index = 0; index < text.length; index++) {
    const character = text[index]!
    if (quote && character === quote && (quoted || atStart)) {
      if (quoted && text[index + 1] === quote) { value += quote; index++ }
      else quoted = !quoted
      atStart = false
    } else if (!quoted && separators.has(character)) {
      values.push(value)
      if (values.length >= maxColumns) throw new RangeError('文本分列的输出超出 Excel 最大列数。')
      value = ''; atStart = true
      if (options.treatMultipleDelimitersAsOne) while (separators.has(text[index + 1] ?? '')) index++
    } else { value += character; atStart = false }
  }
  values.push(value)
  return values
}
export function detectSheetTextToColumnsDelimiter(texts: Iterable<string>): SheetSplitDelimiterType {
  const counts = [0, 0, 0, 0]
  for (const text of texts) for (const [index, [, value]] of delimiters.entries()) {
    if ((value === ' ' ? text.trim() : text).includes(value)) counts[index] = counts[index]! + 1
  }
  return delimiters[counts.indexOf(Math.max(...counts))]![0]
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
  const sourceRows: Array<{ row: number; text: string }> = []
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
  }
  const delimiter = normalized.delimiter ?? detectSheetTextToColumnsDelimiter(sourceRows.map(row => row.text))
  const rows: SheetTextToColumnsPlan['rows'] = []
  let outputCellCount = 0
  for (const source of sourceRows) {
    const values = splitSheetTextToColumns(source.text, { ...normalized, delimiter }, 16_384 - range.startCol)
      .map(value => sheetTextToColumnsValue(value, normalized))
    if (values.length > 16_384 - range.startCol) throw new RangeError('文本分列的输出超出 Excel 最大列数。')
    outputCellCount += values.length
    if (outputCellCount > MAX_OUTPUT_CELLS) throw new RangeError('文本分列的同步输出超过 250,000 格预算。')
    rows.push({ row: source.row, values, ...(values.length === 1 && values[0] !== source.text ? { rewriteSource: true } : {}) })
  }
  return sheetTextToColumnsPlanFromRows(sheet, range, delimiter, rows, outputCellCount, access)
}
export function sheetTextToColumnsPlanFromRows(sheet: SpreadsheetSheet, range: CellRange, delimiter: SheetSplitDelimiterType,
  rows: SheetTextToColumnsPlan['rows'], outputCellCount: number, access: SheetDataQueryAccess = {}): SheetTextToColumnsPlan {
  const width = rows.reduce((maximum, row) => Math.max(maximum, row.values.length), 0)
  if (range.startCol + width > 16_384) throw new RangeError('文本分列的输出超出 Excel 最大列数。')
  const writes: CellRange[] = [], endCol = range.startCol + width - 1
  rows.sort((a, b) => a.row - b.row)
  for (const { row, values, rewriteSource } of rows) {
    const startCol = range.startCol + (values.length === 1 && !rewriteSource ? 1 : 0)
    if (startCol > endCol) continue
    const previous = writes.at(-1)
    if (previous && previous.endRow + 1 === row && previous.startCol === startCol) previous.endRow = row
    else writes.push({ startRow: row, endRow: row, startCol, endCol })
  }
  const destination = writes.length ? { startRow: writes[0]!.startRow, endRow: writes.at(-1)!.endRow, startCol: range.startCol, endCol } : undefined
  if (sheet.mergedRanges.some(merge => writes.some(write => sheetRangesIntersect(merge, write)))) throw new Error('文本分列的目标包含合并单元格，请先取消合并。')
  const affected = destination ? [...writes, ...sheetFormulaSpillRanges(sheet).filter(spill => writes.some(write => sheetRangeContainsCell(write, spill.startRow, spill.startCol)))] : []
  access.assertCurrent?.(); for (const target of affected) access.assertReadable?.(target)
  return { source: { ...range }, destination, delimiter, rows, writes, affected, outputCellCount }
}
export function sheetTextToColumnsOverwriteCount(sheet: SpreadsheetSheet, plan: SheetTextToColumnsPlan): number {
  if (!plan.destination) return 0
  const sourceRows = new Set(plan.rows.map(row => row.row))
  let count = 0
  for (const cell of Object.values(sheet.cells)) {
    if (cell.col === plan.source.startCol || !sourceRows.has(cell.row) || !sheetRangeContainsCell(plan.destination, cell.row, cell.col)) continue
    if (cell.formula || cell.value != null && cell.value !== '' || cell.richText?.some(run => run.text)
      || sheetTextToColumnsCellText(cell)) count++
  }
  return count
}
function outputCell(previous: SpreadsheetCell | undefined, row: number, col: number, value: SheetTextToColumnsValue, pattern: string): SpreadsheetCell {
  const cell = clearSpreadsheetCellContent(previous ?? createCell(row, col, null))
  if (cell.metadata) {
    delete cell.metadata.publicCustomMetadata
    delete cell.metadata.publicTableValueNull; delete cell.metadata.publicTableValueMissing
    delete cell.metadata.tableCalculatedColumn; delete cell.metadata.nativeFormula; delete cell.metadata.unresolvedNativeFormula
    delete cell.metadata.formulaHyperlink; delete cell.metadata.formulaImage; delete cell.metadata.chartDependencyDateSource
    if (!Object.keys(cell.metadata).length) cell.metadata = undefined
  }
  if (typeof value !== 'string') {
    if (value.numberFormat && (!pattern || /^general$/i.test(pattern))) setSheetCellStyleProperties(cell, { numberFormat: value.numberFormat })
    return { ...cell, value: value.value, formula: null, display: String(value.value), dataType: 'number', cachedDataType: null }
  }
  return { ...cell, value: value || null, formula: null, display: value, dataType: value ? 'string' : 'blank', cachedDataType: null }
}
/** Preserve target formats and non-content provenance. Writes and padding
 * clears are prepared before publication; one-part source cells retain their
 * existing rich text/formula/custom data, also at nonzero source columns. */
export function applySheetTextToColumns(sheet: SpreadsheetSheet, plan: SheetTextToColumnsPlan, userId = 'local-user', maxWrites = MAX_OUTPUT_CELLS, styleContext: SheetStyleContext = {}): boolean {
  if (!plan.destination) return false
  assertSheetCommandRanges([plan.source, plan.destination])
  assertSheetRangesEditable(sheet, plan.affected, userId)
  assertFormulaSpillContentEdit(sheet, plan.writes)
  const rows = new Map(plan.rows.map(row => [row.row, row])), writes = new Map<string, SpreadsheetCell>()
  for (const [key, cell] of Object.entries(sheet.cells)) {
    if (!sheetRangeContainsCell(plan.destination, cell.row, cell.col)) continue
    const source = rows.get(cell.row), values = source?.values, offset = cell.col - plan.source.startCol
    // Only rows with text own output padding. A numeric or blank row has no output.
    if (!values || offset === 0 && values.length === 1 && !source?.rewriteSource) continue
    writes.set(key, outputCell(cell, cell.row, cell.col, values[offset] ?? '', resolveSheetCellStyle(sheet, cell.row, cell.col, cell, styleContext).numberFormat))
    if (writes.size > maxWrites) throw new RangeError('文本分列的写入超过当前任务预算。')
  }
  for (const row of plan.rows) for (let index = 0; index < row.values.length; index++) {
    if (index === 0 && row.values.length === 1 && !row.rewriteSource) continue
    const column = plan.source.startCol + index, key = `${row.row}:${column}`
    if (row.values[index] || sheet.cells[key]) writes.set(key, outputCell(sheet.cells[key], row.row, column, row.values[index]!, resolveSheetCellStyle(sheet, row.row, column, sheet.cells[key], styleContext).numberFormat))
    if (writes.size > maxWrites) throw new RangeError('文本分列的写入超过当前任务预算。')
  }
  let changed = false
  for (const [key, cell] of writes) if (JSON.stringify(sheet.cells[key]) !== JSON.stringify(cell)) { sheet.cells[key] = cell; changed = true }
  const count = plan.destination.endCol + 1
  if ((sheet.columnCount ?? 0) < count) { sheet.columnCount = count; changed = true }
  return changed
}
