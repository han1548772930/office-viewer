import { legacyRecordCandidateKey, usesLegacyTableItems } from '../sheet-tables/sheet-table-legacy-filter-draft.ts'
import { compilePivotRecordSelection } from '../pivot/services/pivot-filter-predicate.ts'
import { compileRecordSelection, getRecordValueKey, recordValueScalar, type RecordValue } from '../../domain/record-value.ts'
import { isTableRecordFilter } from '../sheet-tables/sheet-table-record-filter-draft.ts'
import { sheetTableRecordValue } from '../sheet-tables/sheet-table-record-value.ts'
import { normalizeSheetSortPredicate, sheetSortLevelKey } from './sheet-sort-predicate.ts'
import type { CellRange, CellScalar, SheetFilterCriteria, SheetSortCriterion, SheetSortOrientation, SpreadsheetSheet, WorkbookModel } from '../../domain/model'
import { cloneModel } from '../../domain/serialization'
import { parseSheetAddress } from '../sheet-workbench/sheet-workbench'
import { assertSheetCommandRanges, sheetRangeContainsCell, sheetRangesEqual } from '../sheet-workbench/sheet-range-command.ts'
import { expandSheetDataRange } from './sheet-data-range.ts'
import { createSheetFilterColorReader } from './sheet-filter-colors.ts'
import { clearFilter, compileSheetCellFilterCriteria, readCellValue, refreshAutoFilter, setAutoFilter, setFilterCriteria, sheetFilterColumnHiddenRows } from './sort-filter-engine'
import { sheetFilterColumnEntries, type SheetFilterDataRows } from './sheet-filter-column.ts'
import type { SheetFilterValueCandidate } from './sheet-filter-value-tree.ts'
import { classifySheetNumberFormat, formatSheetValue } from '../sheet-workbench/sheet-number-format.ts'
import { resolveSheetCellStyle } from '../sheet-workbench/sheet-style-inheritance.ts'
import { excelSerialToDateTimeParts } from '../sheet-workbench/number-format-engine/serial-date.ts'
import { DateSystem } from '../sheet-workbench/number-format-engine/date-system.ts'
import { SHEET_TABLE_FILTER_EMPTY_VALUE, sheetTableFilterText } from './sheet-filter-table-text.ts'

export const CONFIGURE_SHEET_FILTER_COMMAND = 'sheet.command.configure-filter'
export interface ConfigureSheetFilterInput {
  unitId: string
  sheetId: string
  range: CellRange | null
  columns: Record<number, SheetFilterCriteria>
  expectedRevision?: number
}
export interface DataPanelField { column: number; label: string }
export type DataPanelValue = SheetFilterValueCandidate & { recordValue?: RecordValue }
export interface DataPanelColor { key: string; label: string; value: string | null }
export type PanelSortKey = SheetSortCriterion
export type PanelSortRangeChoice = 'keep' | 'extend'
export interface PanelSortRangeSelection {
  unitId: string
  sheetId: string
  expectedRevision: number
  sourceRange: CellRange
  range: CellRange
  primary: { row: number; column: number }
}

function columnName(column: number): string {
  let value = column + 1, result = ''
  while (value > 0) { value--; result = String.fromCharCode(65 + value % 26) + result; value = Math.floor(value / 26) }
  return result
}
export function dataPanelAddress(range: CellRange): string {
  return `${columnName(range.startCol)}${range.startRow + 1}:${columnName(range.endCol)}${range.endRow + 1}`
}
export function parseDataPanelSourceRange(sheet: SpreadsheetSheet, address: string): CellRange {
  if (!/^\$?[A-Z]+\$?[1-9]\d*(?::\$?[A-Z]+\$?[1-9]\d*)?$/i.test(address.trim())) throw new RangeError('请输入当前工作表的数据区域，例如 A1:C20。')
  const parsed = parseSheetAddress(address, { rowCount: sheet.rowCount ?? 1_048_576, columnCount: sheet.columnCount ?? 16_384 })
  if (!parsed) throw new RangeError('数据区域超出当前工作表范围。')
  return { startRow: parsed.range.startRow, endRow: parsed.range.endRow, startCol: parsed.range.startColumn, endCol: parsed.range.endColumn }
}
export function parseDataPanelRange(sheet: SpreadsheetSheet, address: string): CellRange {
  const range = parseDataPanelSourceRange(sheet, address)
  if (range.endRow <= range.startRow) throw new RangeError('请选择至少两行的数据区域，筛选区域需包含标题行。')
  return range
}
/** The confirmation is view state; choosing or cancelling never writes cells or content history. */
export function prepareDataPanelSortRange(
  sheet: SpreadsheetSheet, source: CellRange, choice: PanelSortRangeChoice, primary: { row: number; column: number },
  orientation: SheetSortOrientation = 'topToBottom',
): CellRange {
  if (choice !== 'keep' && choice !== 'extend') throw new TypeError('请选择保持或扩展排序区域。')
  assertSheetCommandRanges([source])
  if (!Number.isSafeInteger(primary.row) || !Number.isSafeInteger(primary.column)
    || !sheetRangeContainsCell(source, primary.row, primary.column)) throw new RangeError('排序的活动单元格必须位于原选区内。')
  const range = choice === 'extend' ? expandSheetDataRange(sheet, source) : { ...source }
  if (orientation === 'leftToRight' ? range.endCol <= range.startCol : range.endRow <= range.startRow) {
    throw new RangeError(orientation === 'leftToRight' ? '请选择至少两列的数据区域后再排序。' : '请选择至少两行的数据区域后再排序，或扩展到相邻连续区域。')
  }
  return range
}
export function readDataPanelFields(sheet: SpreadsheetSheet, range: CellRange, hasHeader = true): DataPanelField[] {
  return Array.from({ length: range.endCol - range.startCol + 1 }, (_, offset) => {
    const column = range.startCol + offset, name = columnName(column)
    const value = hasHeader ? sheet.cells[`${range.startRow}:${column}`]?.value : undefined
    return { column, label: value == null || value === '' ? `列 ${name}` : `${name} · ${String(value)}` }
  })
}
export function dataPanelSortKeyBounds(range: CellRange, orientation: SheetSortOrientation) {
  return orientation === 'leftToRight' ? { start: range.startRow, end: range.endRow } : { start: range.startCol, end: range.endCol }
}
export function readDataPanelSortFields(sheet: SpreadsheetSheet, range: CellRange, orientation: SheetSortOrientation, hasHeader: boolean): DataPanelField[] {
  if (orientation === 'topToBottom') return readDataPanelFields(sheet, range, hasHeader)
  return Array.from({ length: range.endRow - range.startRow + 1 }, (_, offset) => {
    const row = range.startRow + offset
    const value = hasHeader ? readCellValue(sheet.cells[`${row}:${range.startCol}`]) : undefined
    return { column: row, label: `行 ${row + 1}${value == null || value === '' ? '' : ` · ${String(value)}`}` }
  })
}
function withoutSortHeader(range: CellRange, orientation: SheetSortOrientation): CellRange {
  return orientation === 'leftToRight' ? { ...range, startCol: range.startCol + 1 } : { ...range, startRow: range.startRow + 1 }
}
export function dataPanelNativeSortMatches(sheet: SpreadsheetSheet, source: CellRange): boolean {
  const state = sheet.sortInfo
  return !!state && (sheetRangesEqual(source, state.range) || sheetRangesEqual(withoutSortHeader(source, state.orientation), state.range))
}

/** Restore settings, never sort on open. Legacy priority and duplicates are all-or-nothing. */
export function readDataPanelSortDraft(sheet: SpreadsheetSheet, range: CellRange, orientation: SheetSortOrientation) {
  const state = sheet.sortInfo
  if (state?.orientation === orientation && dataPanelNativeSortMatches(sheet, range)) {
    return { hasHeader: !sheetRangesEqual(range, state.range), caseSensitive: state.caseSensitive,
      keys: state.criteria.map(key => ({ ...key })), unresolved: false }
  }
  const hint = !state && sheet.legacySortHint
  if (!hint || hint.orientation !== orientation) return undefined
  const { start, end } = dataPanelSortKeyBounds(range, orientation), horizontal = orientation === 'leftToRight'
  const labels = new Set(hint.keys.map(key => key.label)), matches = new Map<string, Set<number>>()
  for (const cell of Object.values(sheet.cells)) {
    const index = horizontal ? cell.row : cell.col
    if (index < start || index > end || (horizontal ? cell.col !== range.startCol : cell.row !== range.startRow)) continue
    const value = readCellValue(cell), label = value == null ? '' : String(value).trim()
    if (!labels.has(label)) continue
    const found = matches.get(label) ?? new Set<number>()
    found.add(index); matches.set(label, found)
  }
  const keys: PanelSortKey[] = [], seen = new Set<number>()
  let hasHeader = false
  for (const key of hint.keys) {
    const named = matches.get(key.label)
    const absolute = horizontal ? /^row\s+([1-9]\d{0,6})$/i.exec(key.label) : /^column\s+([a-z]{1,3})$/i.exec(key.label)
    const address = absolute?.[1]
    const selected = address ? horizontal ? Number(address) - 1
      : [...address.toUpperCase()].reduce((index, char) => index * 26 + char.charCodeAt(0) - 64, 0) - 1 : undefined
    const column = named?.size === 1 ? named.values().next().value : selected
    if (column === undefined || (named && named.size > 1) || column < start || column > end || seen.has(column)) {
      return { hasHeader: true, caseSensitive: false, keys: [], unresolved: true }
    }
    hasHeader ||= named?.size === 1
    seen.add(column); keys.push({ column, direction: key.direction })
  }
  return { hasHeader, caseSensitive: hint.caseSensitive, keys, unresolved: false }
}

export function dataPanelValueKey(value: CellScalar): string { return JSON.stringify([typeof value, value]) }

/** Read sparse cells without materializing the full rectangle or coercing typed values. */
export function readDataPanelValues(sheet: SpreadsheetSheet, range: CellRange, column: number, workbook?: WorkbookModel, dataRows?: SheetFilterDataRows, manualTableItems = false): DataPanelValue[] {
  if (!Number.isInteger(column) || column < range.startCol || column > range.endCol) throw new RangeError('筛选字段必须位于数据区域内。')
  const values = new Map<string, DataPanelValue>()
  const criterion = sheet.autoFilter?.columns[column], tableText = manualTableItems || criterion?.kind === 'values' && criterion.comparison === 'tableText'
  const rowAllowed = dataPanelOtherColumnPredicate(sheet, range, column, workbook, dataRows)
  const recordFilter = dataRows && isTableRecordFilter(criterion) ? criterion : undefined
  const legacyRecord = dataRows && usesLegacyTableItems(criterion) && criterion.recordSelection ? criterion : undefined
  const add = (value: CellScalar, count: number, calendar?: SheetFilterValueCandidate['calendar'], dateLabel?: string) => {
    const key = dataPanelValueKey(value)
    const existing = values.get(key)
    if (existing) { existing.count += count; if (calendar) { existing.calendar = calendar; if (dateLabel) existing.label = dateLabel } return }
    values.set(key, { key, value, count, ...(calendar ? { calendar } : {}), label: dateLabel ?? (value === null ? '（空白）' : value === '' ? '（空文本）' : typeof value === 'number' ? `${value}（数值）` : typeof value === 'boolean' ? (value ? 'TRUE（逻辑值）' : 'FALSE（逻辑值）') : value) })
  }
  for (const entry of sheetFilterColumnEntries(sheet, range, column, false, dataRows)) {
    let count = 0
    for (let offset = 0; offset < entry.rowSpan; offset++) if (rowAllowed(entry.row + offset)) count++
    if (!count) continue
    if (recordFilter || legacyRecord) {
      const recordValue = sheetTableRecordValue(sheet, entry.cell, workbook, (recordFilter ?? legacyRecord)?.recordDate1904)
      const raw = entry.cell?.value ?? null
      const key = legacyRecord ? legacyRecordCandidateKey(raw, recordValue) : getRecordValueKey(recordValue)
      const existing = values.get(key)
      if (existing) existing.count += count
      else {
        const label = sheetTableFilterText(entry.cell)
        values.set(key, { key, recordValue, count, value: legacyRecord ? raw : recordValueScalar(recordValue),
          label: label === SHEET_TABLE_FILTER_EMPTY_VALUE ? '（空白）' : label })
      }
      continue
    }
    const value = tableText ? sheetTableFilterText(entry.cell) : readCellValue(entry.cell)
    if (value !== null && typeof value !== 'string' && typeof value !== 'boolean' && !(typeof value === 'number' && Number.isFinite(value))) continue
    const style = resolveSheetCellStyle(sheet, entry.row, entry.column, entry.cell, workbook)
    const format = classifySheetNumberFormat(style.numberFormat)
    const calendar = !tableText && typeof value === 'number' && !entry.cell?.richText?.length && entry.cell?.metadata?.publicBody === undefined && (format === 'date' || format === 'datetime')
      ? excelSerialToDateTimeParts(value, { dateSystem: workbook?.date1904 ? DateSystem.Date1904 : DateSystem.Date1900 }) : null
    const day = calendar && calendar.day > 0 ? { year: calendar.year, month: calendar.month, day: calendar.day } : undefined
    add(value, count, day, tableText && value === SHEET_TABLE_FILTER_EMPTY_VALUE ? '（空白）' : day ? formatSheetValue(value, style.numberFormat, workbook?.date1904) : undefined)
  }
  return [...values.values()]
}
export function parseDataPanelScalar(value: string, type: 'text' | 'number' | 'boolean'): CellScalar {
  if (type === 'text') return value
  if (type === 'boolean') {
    if (/^true$/i.test(value.trim())) return true
    if (/^false$/i.test(value.trim())) return false
    throw new TypeError('逻辑值请输入 TRUE 或 FALSE。')
  }
  if (!value.trim() || !Number.isFinite(Number(value))) throw new TypeError('请输入有效数值。日期条件请使用工作簿的日期序号。')
  return Number(value)
}
export function readDataPanelSelectedValueKeys(sheet: SpreadsheetSheet, range: CellRange, column: number,
  values: readonly DataPanelValue[], criteria: SheetFilterCriteria | undefined, workbook?: WorkbookModel, dataRows?: SheetFilterDataRows): string[] {
  if (criteria?.kind !== 'values') return values.map(item => item.key)
  if (dataRows && isTableRecordFilter(criteria)) {
    const accepts = compileRecordSelection(criteria.recordSelection)
    return values.filter(item => item.recordValue && accepts(item.recordValue)).map(item => item.key)
  }
  if (dataRows && criteria.recordSelection) {
    const accepts = compilePivotRecordSelection(criteria.recordSelection)
    return values.filter(item => accepts(item.value, item.recordValue)).map(item => item.key)
  }
  const matches = compileSheetCellFilterCriteria(criteria, { sheet, workbook, range, column, dataRows }), selected = new Set<string>()
  for (const entry of sheetFilterColumnEntries(sheet, range, column, false, dataRows)) {
    if (!matches(entry.cell, entry.row, entry.column)) continue
    const value = criteria.comparison === 'tableText' ? sheetTableFilterText(entry.cell) : readCellValue(entry.cell)
    if (value === null || typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') selected.add(dataPanelValueKey(value))
  }
  return values.filter(item => selected.has(item.key)).map(item => item.key)
}
export function readDataPanelColors(workbook: WorkbookModel, sheet: SpreadsheetSheet, range: CellRange, column: number, target: 'fill' | 'text', dataRows?: SheetFilterDataRows): DataPanelColor[] {
  if (!Number.isInteger(column) || column < range.startCol || column > range.endCol) throw new RangeError('颜色筛选字段必须位于数据区域内。')
  const colors = new Map<string, DataPanelColor>()
  const readColors = createSheetFilterColorReader(sheet, workbook), rowAllowed = dataPanelOtherColumnPredicate(sheet, range, column, workbook, dataRows)
  for (const entry of sheetFilterColumnEntries(sheet, range, column, true, dataRows)) {
    if (!rowAllowed(entry.row)) continue
    const color = readColors(entry.row, entry.column, entry.cell), value = target === 'fill' ? color.fill : color.text
    const key = value ?? 'default-fill'
    if (!colors.has(key)) colors.set(key, { key, value, label: value === null ? '无填充颜色' : value })
  }
  return [...colors.values()]
}
function dataPanelOtherColumnPredicate(sheet: SpreadsheetSheet, range: CellRange, column: number, workbook?: WorkbookModel, dataRows?: SheetFilterDataRows): (row: number) => boolean {
  const filter = sheet.autoFilter
  const hidden = new Set<number>()
  if (filter && dataPanelAddress(filter.range) === dataPanelAddress(range)) {
    for (const [key, criteria] of Object.entries(filter.columns)) if (Number(key) !== column) {
      for (const row of sheetFilterColumnHiddenRows(sheet, range, Number(key), criteria, workbook, dataRows)) hidden.add(row)
    }
  }
  return row => !hidden.has(row)
}
export function prepareDataPanelSort(range: CellRange, keys: readonly PanelSortKey[], orientation: SheetSortOrientation = 'topToBottom'): SheetSortCriterion[] {
  if (keys.length < 1 || keys.length > 64) throw new RangeError('请添加 1 至 64 个排序条件。')
  const seen = new Set<string>(), { start, end } = dataPanelSortKeyBounds(range, orientation)
  return keys.map((key) => {
    const by = normalizeSheetSortPredicate(key.by), identity = sheetSortLevelKey(key.column, by)
    if (!Number.isInteger(key.column) || key.column < start || key.column > end || seen.has(identity)) throw new RangeError('排序字段必须位于数据区域内，且不能重复。')
    if (key.direction !== 'ascending' && key.direction !== 'descending') throw new TypeError('排序方向无效。')
    seen.add(identity)
    return { column: key.column, direction: key.direction, ...(by ? { by } : {}) }
  })
}

/** Preflight on a detached filter plan, then publish it as one model mutation. */
export function configureFilterFromPanel(workbook: WorkbookModel, input: ConfigureSheetFilterInput): void {
  if (input.unitId !== workbook.id) throw new Error('筛选目标工作簿不匹配。')
  const sheet = workbook.sheets.find((candidate) => candidate.id === input.sheetId)
  if (!sheet) throw new Error('筛选目标工作表已关闭。')
  const plan: SpreadsheetSheet = { ...sheet, autoFilter: sheet.autoFilter ? cloneModel(sheet.autoFilter) : undefined }
  setAutoFilter(plan, input.range, workbook)
  if (input.range !== null) {
    clearFilter(plan, undefined, workbook)
    for (const [column, criteria] of Object.entries(input.columns)) setFilterCriteria(plan, Number(column), criteria, workbook)
    refreshAutoFilter(plan, workbook)
  }
  sheet.autoFilter = plan.autoFilter
}
