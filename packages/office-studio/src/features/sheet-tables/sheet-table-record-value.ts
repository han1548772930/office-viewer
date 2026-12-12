import type { SpreadsheetCell, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import type { RecordValue } from '../../domain/record-value.ts'
import { normalizeSheetCellValueType } from '../../domain/sheet-cell-value.ts'
import { sheetTableFilterText } from '../sheet-sort-filter/sheet-filter-table-text.ts'
import { sheetCellRecordValue } from '../sheet-workbench/sheet-record-value.ts'
import { resolveSheetCellStyle } from '../sheet-workbench/sheet-style-inheritance.ts'
import { classifySheetNumberFormat } from '../sheet-workbench/sheet-number-format.ts'

/** Table items and row predicates must see the same composed number format and storage type. */
export function sheetTableRecordValue(sheet: SpreadsheetSheet, cell: SpreadsheetCell | undefined,
  workbook?: WorkbookModel, date1904 = workbook?.date1904 ?? false): RecordValue {
  if (!cell) return { type: 'blank' }
  const storage = cell.formula ? cell.cachedDataType ?? cell.dataType : cell.dataType
  const type = normalizeSheetCellValueType(storage)
  if (typeof cell.metadata?.error === 'string' || type === 'error') return sheetCellRecordValue(cell, date1904)
  if (cell.metadata?.publicBody && typeof cell.metadata.publicBody === 'object') return { type: 'string', value: sheetTableFilterText(cell) }
  const value = cell.value
  if (value === null) return { type: 'blank' }
  if (type === 'text') return { type: 'string', value: String(value) }
  if (type === 'boolean') {
    if (value === true || value === 1 || typeof value === 'string' && value.toUpperCase() === 'TRUE') return { type: 'boolean', value: true }
    if (value === false || value === 0 || typeof value === 'string' && value.toUpperCase() === 'FALSE') return { type: 'boolean', value: false }
    throw new TypeError('表格逻辑值无效。')
  }
  if (typeof storage === 'string' && /^(date|d|datetime)$/i.test(storage)) return sheetCellRecordValue(cell, date1904)
  if (type === 'number' || typeof value === 'number') {
    const number = Number(value)
    if (!Number.isFinite(number)) throw new RangeError('表格数值必须为有限数。')
    const style = resolveSheetCellStyle(sheet, cell.row, cell.col, cell, workbook)
    const format = classifySheetNumberFormat(style.numberFormat)
    return { type: format === 'date' || format === 'datetime' || format === 'time' ? 'date' : 'number', value: number }
  }
  return sheetCellRecordValue(cell, date1904)
}
