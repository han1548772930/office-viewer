import type { SpreadsheetCell } from '../../domain/model.ts'
import { normalizeSheetCellValueType } from '../../domain/sheet-cell-value.ts'

export const SHEET_TABLE_FILTER_EMPTY_VALUE = '__UNIVER_TABLE_FILTER_EMPTY__'

/** Fixed table manual keys are raw public text, independently of localized display and number formats. */
export function sheetTableFilterText(cell: SpreadsheetCell | undefined): string {
  if (!cell) return SHEET_TABLE_FILTER_EMPTY_VALUE
  const publicBody = cell.metadata?.publicBody
  if (publicBody && typeof publicBody === 'object' && !Array.isArray(publicBody)) {
    const body: unknown = Reflect.get(publicBody, 'body')
    const stream: unknown = body && typeof body === 'object' && !Array.isArray(body) ? Reflect.get(body, 'dataStream') : undefined
    return typeof stream === 'string' ? stream.replace(/\r\n$/, '') : ''
  }
  if (typeof cell.metadata?.error === 'string') return cell.metadata.error
  if (cell.value == null) return cell.metadata?.publicTableValueNull === true ? 'null' : SHEET_TABLE_FILTER_EMPTY_VALUE
  const type = normalizeSheetCellValueType(cell.formula ? cell.cachedDataType ?? cell.dataType : cell.dataType)
  if (type === 'boolean') return typeof cell.value === 'string' ? cell.value.toUpperCase() : cell.value ? 'TRUE' : 'FALSE'
  if (typeof cell.value === 'boolean') return cell.value ? 'TRUE' : 'FALSE'
  return String(cell.value)
}
