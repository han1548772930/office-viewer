import type { SheetTableModel, WorkbookModel } from '../../domain/model.ts'
import { parseSheetAddress } from '../sheet-workbench/sheet-workbench.ts'
import { sheetRangesIntersect } from '../sheet-workbench/sheet-range-command.ts'

/** The desktop resize selector keeps the original header row and some of the original columns. */
export function sheetTableResizeDraft(workbook: Pick<WorkbookModel, 'sheets' | 'tables' | 'pivotTables'>,
  table: Pick<SheetTableModel, 'sheetId' | 'id' | 'range'>, text: string) {
  const parsed = parseSheetAddress(text.trim(), { rowCount: 1_048_576, columnCount: 16_384 })
  // Whole rows and columns expand to cell bounds but retain their axis-only address.
  if (!parsed || !/^[A-Z]+\d+(?::[A-Z]+\d+)?$/.test(parsed.address)) return { error: '请输入一个有效的表格矩形范围。' }
  const { startRow, endRow, startColumn, endColumn } = parsed.range
  const range = { startRow, endRow, startCol: startColumn, endCol: endColumn }
  const sheet = workbook.sheets.find(item => item.id === table.sheetId)
  if (!sheet) return { error: '工作表已关闭。' }
  if (sheet.mergedRanges.some(item => sheetRangesIntersect(item, range))) return { error: '表格范围不能与合并单元格重叠' }
  if (workbook.tables?.some(item => item.sheetId === table.sheetId && item.id !== table.id && sheetRangesIntersect(item.range, range))) {
    return { error: '表格范围不能与其他表格重叠' }
  }
  if (startRow === endRow) return { error: '表格范围不能是单独的一行' }
  if (table.range.startRow !== startRow || !sheetRangesIntersect(table.range, range)) return { error: '新范围须与原表格重叠，且起始行相同。' }
  if (workbook.pivotTables?.some(pivot => pivot.anchor.subUnitId === table.sheetId && pivot.outputRange && sheetRangesIntersect(pivot.outputRange, range))) {
    return { error: '表格新范围与透视输出重叠。' }
  }
  return { range }
}

/** Preserve omitted native flags when an unrelated design setting changes. */
export function sheetTableFilterButtonChanges(table: Pick<SheetTableModel, 'showAutoFilter' | 'columns'>,
  showAutoFilter: boolean, visible: Readonly<Record<string, boolean>>) {
  const columns = Object.fromEntries(table.columns.flatMap(column => {
    const next = visible[column.id]
    return typeof next === 'boolean' && next !== (column.showFilterButton !== false) ? [[column.id, next] as const] : []
  }))
  const changed = showAutoFilter !== (table.showAutoFilter !== false)
  if (!changed && !Object.keys(columns).length) return undefined
  return { ...(changed ? { showAutoFilter } : {}), columns }
}
