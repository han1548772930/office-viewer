import { SheetAxes, SheetAxisEditKinds } from '../../domain/sheet-axis-structure.ts'
import type { SheetTableModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { mapSheetCellShiftPosition, type SheetCellShiftEdit } from '../../domain/sheet-cell-shift.ts'
import { sheetTableAutoFilterRange, sheetTableDataRows } from '../sheet-tables/sheet-table-filter.ts'

/** Keep the header/first data row and all stable column identities attached to
 * the table. A row operation grows/contracts its bottom inside one column band. */
export function transformTargetSheetTableRows(table: SheetTableModel, edit: SheetCellShiftEdit): SheetTableModel {
  const first = table.range.startRow + Number(table.showHeaderRow), last = table.range.endRow - Number(table.showTotalsRow)
  if (edit.axis !== SheetAxes.Row || edit.bandStart !== table.range.startCol || edit.bandEnd !== table.range.endCol
    || edit.start < first || edit.start > last + Number(edit.kind === SheetAxisEditKinds.Insert)
    || edit.kind === SheetAxisEditKinds.Delete && edit.start + edit.count - 1 > last
    || table.columns.length !== table.range.endCol - table.range.startCol + 1) throw new RangeError('表格行移位范围与数据区不一致。')
  const endRow = table.range.endRow + (edit.kind === SheetAxisEditKinds.Insert ? edit.count : -edit.count)
  if (endRow < table.range.startRow || endRow >= 1_048_576) throw new RangeError('表格行操作须保留有效实体行且不超出Office行上限。')
  const next = cloneModel(table); next.range.endRow = endRow
  if (next.autoFilter) {
    next.autoFilter.range = sheetTableAutoFilterRange(next)
    const rows = sheetTableDataRows(next)
    next.autoFilter.filteredRows = table.autoFilter!.filteredRows.flatMap(row => {
      const mapped = mapSheetCellShiftPosition(row, table.range.startCol, edit)
      return mapped && mapped.row >= rows.startRow && mapped.row <= rows.endRow ? [mapped.row] : []
    })
  }
  return next
}
