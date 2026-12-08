import { computed, type ComputedRef } from 'vue'
import { sheetViewCellAt, type ExcelCellView, type ExcelSheetView } from '../../services/excelViewAdapter.ts'

/** ONLYOFFICE sdkjs 9d213886, cell/view/WorksheetView.js caches cell presentation
 * across scrolling and clears changed ranges (_cleanCache). Here computed reads
 * track actual cell/default/axis/table/theme dependencies, including in-place
 * edits in standalone hosts. A bounded cache belongs to one Canvas instance.
 * Returned cells are borrowed presentation data; callers must not mutate them. */
export function createSheetCellPresentationReader(sheet: () => ExcelSheetView, capacity = 4096) {
  const cells = new Map<string, ComputedRef<ExcelCellView>>()
  let owner: ExcelSheetView | undefined
  return (row: number, column: number): ExcelCellView => {
    const current = sheet()
    if (current !== owner) { cells.clear(); owner = current }
    const key = `${row}:${column}`
    let cell = cells.get(key)
    if (!cell) {
      if (cells.size >= capacity) cells.delete(cells.keys().next().value!)
      cell = computed(() => sheetViewCellAt(current, row, column))
      cells.set(key, cell)
    }
    return cell.value
  }
}
