import { createBlankWorkbook, type WorkbookModel } from '../domain/model.ts'
import type { SheetClipboardSnapshot } from '../features/sheet-workbench/sheet-clipboard-types.ts'
export function clipboardCellsWorkbook(clipboard: SheetClipboardSnapshot): WorkbookModel {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]!
  workbook.id = 'sheet-range-clipboard'; sheet.id = 'clipboard'; sheet.cells = clipboard.cells
  sheet.rowCount = clipboard.rows.length; sheet.columnCount = clipboard.columns.length
  return workbook
}
