import { isVisibleSheetGrid } from '../../sheet-workbench/sheet-worksheet-visibility.ts'
import type { CellRange, SpreadsheetSheet, WorkbookModel } from '../../../domain/model.ts'
import { canEditProtectedRanges, canEditWorksheetProtection, canViewProtectedRanges, canViewWorksheetProtection } from '../../sheet-protection/range-protection.ts'
import { parseSheetA1Range, splitSheetA1Reference } from '../../sheet-workbench/sheet-a1-reference.ts'
import { pivotRangeAddress } from './pivot-panel-state.ts'

export type SheetPivotTableRangeField = 'sourceReference' | 'positionReference'

function availableSheet(workbook: WorkbookModel, sheetId: string): SpreadsheetSheet | undefined {
  return workbook.sheets.find(sheet => sheet.id === sheetId && isVisibleSheetGrid(sheet))
}
function boundedRange(sheet: SpreadsheetSheet, range: CellRange): boolean {
  return [range.startRow, range.endRow, range.startCol, range.endCol].every(Number.isSafeInteger)
    && range.startRow >= 0 && range.startCol >= 0 && range.endRow >= range.startRow && range.endCol >= range.startCol
    && range.endRow < (sheet.rowCount ?? 1_048_576) && range.endCol < (sheet.columnCount ?? 16_384)
}
export function canPickSheetPivotTableRange(workbook: WorkbookModel, sheetId: string, range: CellRange,
  field: SheetPivotTableRangeField, userId: string): boolean {
  const sheet = availableSheet(workbook, sheetId)
  if (!sheet || !boundedRange(sheet, range) || !canViewWorksheetProtection(sheet, userId)
    || !canViewProtectedRanges(sheet, [range], userId)) return false
  if (field === 'sourceReference') return true
  const anchor = { startRow: range.startRow, endRow: range.startRow, startCol: range.startCol, endCol: range.startCol }
  return canEditWorksheetProtection(sheet, userId) && canEditProtectedRanges(sheet, [anchor], userId)
}

/** A selector owns a single visual range; it never writes the workbook selection. */
export function sheetPivotTablePickedReference(workbook: WorkbookModel, sheetId: string, range: CellRange,
  field: SheetPivotTableRangeField, userId: string): string {
  if (!canPickSheetPivotTableRange(workbook, sheetId, range, field, userId)) throw new Error('当前范围不能用于透视表来源或放置位置。')
  const sheet = availableSheet(workbook, sheetId)!
  return "'" + sheet.name.replaceAll("'", "''") + "'!" + pivotRangeAddress(range)
}
export function sheetPivotTableRangeGuide(workbook: WorkbookModel, sheetId: string, text: string,
  field: SheetPivotTableRangeField, userId: string): CellRange | undefined {
  try {
    const split = splitSheetA1Reference(text), sheet = availableSheet(workbook, sheetId)
    if (!sheet || split.sheetName !== undefined && split.sheetName !== sheet.name) return
    const parsed = parseSheetA1Range(split.reference, sheet), range = { startRow: parsed.startRow, endRow: parsed.endRow,
      startCol: parsed.startColumn, endCol: parsed.endColumn }
    return canPickSheetPivotTableRange(workbook, sheetId, range, field, userId) ? range : undefined
  } catch { return }
}
export function sheetPivotTableReferenceSheet(workbook: WorkbookModel, fallback: string, text: string): string {
  try {
    const split = splitSheetA1Reference(text)
    return workbook.sheets.find(sheet => (split.sheetName === undefined ? sheet.id === fallback : sheet.name === split.sheetName)
      && isVisibleSheetGrid(sheet))?.id ?? fallback
  } catch { return fallback }
}

/** Pin unqualified input to the temporary Canvas before it changes tabs or closes. */
export function qualifiedPivotPick(workbook: WorkbookModel, displayed: string, text: string, field: SheetPivotTableRangeField, userId: string): string | undefined {
  const sheetId = sheetPivotTableReferenceSheet(workbook, displayed, text)
  const range = sheetPivotTableRangeGuide(workbook, sheetId, text, field, userId)
  if (range) return sheetPivotTablePickedReference(workbook, sheetId, range, field, userId)
}
