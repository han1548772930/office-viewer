import { isVisibleSheetGrid } from '../../sheet-workbench/sheet-worksheet-visibility.ts'
import type { PivotTableModel, WorkbookModel } from '../../../domain/model.ts'
import { assertPivotReportReadPermission } from './pivot-report-permissions.ts'
import { parseSheetA1Range, splitSheetA1Reference } from '../../sheet-workbench/sheet-a1-reference.ts'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../../sheet-protection/range-protection.ts'
import { pivotRangeAddress } from './pivot-panel-state.ts'
import type { PivotTableSourceInput } from './pivot-engine.ts'

/** Fixed 1.6.3 opens the report panel from the primary cell, not the selected rectangle. */
export function readSheetPivotTablePanelSelection(workbook: WorkbookModel, sheetId: string,
  primary: { row: number; column: number } | undefined, userId: string): PivotTableModel | undefined {
  const sheet = workbook.sheets.find(item => item.id === sheetId && isVisibleSheetGrid(item))
  if (!sheet || !primary || !Number.isSafeInteger(primary.row) || !Number.isSafeInteger(primary.column)
    || primary.row < 0 || primary.row >= (sheet.rowCount ?? 1_048_576) || primary.column < 0 || primary.column >= (sheet.columnCount ?? 16_384)) return
  const report = workbook.pivotTables?.find(item => {
    const range = item.outputRange
    if (item.anchor.unitId !== workbook.id || item.anchor.subUnitId !== sheetId) return false
    // An empty report has no materialized range until the first field is added.
    if (!range) return primary.row === item.anchor.row && primary.column === item.anchor.col
    return primary.row >= range.startRow && primary.row <= range.endRow && primary.column >= range.startCol && primary.column <= range.endCol
  })
  if (!report) return
  try { assertPivotReportReadPermission(workbook, report, userId); return report }
  catch { return }
}

export function sheetPivotTablePanelSourceReference(workbook: WorkbookModel, report: PivotTableModel): string {
  const sheet = workbook.sheets.find(item => item.id === report.source.subUnitId)
  if (!sheet) throw new Error('透视表的数据源工作表已被删除。')
  return `'${sheet.name.replaceAll("'", "''")}'!${pivotRangeAddress(report.source.range)}`
}
/** Advisory reference parsing; source rebinding and output preservation stay in the existing content command. */
export function prepareSheetPivotTablePanelSource(workbook: WorkbookModel, report: PivotTableModel, value: string,
  userId: string): PivotTableSourceInput {
  if (!workbook.id) throw new Error('工作簿没有稳定标识。')
  const split = splitSheetA1Reference(value), sheet = workbook.sheets.find(item => split.sheetName === undefined
    ? item.id === report.source.subUnitId : item.name === split.sheetName)
  if (!sheet || !isVisibleSheetGrid(sheet)) throw new Error('指定数据源工作表不可用。')
  const parsed = parseSheetA1Range(split.reference, sheet), range = { startRow: parsed.startRow, endRow: parsed.endRow,
    startCol: parsed.startColumn, endCol: parsed.endColumn }
  if (range.endRow <= range.startRow) throw new RangeError('数据源需要包含标题行和至少一行数据。')
  if (!canViewWorksheetProtection(sheet, userId) || !canViewProtectedRanges(sheet, [range], userId)) throw new Error('当前用户无法查看数据源范围。')
  if (!Object.values(sheet.cells).some(cell => cell.row >= range.startRow && cell.row <= range.endRow
    && cell.col >= range.startCol && cell.col <= range.endCol)) throw new RangeError('数据源范围为空。')
  return { unitId: workbook.id, subUnitId: sheet.id, sheetName: sheet.name,
    range: { startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol } }
}
