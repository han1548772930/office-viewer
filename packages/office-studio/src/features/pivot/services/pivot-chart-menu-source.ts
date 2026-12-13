import { isVisibleSheetGrid } from '../../sheet-workbench/sheet-worksheet-visibility.ts'
import type { CellRange, PivotTableModel, WorkbookModel } from '../../../domain/model.ts'
import type { PivotTableSourceInput } from './pivot-engine.ts'

export interface PivotChartMenuSelection {
  ranges: readonly CellRange[]
  primary?: { row: number; column: number }
}

export interface PivotChartMenuSource {
  range: CellRange
  sourceRangeInfo: PivotTableSourceInput
  pivotTable?: PivotTableModel
}

/** The fixed menu uses the last selected range and its primary cell, independently
 * of the currently selected drawing or the selection's bounding rectangle. */
export function readPivotChartMenuSource(workbook: WorkbookModel, sheetId: string,
  selection: PivotChartMenuSelection): PivotChartMenuSource | undefined {
  const sheet = workbook.sheets.find(item => item.id === sheetId), last = selection.ranges.at(-1)
  if (!workbook.id || !sheet || !isVisibleSheetGrid(sheet) || !last) return undefined
  const range: CellRange = { startRow: last.startRow, endRow: last.endRow, startCol: last.startCol, endCol: last.endCol }
  const row = selection.primary?.row ?? range.startRow, col = selection.primary?.column ?? range.startCol
  const pivotTable = workbook.pivotTables?.find(pivot => {
    const output = pivot.outputRange
    return pivot.anchor.subUnitId === sheetId && output && row >= output.startRow && row <= output.endRow
      && col >= output.startCol && col <= output.endCol
  })
  return { range, sourceRangeInfo: { unitId: workbook.id, subUnitId: sheetId, sheetName: sheet.name,
    range: { startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol } }, pivotTable }
}
