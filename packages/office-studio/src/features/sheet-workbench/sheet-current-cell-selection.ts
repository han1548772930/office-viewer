import type { CellRange, SpreadsheetSheet } from '../../domain/model.ts'
import { sheetRangeContainsCell, sheetRangesEqual } from './sheet-range-command.ts'
import { normalizeSheetSelection, type SheetSelectionState } from './sheet-selection.ts'

/** Pass current only when the workbook and worksheet are currently active. Selection publication stays an operation. */
export function planSheetCurrentCellSelection(sheet: Pick<SpreadsheetSheet, 'rowCount' | 'columnCount' | 'mergedRanges'>,
  range: CellRange, current?: SheetSelectionState): SheetSelectionState {
  const requested = normalizeSheetSelection([{
    startRow: range.startRow, endRow: range.endRow, startCol: range.startCol, endCol: range.endCol,
  }], sheet).ranges[0]!
  const merged = sheet.mergedRanges.find(candidate => sheetRangeContainsCell(candidate, requested.startRow, requested.startCol))
  if (merged ? !sheetRangesEqual(merged, requested) : requested.startRow !== requested.endRow || requested.startCol !== requested.endCol) {
    throw new RangeError('目标范围必须是单个单元格或完整合并单元格。')
  }
  const active = current ? normalizeSheetSelection(current.ranges, sheet, current).ranges[current.activeRangeIndex] : undefined
  const selected = active && active.startRow <= requested.startRow && active.endRow >= requested.endRow
    && active.startCol <= requested.startCol && active.endCol >= requested.endCol ? active : requested
  // Fixed SetSelectionsOperation sends a single active rectangle, even when the previous selection was disjoint.
  return normalizeSheetSelection([selected], sheet, {
    activeRangeIndex: 0, primary: { row: requested.startRow, column: requested.startCol },
  })
}
