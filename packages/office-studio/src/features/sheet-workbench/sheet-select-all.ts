import type { CellRange, SheetTableModel, SpreadsheetSheet } from '../../domain/model.ts'
import { sheetRangesEqual } from './sheet-range-command.ts'
import { expandSheetContinuousRange } from './sheet-continuous-range.ts'
import type { SheetSelectionRange } from './sheet-selection.ts'

export const SHEET_SELECT_ALL_COMMAND = 'sheet.command.select-all'
export interface SheetSelectAllOptions { expandToGapFirst?: boolean; loop?: boolean }
export interface SheetSelectAllState { range: SheetSelectionRange; primary: { row: number; column: number } }
export interface SheetSelectAllCycle { initial: SheetSelectAllState; last: SheetSelectAllState }

function copy(state: SheetSelectAllState): SheetSelectAllState {
  return { range: { ...state.range }, primary: { ...state.primary } }
}

/** The table interceptor consumes the incoming range, before continuous-region expansion. */
export function sheetTableSelectAllRange(tables: readonly SheetTableModel[], sheetId: string, selected: CellRange): CellRange | undefined {
  const table = tables.find(item => item.sheetId === sheetId && item.range.startRow <= selected.startRow
    && item.range.endRow >= selected.endRow && item.range.startCol <= selected.startCol && item.range.endCol >= selected.endCol)
  if (!table || sheetRangesEqual(table.range, selected)) return
  // A headerless table has no row to skip. Totals are part of the selected rectangle.
  const body = { ...table.range, startRow: table.range.startRow + (table.showHeaderRow === false ? 0 : 1) }
  return body.startRow > body.endRow || sheetRangesEqual(body, selected) ? { ...table.range } : body
}

export function nextSheetSelectAll(sheet: Pick<SpreadsheetSheet, 'id' | 'cells' | 'mergedRanges' | 'rowCount' | 'columnCount'>,
  tables: readonly SheetTableModel[], current: SheetSelectAllState, previous?: SheetSelectAllCycle,
  options: SheetSelectAllOptions = { expandToGapFirst: true, loop: false }): SheetSelectAllCycle | undefined {
  const whole = { startRow: 0, endRow: (sheet.rowCount ?? 1_048_576) - 1, startCol: 0, endCol: (sheet.columnCount ?? 16_384) - 1 }
  const continued = previous && sheetRangesEqual(previous.last.range, current.range)
    && previous.last.primary.row === current.primary.row && previous.last.primary.column === current.primary.column
  const initial = copy(continued ? previous.initial : current)
  if (sheetRangesEqual(whole, current.range)) {
    if (!options.loop || !continued || sheetRangesEqual(initial.range, whole)) return
    return { initial, last: copy(initial) }
  }
  const tableRange = sheetTableSelectAllRange(tables, sheet.id, current.range)
  if (tableRange) return { initial, last: { range: tableRange, primary: { row: tableRange.startRow, column: tableRange.startCol } } }
  const region = options.expandToGapFirst ? expandSheetContinuousRange(sheet, current.range) : whole
  return { initial, last: { range: sheetRangesEqual(region, current.range) ? whole : region, primary: { ...current.primary } } }
}
