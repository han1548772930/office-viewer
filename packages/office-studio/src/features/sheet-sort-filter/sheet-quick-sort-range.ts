import type { CellRange, SpreadsheetSheet } from '../../domain/model.ts'
import { assertSheetCommandRanges, sheetRangeContainsCell, sheetRangesEqual } from '../sheet-workbench/sheet-range-command.ts'
import { expandSheetDataRange } from './sheet-data-range.ts'

export interface SheetQuickSortRangePlan {
  sourceRange: CellRange
  expandedRange: CellRange
  range: CellRange
  requiresConfirmation: boolean
  hasHeader: boolean
}

/**
 * ONLYOFFICE Toolbar.onSortTypeCallback / SDK asc_sortCellsRangeExpand:
 * a cell uses its data region; a two-dimensional explicit selection remains explicit;
 * a partial column beside related columns asks before extending the selection.
 * Existing filter headers are authoritative, rather than guessed from displayed text.
 */
export function prepareSheetQuickSortRange(
  sheet: SpreadsheetSheet, source: CellRange, primary: { row: number; column: number }, extendSelection?: boolean,
): SheetQuickSortRangePlan {
  assertSheetCommandRanges([source])
  if (!Number.isSafeInteger(primary.row) || !Number.isSafeInteger(primary.column)
    || !sheetRangeContainsCell(source, primary.row, primary.column)) throw new RangeError('排序的活动单元格必须位于选区内。')
  if (extendSelection !== undefined && typeof extendSelection !== 'boolean') throw new TypeError('排序区域扩展参数必须是布尔值。')
  if (extendSelection === false) return { sourceRange: { ...source }, expandedRange: { ...source }, range: { ...source }, requiresConfirmation: false, hasHeader: false }
  const filter = sheet.autoFilter?.range
  const withinFilter = filter && source.startRow >= filter.startRow && source.endRow <= filter.endRow
    && source.startCol >= filter.startCol && source.endCol <= filter.endCol
  if (withinFilter) return { sourceRange: { ...source }, expandedRange: { ...filter }, range: { ...filter }, requiresConfirmation: false, hasHeader: true }
  const oneCell = source.startRow === source.endRow && source.startCol === source.endCol
  const explicitRectangle = source.startRow < source.endRow && source.startCol < source.endCol
  const expanded = explicitRectangle && extendSelection !== true ? { ...source } : expandSheetDataRange(sheet, source)
  const automatic = oneCell || extendSelection === true
  return { sourceRange: { ...source }, expandedRange: expanded, range: automatic ? { ...expanded } : { ...source }, hasHeader: false,
    requiresConfirmation: !automatic && !sheetRangesEqual(source, expanded)
      && (source.startCol !== expanded.startCol || source.endCol !== expanded.endCol) }
}
