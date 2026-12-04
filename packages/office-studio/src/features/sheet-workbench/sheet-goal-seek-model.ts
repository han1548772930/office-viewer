import { createCell, type CellRange, type SpreadsheetCell, type WorkbookModel } from '../../domain/model.ts'
import type { FormulaCellAddress } from '../formula/formula-types.ts'
import type { GoalSeekOptions } from '../../compute/goal-seek-protocol.ts'
import { validateGoalSeekOptions } from '../../compute/goal-seek-protocol.ts'
import { assertFormulaSpillContentEdit } from './sheet-formula-spill-protection.ts'
import { readChartSheet } from '../charts/chart-sheet-model.ts'

export function goalSeekCellRange(cell: FormulaCellAddress): CellRange {
  return { startRow: cell.row, endRow: cell.row, startCol: cell.column, endCol: cell.column }
}
/** Transient evaluator input, never persisted as an author edit. */
export function goalSeekTrialCell(cell: SpreadsheetCell | undefined, address: FormulaCellAddress, value: number): SpreadsheetCell {
  const metadata = { ...cell?.metadata }
  for (const key of ['formulaError', 'publicTableValueNull', 'publicTableValueMissing', 'publicBody']) delete metadata[key]
  return { ...(cell ?? createCell(address.row, address.column)), value, formula: null, display: String(value),
    dataType: 'number', cachedDataType: undefined, richText: undefined, image: undefined, metadata }
}
/** The author cell is changed only when the command accepts the result. */
export function goalSeekCells(workbook: WorkbookModel, options: GoalSeekOptions) {
  validateGoalSeekOptions(options)
  const formulaSheet = workbook.sheets.find(sheet => sheet.id === options.formulaCell.sheetId)
  const changingSheet = workbook.sheets.find(sheet => sheet.id === options.changingCell.sheetId)
  if (!formulaSheet || !changingSheet || readChartSheet(formulaSheet) || readChartSheet(changingSheet)) throw new RangeError('单变量求解需要普通工作表。')
  for (const [sheet, address] of [[formulaSheet, options.formulaCell], [changingSheet, options.changingCell]] as const) {
    if (address.row >= (sheet.rowCount ?? 1_048_576) || address.column >= (sheet.columnCount ?? 16_384)
      || sheet.mergedRanges.some(range => address.row >= range.startRow && address.row <= range.endRow
        && address.column >= range.startCol && address.column <= range.endCol && (address.row !== range.startRow || address.column !== range.startCol))) {
      throw new RangeError('目标位置超出工作表或属于合并单元格的非首格。')
    }
  }
  const formulaKey = `${options.formulaCell.row}:${options.formulaCell.column}`, changingKey = `${options.changingCell.row}:${options.changingCell.column}`
  const formula = formulaSheet.cells[formulaKey]?.formula, changing = changingSheet.cells[changingKey]
  if (!formula || formulaSheet === changingSheet && formulaKey === changingKey) throw new TypeError('目标格必须包含公式，且与可变格不同。')
  if (changing?.formula || changing?.value !== undefined && changing.value !== null && changing.value !== ''
    && (typeof changing.value !== 'number' || !Number.isFinite(changing.value))) throw new TypeError('可变格必须是有限数值或空白。')
  assertFormulaSpillContentEdit(changingSheet, [goalSeekCellRange(options.changingCell)])
  return { formulaSheet, changingSheet, formulaKey, changingKey, formula, changing, initialValue: typeof changing?.value === 'number' ? changing.value : 0 }
}
