import type { WorkbookModel } from '../../domain/model.ts'
import type { FormulaCellAddress } from '../formula/formula-types.ts'
import { goalSeekCells, goalSeekTrialCell, goalSeekCellRange } from './sheet-goal-seek-model.ts'
import { solverCellKey, validateSolverOptions, type SolverOptions } from '../../compute/solver-protocol.ts'
import { readChartSheet } from '../charts/chart-sheet-model.ts'

export function solverReadAddresses(options: SolverOptions): FormulaCellAddress[] {
  const addresses = [options.objective, ...options.changingCells, ...options.constraints.flatMap(entry =>
    typeof entry.right === 'number' ? [entry.left] : [entry.left, entry.right])]
  return [...new Map(addresses.map(cell => [solverCellKey(cell), cell])).values()]
}
export function solverCells(workbook: WorkbookModel, options: SolverOptions) {
  validateSolverOptions(options)
  const changing = options.changingCells.map(cell => goalSeekCells(workbook, { formulaCell: options.objective,
    changingCell: cell, targetValue: 0, tolerance: 1e-6, maxIterations: 1 }))
  for (const cell of solverReadAddresses(options)) {
    const sheet = workbook.sheets.find(sheet => sheet.id === cell.sheetId)
    if (!sheet || readChartSheet(sheet) || cell.row >= (sheet.rowCount ?? 1_048_576) || cell.column >= (sheet.columnCount ?? 16_384)
      || sheet.mergedRanges.some(range => cell.row >= range.startRow && cell.row <= range.endRow && cell.column >= range.startCol
        && cell.column <= range.endCol && (cell.row !== range.startRow || cell.column !== range.startCol))) throw new RangeError('规划求解引用超出工作表或指向合并区域的非首格。')
  }
  return changing
}
/** Reuse author sheets while isolating all changing cell dictionaries. */
export function solverTrialWorkbook(workbook: WorkbookModel, options: SolverOptions, values: readonly number[]): WorkbookModel {
  if (values.length !== options.changingCells.length || !values.every(Number.isFinite)) throw new TypeError('求解试值无效。')
  const bySheet = new Map<string, Array<{ address: FormulaCellAddress; value: number }>>()
  options.changingCells.forEach((address, index) => {
    const entries = bySheet.get(address.sheetId) ?? []; entries.push({ address, value: values[index]! }); bySheet.set(address.sheetId, entries)
  })
  return { ...workbook, sheets: workbook.sheets.map(sheet => {
    const entries = bySheet.get(sheet.id); if (!entries) return sheet
    const cells = { ...sheet.cells }
    for (const { address, value } of entries) { const key = `${address.row}:${address.column}`; cells[key] = goalSeekTrialCell(cells[key], address, value) }
    return { ...sheet, cells }
  }) }
}
export { goalSeekCellRange as solverCellRange }
