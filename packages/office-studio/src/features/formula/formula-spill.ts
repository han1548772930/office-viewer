import type { CellRange, SpreadsheetCell, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import type { FormulaArrayResult, FormulaCellAddress } from './formula-types.ts'

export interface FormulaSpillFootprint { version: 1; rows: number; columns: number }
export interface FormulaSpillOwner extends FormulaCellAddress { version: 1; rowOffset: number; columnOffset: number }
export function readFormulaSpillOwner(cell: { formula?: string | null; metadata?: Record<string, unknown> | null } | undefined): FormulaSpillOwner | undefined {
  const value = cell?.metadata?.formulaSpillOwner as Partial<FormulaSpillOwner> | undefined
  return value?.version === 1 && typeof value.sheetId === 'string' && Number.isSafeInteger(value.row) && Number.isSafeInteger(value.column)
    && Number.isSafeInteger(value.rowOffset) && Number.isSafeInteger(value.columnOffset) && value.row! >= 0 && value.column! >= 0
    && value.rowOffset! >= 0 && value.columnOffset! >= 0 && !cell?.formula ? value as FormulaSpillOwner : undefined
}
/** Ownership is meaningful only at the exact output coordinate. Raw markers
 * remain available for dropping obsolete cache payloads during recalculation. */
export function spillOwnerAt(sheet: SpreadsheetSheet, row: number, column: number): FormulaSpillOwner | undefined {
  const owner = readFormulaSpillOwner(sheet.cells[`${row}:${column}`])
  if (!owner || owner.sheetId !== sheet.id || owner.rowOffset === 0 && owner.columnOffset === 0
    || owner.row + owner.rowOffset !== row || owner.column + owner.columnOffset !== column
    || row >= 1_048_576 || column >= 16_384) return undefined
  return sheet.cells[`${owner.row}:${owner.column}`]?.formula ? owner : undefined
}
export function readFormulaSpill(cell: { metadata?: Record<string, unknown> | null } | undefined): FormulaSpillFootprint | undefined {
  const value = cell?.metadata?.formulaSpill as Partial<FormulaSpillFootprint> | undefined
  return value?.version === 1 && Number.isSafeInteger(value.rows) && Number.isSafeInteger(value.columns) && value.rows! > 0 && value.columns! > 0
    ? value as FormulaSpillFootprint : undefined
}
export function formulaSpillRange(owner: Pick<FormulaCellAddress, 'row' | 'column'>, array: Pick<FormulaArrayResult, 'rows' | 'columns'>): CellRange {
  return { startRow: owner.row, startCol: owner.column, endRow: owner.row + array.rows - 1, endCol: owner.column + array.columns - 1 }
}
export const formulaSpillRangesIntersect = (left: CellRange, right: CellRange) => left.startRow <= right.endRow && left.endRow >= right.startRow
  && left.startCol <= right.endCol && left.endCol >= right.startCol
export function formulaSpillBlocked(workbook: WorkbookModel, sheet: SpreadsheetSheet, owner: FormulaCellAddress, array: FormulaArrayResult,
  canSpill?: (sheet: SpreadsheetSheet, range: CellRange) => boolean): boolean {
  const range = formulaSpillRange(owner, array)
  if (range.endRow >= 1_048_576 || range.endCol >= 16_384 || canSpill?.(sheet, range) === false) return true
  if (sheet.mergedRanges.some(merge => formulaSpillRangesIntersect(range, merge)) || workbook.tables?.some(table => table.sheetId === sheet.id && formulaSpillRangesIntersect(range, table.range))) return true
  for (const cell of Object.values(sheet.cells)) {
    if (cell.row < range.startRow || cell.row > range.endRow || cell.col < range.startCol || cell.col > range.endCol
      || cell.row === owner.row && cell.col === owner.column) continue
    const derived = readFormulaSpillOwner(cell)
    // Old calculated children are replaced atomically; current calculated footprints
    // are checked by the evaluator rather than treating stale cache values as author blockers.
    if (derived) continue
    if (cell.formula || cell.value !== null && cell.value !== '' || cell.richText || cell.image) return true
  }
  return false
}
/** Preserve author styles and independent annotations when a calculated footprint shrinks. */
export function clearFormulaSpillCell(cell: SpreadsheetCell): SpreadsheetCell {
  const metadata = { ...cell.metadata }
  delete metadata.formulaSpillOwner; delete metadata.formulaSpillBlocked; delete metadata.formulaError
  delete metadata.formulaHyperlink; delete metadata.formulaImage; delete metadata.formulaPresentation
  return { ...cell, value: null, display: '', dataType: 'empty', cachedDataType: undefined,
    metadata: Object.keys(metadata).length ? metadata : undefined }
}
/** Persistence adapters can omit derived content without discarding author formatting. */
export function formulaAuthorCell(cell: SpreadsheetCell): SpreadsheetCell {
  return readFormulaSpillOwner(cell) ? clearFormulaSpillCell(cell) : cell
}
