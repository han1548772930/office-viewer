import type { CellRange } from '../../domain/model.ts'
import { iterateSheetCommandRangeIndex, sheetCommandRangeIndexIntersections, type SheetRangeIndexNode } from '../sheet-workbench/sheet-range-command.ts'
import { drainSheetRangePlan } from '../sheet-workbench/sheet-range-execution.ts'
import { formulaError, isFormulaError, type FormulaArrayResult, type FormulaPresentation, type FormulaValue } from './formula-types.ts'

interface FormulaCell { formula?: string | null; metadata?: Record<string, unknown> | null }
export interface FixedFormulaSize { rows: number; columns: number }

/** Unclassified native arrays retain their physical region without asserting CSE semantics. */
export function readUnresolvedFormulaArraySize(cell: FormulaCell | undefined): FixedFormulaSize | undefined {
  const marker = cell?.metadata?.unresolvedNativeFormula as { type?: string; formula?: string; footprint?: Partial<FixedFormulaSize> } | undefined
  const size = marker?.footprint
  if (!cell?.formula || marker?.type !== 'array' || marker.formula !== cell.formula || !size
    || typeof size.rows !== 'number' || typeof size.columns !== 'number' || !Number.isSafeInteger(size.rows) || !Number.isSafeInteger(size.columns)
    || size.rows < 1 || size.columns < 1 || size.rows > 1_048_576 || size.columns > 16_384) return undefined
  return { rows: size.rows, columns: size.columns }
}

export function protectedFormulaArrayRange(cell: FormulaCell | undefined, row: number, col: number): CellRange | undefined {
  const size = readFixedFormulaSize(cell) ?? readUnresolvedFormulaArraySize(cell)
  if (!size || row + size.rows > 1_048_576 || col + size.columns > 16_384) return undefined
  return { startRow: row, endRow: row + size.rows - 1, startCol: col, endCol: col + size.columns - 1 }
}

export function isNativeArrayFormula(cell: FormulaCell | undefined): boolean {
  const marker = cell?.metadata?.nativeFormula as { type?: string; formula?: string } | undefined
  return Boolean(cell?.formula && marker?.type === 'array' && marker.formula === cell.formula)
}

export function isNativeDynamicArrayFormula(cell: FormulaCell | undefined): boolean {
  if (!isNativeArrayFormula(cell)) return false
  const marker = cell?.metadata?.nativeFormula as { dynamic?: { collapsed?: unknown } } | undefined
  return typeof marker?.dynamic?.collapsed === 'boolean'
}

export function isNativeFixedArrayFormula(cell: FormulaCell | undefined): boolean {
  return isNativeArrayFormula(cell) && !isNativeDynamicArrayFormula(cell)
}

/** A native CSE footprint follows its anchor through row/column and clipboard moves. */
export function readFixedFormulaSize(cell: FormulaCell | undefined): FixedFormulaSize | undefined {
  if (!cell?.formula || isNativeDynamicArrayFormula(cell)) return undefined
  const marker = cell.metadata?.nativeFormula as { type?: string; formula?: string; fixed?: Partial<FixedFormulaSize> } | undefined
  const size = marker?.fixed
  if (marker?.type !== 'array' || marker.formula !== cell.formula || !size || typeof size.rows !== 'number' || typeof size.columns !== 'number'
    || !Number.isSafeInteger(size.rows) || !Number.isSafeInteger(size.columns) || size.rows < 1 || size.columns < 1
    || size.rows > 1_048_576 || size.columns > 16_384 || size.rows * size.columns === 1) return undefined
  return { rows: size.rows, columns: size.columns }
}

export function fixedFormulaRange(cell: FormulaCell | undefined, row: number, col: number): CellRange | undefined {
  const size = readFixedFormulaSize(cell)
  if (!size || row + size.rows > 1_048_576 || col + size.columns > 16_384) return undefined
  return { startRow: row, endRow: row + size.rows - 1, startCol: col, endCol: col + size.columns - 1 }
}

/** Pick an index over the owned output regions without materializing a cell per output. */
export function indexFixedFormulaRanges(ranges: readonly CellRange[]): SheetRangeIndexNode | undefined {
  const overlap = '固定数组公式的输出区域不能重叠。'
  const index = drainSheetRangePlan(iterateSheetCommandRangeIndex(ranges, overlap))
  for (const [owner, range] of ranges.entries()) {
    for (const other of sheetCommandRangeIndexIntersections(index, range)) if (other !== owner) throw new RangeError(overlap)
  }
  return index
}

/** Project an evaluation into the native CSE rectangle, without converting it to a dynamic spill. */
export function fitFixedFormulaResult(result: FormulaValue | FormulaArrayResult, size: FixedFormulaSize): FormulaArrayResult {
  const { rows, columns } = size
  if (result === null || typeof result !== 'object' || isFormulaError(result)) {
    return { kind: 'array', rows, columns, values: Array<FormulaValue>(rows * columns).fill(result) }
  }
  if (result.rows === rows && result.columns === columns) return result
  const values: FormulaValue[] = [], presentations: Record<number, FormulaPresentation> = Object.create(null)
  const unavailable = formulaError('#N/A')
  for (let row = 0; row < rows; row++) for (let col = 0; col < columns; col++) {
    const fits = row < result.rows && col < result.columns, index = row * result.columns + col
    const presentation = fits ? result.presentations?.[index] : undefined
    if (presentation) presentations[values.length] = presentation
    values.push(fits ? result.values[index]! : unavailable)
  }
  return { kind: 'array', rows, columns, values, ...(Object.keys(presentations).length ? { presentations } : {}) }
}
