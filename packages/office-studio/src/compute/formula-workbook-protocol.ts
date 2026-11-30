export const FORMULA_WORKBOOK_VERSION = 1 as const
export const FORMULA_CELL_STRIDE = 8
export const FORMULA_NO_STRING = 0xffff_ffff
/** Eight indices per cell: sheet, row, column, style, details, text value,
 * formula, display. Numeric/boolean values stay in the separate numeric block. */
export interface FormulaWorkbookSnapshot {
  version: typeof FORMULA_WORKBOOK_VERSION
  positions: Uint32Array
  values: Float64Array
  states: Uint8Array
  stringOffsets: Uint32Array
  stringBytes: Uint8Array
  metadataBytes: Uint8Array
}
export interface FormulaRecalculationParams {
  sourceCells: number
  previousCells: number
  maxCalculatedCells: number
  userId: string
  now: number
  randomSeed: number
  numberFormatLocale?: string
  customFunctions?: FormulaCustomFunctionDescriptor[]
  initialCalculation?: 'forced' | 'whenEmpty'
}
export interface FormulaRecalculationTask {
  kind: 'formulaRecalculation'
  snapshot: FormulaWorkbookSnapshot
  previous?: FormulaWorkbookSnapshot
  params: FormulaRecalculationParams
}
export interface FormulaRecalculationOutput {
  kind: 'formulaRecalculation'
  snapshot: FormulaWorkbookSnapshot
  /** Typed positions of recalculated cells, including newly derived cells. */
  calculatedPositions: Uint32Array
  /** Sparse graph/diagnostics only; large numeric data is never a control DTO. */
  detailsBytes: Uint8Array
  kernelCount: number
  /** Workbook envelope and dependency-details JSON operations only; excludes per-cell metadata/style JSON. */
  envelopeJsonConversions: number
}
export function formulaWorkbookViews(snapshot: FormulaWorkbookSnapshot) {
  return [snapshot.positions, snapshot.values, snapshot.states, snapshot.stringOffsets, snapshot.stringBytes, snapshot.metadataBytes]
}
export function formulaWorkbookByteLength(snapshot: FormulaWorkbookSnapshot): number {
  return formulaWorkbookViews(snapshot).reduce((total, view) => total + view.byteLength, 0)
}
import type { FormulaCustomFunctionDescriptor } from '../features/formula/formula-custom-runtime.ts'
