import type { FormulaRecalculationParams, FormulaWorkbookSnapshot } from './formula-workbook-protocol.ts'
import type { FormulaValueBuffer } from './formula-value-buffer.ts'
export interface FormulaBatchTask {
  kind: 'formulaBatch'
  snapshot: FormulaWorkbookSnapshot
  /** stride 3: real sheet index, row and column for every expression. */
  positions: Uint32Array
  formulas: FormulaValueBuffer
  params: FormulaRecalculationParams & { expressionCount: number }
}
export interface FormulaBatchOutput {
  kind: 'formulaBatch'
  /** stride 5: value start, rows, columns, array flag, valid-expression flag.
   * Invalid syntax has five zeroes and becomes a public null result. */
  positions: Uint32Array
  data: FormulaValueBuffer
  kernelCount: number
}
