import type { FormulaRecalculationParams, FormulaWorkbookSnapshot } from './formula-workbook-protocol.ts'
import type { FormulaValueBuffer } from './formula-value-buffer.ts'
/** At most one wizard function and 255 argument slots. Arguments share the
 * function's evaluation; their standalone strings are fallback input only. */
export interface FormulaBatchArgumentPreview {
  functionExpression: number
  arguments: Array<{ expression: number; argument: number }>
  maxSampleCells: number
}
export interface FormulaBatchArgumentPreviewState {
  kind: 'value' | 'binding' | 'function' | 'unevaluated' | 'invalid'
  rows?: number
  columns?: number
  truncated?: boolean
}
export interface FormulaBatchTask {
  kind: 'formulaBatch'
  snapshot: FormulaWorkbookSnapshot
  /** stride 3: real sheet index, row and column for every expression. */
  positions: Uint32Array
  formulas: FormulaValueBuffer
  params: FormulaRecalculationParams & { expressionCount: number; argumentPreview?: FormulaBatchArgumentPreview }
}
export interface FormulaBatchOutput {
  kind: 'formulaBatch'
  /** stride 5: value start, rows, columns, array flag, valid-expression flag.
   * Invalid syntax has five zeroes and becomes a public null result. A wizard
   * argument that was not evaluated also has zeroes and an explicit state. */
  positions: Uint32Array
  data: FormulaValueBuffer
  kernelCount: number
  /** Small, bounded control DTO in the same order as argumentPreview.arguments.
   * Sampled values use the ordinary output slices; no extra bulk buffers. */
  argumentPreview?: FormulaBatchArgumentPreviewState[]
}
