/** Formula coercion, reference semantics and errors stay in the AST evaluator.
 * This protocol contains already coerced finite numeric blocks, in row order. */
export type FormulaNumericOperation = 'multiply' | 'inverse' | 'determinant' | 'leastSquares' | 'moments' | 'pairedMoments' | 'sort' | 'frequencies'
export interface FormulaNumericParams {
  operation: FormulaNumericOperation
  rows: number
  columns: number
  rightColumns: number
  constant: boolean
}
export interface FormulaNumericTask {
  kind: 'formulaNumeric'
  left: Float64Array
  right: Float64Array
  params: FormulaNumericParams
}
export interface FormulaNumericOutput {
  kind: 'formulaNumeric'
  values: Float64Array
  /** 0=success, 1=singular/zero rank, 2=numeric overflow. */
  status: 0 | 1 | 2
}
export const FORMULA_NUMERIC_OPERATIONS: readonly FormulaNumericOperation[] = [
  'multiply', 'inverse', 'determinant', 'leastSquares', 'moments', 'pairedMoments', 'sort', 'frequencies',
]
export function formulaNumericLengths(params: FormulaNumericParams): { left: number; right: number; output: number; scratch: number } {
  const { rows, columns, rightColumns, operation } = params
  const size = columns + Number(params.constant)
  if (operation === 'multiply') return { left: rows * columns, right: columns * rightColumns, output: rows * rightColumns, scratch: 0 }
  if (operation === 'inverse' || operation === 'determinant') return { left: rows * rows, right: 0,
    output: operation === 'inverse' ? rows * rows : 1, scratch: rows * rows * 8 }
  if (operation === 'leastSquares') return { left: rows * columns, right: rows, output: 2 * size + 6,
    scratch: rows * size * 8 + size * size * 16 + size * 60 }
  // One dictionary index per authorized, non-empty value. One count per distinct key.
  if (operation === 'frequencies') return { left: rows, right: 0, output: columns, scratch: 0 }
  if (operation === 'pairedMoments') return { left: rows, right: rows, output: 6, scratch: 0 }
  return { left: rows, right: 0, output: operation === 'sort' ? rows : 8, scratch: operation === 'sort' ? rows * 8 : 0 }
}
