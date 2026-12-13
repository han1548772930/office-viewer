import { ComputeError } from './errors.ts'
import { isRecord, COMPUTE_LIMITS } from './protocol.ts'
import { FORMULA_NUMERIC_OPERATIONS, formulaNumericLengths, type FormulaNumericParams, type FormulaNumericTask } from './formula-numeric-protocol.ts'

export function validFormulaNumericParams(value: unknown): value is FormulaNumericParams {
  if (!isRecord(value) || !FORMULA_NUMERIC_OPERATIONS.includes(value.operation as FormulaNumericParams['operation'])
    || typeof value.constant !== 'boolean' || Object.keys(value).some(key => !['operation', 'rows', 'columns', 'rightColumns', 'constant'].includes(key))) return false
  for (const key of ['rows', 'columns', 'rightColumns']) if (!Number.isSafeInteger(value[key]) || Number(value[key]) < 0 || Number(value[key]) > COMPUTE_LIMITS.maxElements) return false
  const params = value as unknown as FormulaNumericParams
  if (!params.rows || params.operation === 'multiply' && (!params.columns || !params.rightColumns)
    || params.operation === 'frequencies' && (!params.columns || params.columns > params.rows || params.constant || params.rightColumns !== 0)
    || params.operation === 'leastSquares' && !params.columns && !params.constant
    || (params.operation === 'inverse' || params.operation === 'determinant') && params.columns !== params.rows) return false
  const lengths = formulaNumericLengths(params)
  return [lengths.left, lengths.right, lengths.output, lengths.scratch].every(Number.isSafeInteger)
    && lengths.left <= COMPUTE_LIMITS.maxElements && lengths.right <= COMPUTE_LIMITS.maxElements && lengths.output <= COMPUTE_LIMITS.maxElements
}
export function estimateFormulaNumericMemory(params: FormulaNumericParams) {
  const lengths = formulaNumericLengths(params), inputBytes = 8 * (lengths.left + lengths.right), outputBytes = 8 * lengths.output
  return { inputBytes, outputBytes, estimatedPeakBytes: inputBytes * 2 + outputBytes * 2 + lengths.scratch + 8 * 1024 * 1024 }
}
export function validateFormulaNumericTask(value: unknown): asserts value is FormulaNumericTask {
  if (!isRecord(value) || value.kind !== 'formulaNumeric' || !(value.left instanceof Float64Array) || !(value.right instanceof Float64Array)
    || !validFormulaNumericParams(value.params)) throw new ComputeError('COMPUTE_INVALID_INPUT', '公式数值任务的操作或维度无效')
  const lengths = formulaNumericLengths(value.params)
  if (value.left.length !== lengths.left || value.right.length !== lengths.right) throw new ComputeError('COMPUTE_INVALID_INPUT', '公式数值块与维度不一致')
}
