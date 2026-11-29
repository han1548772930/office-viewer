import { formulaArray, MAX_FORMULA_ARRAY_CELLS, type FormulaMatrix } from './formula-array-runtime.ts'
import { formulaError, type FormulaValue } from './formula-types.ts'
import { failFormula, formulaArity, type FormulaFunctionContext, type FormulaFunctionResult } from './formula-function-context.ts'
import { formulaNumericValues } from './formula-numeric-functions.ts'

interface LeastSquares {
  coefficients: number[]; errors: number[]; rank: number; sse: number; ssr: number; r2: number; standardError: number; degrees: number; f: number
}
/** Pivoted modified Gram-Schmidt with a second orthogonalization pass.
 * Dependent predictor columns are retired and retain zero coefficients. */
export function formulaLeastSquares(x: number[][], y: number[], constant: boolean,
  context: Pick<FormulaFunctionContext, 'numericKernel'> = {}): LeastSquares {
  const rows = y.length, columns = x[0]?.length ?? 0, size = columns + Number(constant)
  if (!rows || !size || rows * size > MAX_FORMULA_ARRAY_CELLS || size * size > MAX_FORMULA_ARRAY_CELLS) failFormula('#NUM!')
  if (context.numericKernel) {
    const values = formulaNumericValues(context, { kind: 'formulaNumeric', left: Float64Array.from(x.flat()), right: Float64Array.from(y),
      params: { operation: 'leastSquares', rows, columns, rightColumns: 0, constant } }, () => { throw new Error('Missing formula numeric executor') })
    const [rank, sse, ssr, r2, standardError, degrees] = Array.from(values.subarray(size * 2)) as [number, number, number, number, number, number]
    return { coefficients: Array.from(values.subarray(0, size)), errors: Array.from(values.subarray(size, size * 2)), rank, sse, ssr, r2, standardError, degrees,
      f: degrees > 0 && rank > Number(constant) ? ssr / (rank - Number(constant)) / (sse / degrees) : NaN }
  }
  const vectors = Array.from({ length: size }, (_, column) => y.map((_value, row) => column < columns ? x[row]![column]! : 1))
  const permutation = Array.from({ length: size }, (_, column) => column), norms = vectors.map(vector => vector.reduce((length, value) => Math.hypot(length, value), 0)), originalScale = Math.max(...norms)
  const r = Array.from({ length: size }, () => Array<number>(size).fill(0)), projection = Array<number>(size).fill(0)
  let rank = size
  for (let step = 0; step < size; step++) {
    let pivot = step
    for (let column = step + 1; column < size; column++) if (norms[column]! > norms[pivot]!) pivot = column
    ;[vectors[step], vectors[pivot]] = [vectors[pivot]!, vectors[step]!]
    ;[norms[step], norms[pivot]] = [norms[pivot]!, norms[step]!]
    ;[permutation[step], permutation[pivot]] = [permutation[pivot]!, permutation[step]!]
    for (let earlier = 0; earlier < step; earlier++) [r[earlier]![step], r[earlier]![pivot]] = [r[earlier]![pivot]!, r[earlier]![step]!]
    const length = norms[step]!
    if (length <= Math.max(originalScale, 1) * Number.EPSILON * Math.max(rows, size) * 8) { rank = step; break }
    r[step]![step] = length
    const q = vectors[step]!.map(value => value / length)
    vectors[step] = q
    projection[step] = q.reduce((sum, value, row) => sum + value * y[row]!, 0)
    for (let column = step + 1; column < size; column++) {
      for (let repeat = 0; repeat < 2; repeat++) {
        const dot = q.reduce((sum, value, row) => sum + value * vectors[column]![row]!, 0)
        r[step]![column] = r[step]![column]! + dot
        for (let row = 0; row < rows; row++) vectors[column]![row] = vectors[column]![row]! - dot * q[row]!
      }
      norms[column] = vectors[column]!.reduce((length, value) => Math.hypot(length, value), 0)
    }
  }
  if (!rank) failFormula('#DIV/0!')
  const pivotCoefficients = Array<number>(size).fill(0)
  for (let row = rank - 1; row >= 0; row--) pivotCoefficients[row] = (projection[row]! - r[row]!.slice(row + 1, rank)
    .reduce((sum, value, index) => sum + value * pivotCoefficients[row + index + 1]!, 0)) / r[row]![row]!
  const coefficients = Array<number>(size).fill(0)
  permutation.forEach((column, index) => { coefficients[column] = pivotCoefficients[index]! })
  const average = constant ? y.reduce((average, value, index) => average + (value - average) / (index + 1), 0) : 0
  const sst = y.reduce((sum, value) => sum + (value - average) ** 2, 0)
  const sse = y.reduce((sum, value, row) => {
    const prediction = x[row]!.reduce((total, predictor, column) => total + predictor * coefficients[column]!, constant ? coefficients[columns]! : 0)
    return sum + (value - prediction) ** 2
  }, 0), degrees = rows - rank, ssr = Math.max(0, sst - sse), variance = degrees > 0 ? sse / degrees : 0
  const inverse = Array.from({ length: rank }, () => Array<number>(rank).fill(0))
  for (let column = 0; column < rank; column++) for (let row = rank - 1; row >= 0; row--) {
    inverse[row]![column] = (Number(row === column) - r[row]!.slice(row + 1, rank).reduce((sum, value, index) => sum + value * inverse[row + index + 1]![column]!, 0)) / r[row]![row]!
  }
  const errors = Array<number>(size).fill(0)
  for (let row = 0; row < rank; row++) errors[permutation[row]!] = Math.sqrt(variance * inverse[row]!.reduce((sum, value) => sum + value * value, 0))
  return { coefficients, errors, rank, sse, ssr, degrees, r2: sst === 0 ? 1 : 1 - sse / sst, standardError: Math.sqrt(variance), f: degrees > 0 && rank > Number(constant) ? ssr / (rank - Number(constant)) / variance : NaN }
}
function predictors(context: FormulaFunctionContext, matrix: FormulaMatrix, observations: number, horizontal: boolean): number[][] {
  if (horizontal ? matrix.columns !== observations : matrix.rows !== observations) failFormula('#REF!')
  const columns = horizontal ? matrix.rows : matrix.columns
  return Array.from({ length: observations }, (_, row) => Array.from({ length: columns }, (_, column) => context.number(matrix.at(horizontal ? column : row, horizontal ? row : column))))
}
export function evaluateRegressionFunctions(name: string, context: FormulaFunctionContext): FormulaFunctionResult {
  if (!['LINEST', 'LOGEST', 'TREND', 'GROWTH'].includes(name)) return undefined
  formulaArity(context, 1, 4)
  const yMatrix = context.matrix(0), horizontal = yMatrix.rows === 1
  if (yMatrix.rows !== 1 && yMatrix.columns !== 1) failFormula('#REF!')
  const observations = horizontal ? yMatrix.columns : yMatrix.rows
  if (observations > MAX_FORMULA_ARRAY_CELLS) failFormula('#NUM!')
  const logarithmic = name === 'LOGEST' || name === 'GROWTH', y = Array.from({ length: observations }, (_, index) => {
    const value = context.number(yMatrix.at(horizontal ? 0 : index, horizontal ? index : 0))
    if (logarithmic && value <= 0) failFormula('#NUM!')
    return logarithmic ? Math.log(value) : value
  })
  const x = context.has(1) ? predictors(context, context.matrix(1), observations, horizontal)
    : Array.from({ length: observations }, (_, row) => [row + 1])
  const constant = context.truth(context.scalar(name === 'LINEST' || name === 'LOGEST' ? 2 : 3, true)), fit = formulaLeastSquares(x, y, constant, context)
  const width = x[0]!.length
  if (name === 'TREND' || name === 'GROWTH') {
    const predictionMatrix = context.has(2) ? context.matrix(2) : undefined
    const newX = predictionMatrix ? predictors(context, predictionMatrix, horizontal ? predictionMatrix.columns : predictionMatrix.rows, horizontal) : x
    if (newX.some(row => row.length !== width)) failFormula('#REF!')
    const values = newX.map(row => {
      const value = row.reduce((sum, x, column) => sum + x * fit.coefficients[column]!, constant ? fit.coefficients[width]! : 0)
      return logarithmic ? Math.exp(value) : value
    })
    return formulaArray(horizontal ? 1 : values.length, horizontal ? values.length : 1, values)
  }
  const row = [...fit.coefficients.slice(0, width).reverse(), constant ? fit.coefficients[width]! : 0].map(value => logarithmic ? Math.exp(value) : value)
  if (!context.truth(context.scalar(3, false))) return formulaArray(1, row.length, row)
  const errors: FormulaValue[] = [...fit.errors.slice(0, width).reverse(), constant ? fit.errors[width]! : formulaError('#N/A')]
  const fill = (first: FormulaValue, second: FormulaValue): FormulaValue[] => Array.from({ length: width + 1 }, (_, index) => index === 0 ? first : index === 1 ? second : formulaError('#N/A'))
  const output: FormulaValue[] = [...row, ...errors, ...fill(fit.r2, fit.degrees > 0 ? fit.standardError : formulaError('#N/A')),
    ...fill(Number.isFinite(fit.f) ? fit.f : formulaError('#NUM!'), fit.degrees), ...fill(fit.ssr, fit.sse)]
  return formulaArray(5, width + 1, output)
}
