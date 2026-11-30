import type { FormulaNumericTask } from '../../compute/formula-numeric-protocol.ts'
import { failFormula, type FormulaFunctionContext } from './formula-function-context.ts'

export function formulaNumericValues(context: Pick<FormulaFunctionContext, 'numericKernel'>, task: FormulaNumericTask,
  fallback: () => Float64Array): Float64Array {
  if (!context.numericKernel) return fallback()
  const result = context.numericKernel(task)
  if (result.status) failFormula(result.status === 1 && task.params.operation === 'leastSquares' ? '#DIV/0!' : '#NUM!')
  return result.values
}
export function formulaMatrixKernel(context: Pick<FormulaFunctionContext, 'numericKernel'>, task: FormulaNumericTask): Float64Array {
  return formulaNumericValues(context, task, () => {
    const { operation, rows, columns, rightColumns } = task.params
    if (operation === 'multiply') {
      const output = new Float64Array(rows * rightColumns)
      for (let row = 0; row < rows; row++) for (let col = 0; col < rightColumns; col++) {
        let sum = 0
        for (let index = 0; index < columns; index++) sum += task.left[row * columns + index]! * task.right[index * rightColumns + col]!
        if (!Number.isFinite(sum)) failFormula('#NUM!')
        output[row * rightColumns + col] = sum
      }
      return output
    }
    if (operation === 'determinant' && rows === 1) return new Float64Array([task.left[0]!])
    if (operation === 'determinant' && rows === 2) return new Float64Array([task.left[0]! * task.left[3]! - task.left[1]! * task.left[2]!])
    const matrix = task.left.slice(), output = new Float64Array(operation === 'inverse' ? rows * rows : 1)
    if (operation === 'inverse') for (let row = 0; row < rows; row++) output[row * rows + row] = 1
    let sign = 1, logDeterminant = 0
    for (let column = 0; column < rows; column++) {
      let pivot = column
      for (let row = column + 1; row < rows; row++) if (Math.abs(matrix[row * rows + column]!) > Math.abs(matrix[pivot * rows + column]!)) pivot = row
      const divisor = matrix[pivot * rows + column]!
      if (divisor === 0 || operation === 'determinant' && rows >= 3 && Math.abs(divisor) <= 1e-11) { if (operation === 'inverse') failFormula('#NUM!'); return new Float64Array([0]) }
      sign *= Math.sign(divisor) * (pivot === column ? 1 : -1); logDeterminant += Math.log(Math.abs(divisor))
      if (pivot !== column) for (let col = 0; col < rows; col++) {
        const first = column * rows + col, second = pivot * rows + col
        ;[matrix[first], matrix[second]] = [matrix[second]!, matrix[first]!]
        if (operation === 'inverse') [output[first], output[second]] = [output[second]!, output[first]!]
      }
      for (let col = 0; col < rows; col++) {
        matrix[column * rows + col] = matrix[column * rows + col]! / divisor
        if (operation === 'inverse') output[column * rows + col] = output[column * rows + col]! / divisor
      }
      for (let row = 0; row < rows; row++) if (row !== column) {
        const factor = matrix[row * rows + column]!
        for (let col = 0; col < rows; col++) {
          matrix[row * rows + col] = matrix[row * rows + col]! - factor * matrix[column * rows + col]!
          if (operation === 'inverse') output[row * rows + col] = output[row * rows + col]! - factor * output[column * rows + col]!
        }
      }
    }
    if (operation === 'determinant') output[0] = sign * Math.exp(logDeterminant)
    if (output.some(value => !Number.isFinite(value))) failFormula('#NUM!')
    return output
  })
}
export function formulaCenteredMoments(context: Pick<FormulaFunctionContext, 'numericKernel'>, values: number[]): Float64Array {
  return formulaNumericValues(context, { kind: 'formulaNumeric', left: Float64Array.from(values), right: new Float64Array(),
    params: { operation: 'moments', rows: values.length, columns: 0, rightColumns: 0, constant: false } }, () => {
    let average = 0, m2 = 0, m3 = 0, m4 = 0, sum = 0, compensation = 0, min = Infinity, max = -Infinity
    values.forEach((value, index) => {
      const count = index + 1, delta = value - average, dn = delta / count, dn2 = dn * dn, term = delta * dn * index
      m4 += term * dn2 * (count * count - 3 * count + 3) + 6 * dn2 * m2 - 4 * dn * m3
      m3 += term * dn * (count - 2) - 3 * dn * m2; m2 += term; average += dn
      const adjusted = value - compensation, next = sum + adjusted
      compensation = (next - sum) - adjusted; sum = next; min = Math.min(min, value); max = Math.max(max, value)
    })
    return new Float64Array([values.length, sum, average, min, max, Math.max(0, m2), m3, Math.max(0, m4)])
  })
}
export function formulaPairedMoments(context: Pick<FormulaFunctionContext, 'numericKernel'>, x: number[], y: number[]): Float64Array {
  return formulaNumericValues(context, { kind: 'formulaNumeric', left: Float64Array.from(x), right: Float64Array.from(y),
    params: { operation: 'pairedMoments', rows: x.length, columns: 0, rightColumns: 0, constant: false } }, () => {
    let xMean = 0, yMean = 0, xx = 0, yy = 0, xy = 0
    x.forEach((value, index) => {
      const count = index + 1, dx = value - xMean, dy = y[index]! - yMean
      xMean += dx / count; yMean += dy / count
      xx += dx * (value - xMean); yy += dy * (y[index]! - yMean); xy += dx * (y[index]! - yMean)
    })
    return new Float64Array([x.length, xMean, yMean, Math.max(0, xx), Math.max(0, yy), xy])
  })
}
export function formulaSortedNumbers(context: Pick<FormulaFunctionContext, 'numericKernel'>, values: number[]): number[] {
  return Array.from(formulaNumericValues(context, { kind: 'formulaNumeric', left: Float64Array.from(values), right: new Float64Array(),
    params: { operation: 'sort', rows: values.length, columns: 0, rightColumns: 0, constant: false } }, () => Float64Array.from(values.slice().sort((a, b) => a - b))))
}
