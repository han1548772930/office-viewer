import { formulaArray, MAX_FORMULA_ARRAY_CELLS, type FormulaMatrix } from './formula-array-runtime.ts'
import { formulaError, isFormulaError, type FormulaValue, type FormulaPresentation } from './formula-types.ts'
import { formulaArity, type FormulaFunctionContext, type FormulaFunctionResult } from './formula-function-context.ts'

/** Fixed v1.6.0 lookup/hyperlink and lookup/image value-object presentation contracts. */
export function evaluatePresentationFunctions(name: string, context: FormulaFunctionContext): FormulaFunctionResult {
  if (name === 'HYPERLINK') {
    formulaArity(context, 1, 2)
    const target = context.scalar(0), label = context.count > 1 ? context.scalar(1) : target
    if (isFormulaError(target)) return target
    if (isFormulaError(label)) return label
    const text = context.count > 1 && label === null ? '0' : context.text(label)
    return formulaArray(1, 1, [text], { 0: { version: 1, kind: 'hyperlink', target: context.text(target) } })
  }
  if (name !== 'IMAGE') return undefined
  formulaArity(context, 1, 5)
  const matrices = Array.from({ length: context.count }, (_, index) => context.matrix(index))
  const rows = Math.max(1, ...matrices.map(matrix => matrix.rows)), columns = Math.max(1, ...matrices.map(matrix => matrix.columns))
  if (rows * columns > MAX_FORMULA_ARRAY_CELLS) return formulaError('#NUM!')
  const values: FormulaValue[] = [], presentations: Record<number, FormulaPresentation> = {}
  const item = (matrix: FormulaMatrix, row: number, column: number) => matrix.rows !== 1 && row >= matrix.rows
    || matrix.columns !== 1 && column >= matrix.columns ? formulaError('#N/A') : matrix.at(matrix.rows === 1 ? 0 : row, matrix.columns === 1 ? 0 : column)
  for (let row = 0; row < rows; row++) for (let column = 0; column < columns; column++) {
    const inputs = matrices.map(matrix => item(matrix, row, column)), error = inputs.find(isFormulaError)
    if (error) { values.push(error); continue }
    const source = inputs[0]
    if (typeof source !== 'string' || !/^(?:https?:\/\/|data:image\/(?:png|jpeg|jpg|gif|bmp|webp|svg\+xml);base64,)/i.test(source)
      || source.length > 12 * 1024 * 1024) { values.push(formulaError('#VALUE!')); continue }
    try {
      const sizing = Math.abs(Math.trunc(context.number(inputs[2] ?? 0))), height = Math.ceil(context.number(inputs[3] ?? 0)), width = Math.ceil(context.number(inputs[4] ?? 0))
      if (sizing > 3 || sizing !== 3 && context.count > 3 || sizing === 3 && height < 1 && width < 1) { values.push(formulaError('#VALUE!')); continue }
      presentations[values.length] = { version: 1, kind: 'image', source, alternateText: context.text(inputs[1] ?? ''),
        sizing: sizing as 0 | 1 | 2 | 3, ...(height > 0 ? { height } : {}), ...(width > 0 ? { width } : {}) }
      // IMAGE is an image-valued cell with an empty scalar value, matching the fixed value object.
      values.push('')
    } catch (reason) { values.push(formulaError(reason && typeof reason === 'object' && 'code' in reason ? String(reason.code) : '#VALUE!')) }
  }
  return formulaArray(rows, columns, values, presentations)
}
