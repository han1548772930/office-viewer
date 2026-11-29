import { formulaArray, MAX_FORMULA_ARRAY_CELLS } from './formula-array-runtime.ts'
import { formulaError, isFormulaError, type FormulaValue } from './formula-types.ts'
import { failFormula, formulaArity, formulaInteger, type FormulaFunctionContext, type FormulaFunctionResult } from './formula-function-context.ts'

const aggregates = ['', 'AVERAGE', 'COUNT', 'COUNTA', 'MAX', 'MIN', 'PRODUCT', 'STDEV.S', 'STDEV.P', 'SUM', 'VAR.S', 'VAR.P', 'MEDIAN', 'MODE.SNGL',
  'LARGE', 'SMALL', 'PERCENTILE.INC', 'QUARTILE.INC', 'PERCENTILE.EXC', 'QUARTILE.EXC']
export function evaluateSubtotalFunctions(name: string, context: FormulaFunctionContext): FormulaFunctionResult {
  if (name !== 'SUBTOTAL' && name !== 'AGGREGATE') return undefined
  formulaArity(context, name === 'SUBTOTAL' ? 2 : 3, 255)
  let number = formulaInteger(context, 0), hidden = false, errors = false, nested = true, first = 1
  if (name === 'SUBTOTAL') {
    if (number >= 101 && number <= 111) { hidden = true; number -= 100 }
    if (number < 1 || number > 11) failFormula('#VALUE!')
  } else {
    const option = formulaInteger(context, 1)
    if (number < 1 || number > 19 || option < 0 || option > 7) failFormula('#VALUE!')
    first = 2; hidden = [1, 3, 5, 7].includes(option); errors = [2, 3, 6, 7].includes(option); nested = option < 4
    if (number >= 14 && context.count !== 4) failFormula('#VALUE!')
  }
  const values: FormulaValue[] = []
  for (let index = first; index < (number >= 14 ? first + 1 : context.count); index++) {
    if (name === 'SUBTOTAL' && !context.reference(index)) return formulaError('#VALUE!')
    for (const value of context.entries(index, hidden, nested, true)) {
      if (isFormulaError(value)) {
        if (errors || number === 2) continue
        if (number !== 3) return value
      }
      if (number === 3 ? value !== null : typeof value === 'number') values.push(value)
      if (values.length > MAX_FORMULA_ARRAY_CELLS) failFormula('#NUM!')
    }
  }
  if (number === 2 || number === 3) return values.length
  if (!values.length) return [4, 5, 6, 9].includes(number) ? 0 : formulaError(number >= 12 ? '#NUM!' : '#DIV/0!')
  const array = formulaArray(values.length, 1, values)
  return context.aggregate(aggregates[number]!, number >= 14 ? [array, context.scalar(3)] : [array])
}
