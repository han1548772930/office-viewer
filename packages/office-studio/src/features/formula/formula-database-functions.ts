import { MAX_FORMULA_ARRAY_CELLS, type FormulaMatrix } from './formula-array-runtime.ts'
import { formulaError, isFormulaError, type FormulaValue } from './formula-types.ts'
import { failFormula, formulaArity, formulaFinite, formulaMatches, type FormulaFunctionContext, type FormulaFunctionResult } from './formula-function-context.ts'

const names = new Set(['DAVERAGE', 'DCOUNT', 'DCOUNTA', 'DGET', 'DMAX', 'DMIN', 'DPRODUCT', 'DSTDEV', 'DSTDEVP', 'DSUM', 'DVAR', 'DVARP'])
/** Database and criteria blocks share one coercion/matching contract. */
export function evaluateDatabaseFunctions(name: string, context: FormulaFunctionContext): FormulaFunctionResult {
  if (!names.has(name)) return undefined
  formulaArity(context, 3)
  const database = context.matrix(0), criteria = context.matrix(2), field = context.scalar(1)
  if (database.rows < 2 || criteria.rows < 2) failFormula('#VALUE!')
  if (database.rows * database.columns + criteria.rows * criteria.columns > MAX_FORMULA_ARRAY_CELLS) failFormula('#NUM!')
  const value = (matrix: FormulaMatrix, row: number, column: number): FormulaValue => {
    const raw = matrix.at(row, column)
    if (isFormulaError(raw)) return raw
    if (typeof raw === 'string' && raw.trim() && Number.isFinite(Number(raw))) return Number(raw)
    return typeof raw === 'boolean' ? raw ? 'TRUE' : 'FALSE' : raw
  }
  if (isFormulaError(field)) failFormula(field.code)
  const headers = Array.from({ length: database.columns }, (_, column) => context.text(value(database, 0, column)).toLowerCase())
  const fieldNumber = typeof field === 'number' || typeof field === 'boolean' || field === null || typeof field === 'string' && field.trim() !== '' && Number.isFinite(Number(field))
  const fieldIndex = fieldNumber ? Math.floor(context.number(field)) - 1 : headers.indexOf(context.text(field).toLowerCase())
  if (fieldIndex < 0 || fieldIndex >= database.columns) failFormula('#VALUE!')
  const criteriaColumns = Array.from({ length: criteria.columns }, (_, column) => headers.indexOf(context.text(value(criteria, 0, column)).toLowerCase()))
  const matching: FormulaValue[] = []
  for (let row = 1; row < database.rows; row++) {
    let include = false
    for (let conditionRow = 1; conditionRow < criteria.rows && !include; conditionRow++) {
      let matches = true
      for (let column = 0; column < criteria.columns; column++) {
        const criterion = value(criteria, conditionRow, column)
        if (criterion === null) continue
        const target = criteriaColumns[column]!
        if (target < 0 || !formulaMatches(value(database, row, target), criterion)) { matches = false; break }
      }
      include = matches
    }
    if (include) matching.push(value(database, row, fieldIndex))
  }
  if (name === 'DGET') return matching.length === 1 ? matching[0]! : formulaError(matching.length ? '#NUM!' : '#VALUE!')
  if (name === 'DCOUNTA') return matching.filter(value => value !== null).length
  const numbers = matching.filter((value): value is number => typeof value === 'number')
  if (name === 'DCOUNT') return numbers.length
  if (name === 'DSUM') return formulaFinite(numbers.reduce((sum, value) => sum + value, 0))
  if (name === 'DPRODUCT') return numbers.length ? formulaFinite(numbers.reduce((product, value) => product * value, 1)) : 0
  if (name === 'DMAX' || name === 'DMIN') return numbers.length ? numbers.reduce((result, value) => name === 'DMAX' ? Math.max(result, value) : Math.min(result, value), numbers[0]!) : 0
  if (!numbers.length) failFormula('#DIV/0!')
  const average = numbers.reduce((sum, value) => sum + value, 0) / numbers.length
  if (name === 'DAVERAGE') return formulaFinite(average)
  const sample = name === 'DVAR' || name === 'DSTDEV'
  if (sample && numbers.length < 2) failFormula('#DIV/0!')
  const variance = numbers.reduce((sum, value) => sum + (value - average) ** 2, 0) / (numbers.length - Number(sample))
  return formulaFinite(name.startsWith('DSTDEV') ? Math.sqrt(variance) : variance)
}
