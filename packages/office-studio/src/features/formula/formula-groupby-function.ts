import { formulaArray, MAX_FORMULA_ARRAY_CELLS } from './formula-array-runtime.ts'
import { formulaError, isFormulaError, type FormulaValue } from './formula-types.ts'
import { failFormula, formulaArity, formulaFinite, formulaInteger, type FormulaFunctionContext, type FormulaFunctionResult } from './formula-function-context.ts'

const names = new Set(['SUM', 'COUNT', 'COUNTA', 'PERCENTOF', 'MIN', 'MAX', 'ARRAYTOTEXT'])
interface Group { key: FormulaValue[]; values: FormulaValue[][] }
const key = (value: FormulaValue) => isFormulaError(value) ? `error:${value.code}` : `${typeof value}:${String(value)}`
const sum = (values: FormulaValue[]) => values.reduce<number>((total, value) => total + (typeof value === 'number' ? value : 0), 0)
function aggregate(name: string, values: FormulaValue[], total: FormulaValue[], context: FormulaFunctionContext): FormulaValue {
  if (name === 'SUM') return formulaFinite(sum(values))
  if (name === 'COUNT') return values.filter(value => typeof value === 'number').length
  if (name === 'COUNTA') return values.filter(value => value !== null && value !== '').length
  if (name === 'PERCENTOF') return sum(total) ? formulaFinite(sum(values) / sum(total)) : formulaError('#DIV/0!')
  if (name === 'ARRAYTOTEXT') return values.map(value => isFormulaError(value) ? value.code : context.text(value)).filter(Boolean).join(', ')
  const numbers = values.filter((value): value is number => typeof value === 'number')
  return numbers.length ? numbers.reduce((result, value) => name === 'MIN' ? Math.min(result, value) : Math.max(result, value), numbers[0]!) : 0
}
/** Fixed v1.6.0 GROUPBY uses explicit aggregator AST tokens and typed grouping keys. */
export function evaluateGroupByFunction(name: string, context: FormulaFunctionContext): FormulaFunctionResult {
  if (name !== 'GROUPBY') return undefined
  formulaArity(context, 3, 7)
  const fields = context.matrix(0), values = context.matrix(1), aggregators = context.functionNames(2)
  if (fields.rows !== values.rows || !aggregators.length || aggregators.some(name => !names.has(name))) failFormula('#VALUE!')
  if (fields.rows * (fields.columns + values.columns) > MAX_FORMULA_ARRAY_CELLS) failFormula('#NUM!')
  const includeTotal = formulaInteger(context, 4, 1) !== 0, sort = formulaInteger(context, 5, 0), filter = context.has(6) ? context.matrix(6) : undefined
  if (filter && (filter.rows !== fields.rows || filter.columns !== 1)) failFormula('#VALUE!')
  const groups = new Map<string, Group>(), totals = Array.from({ length: values.columns }, () => [] as FormulaValue[])
  for (let row = 0; row < fields.rows; row++) {
    if (filter) { const include = filter.at(row, 0); if (isFormulaError(include) || include === null || !context.truth(include)) continue }
    const fields_ = Array.from({ length: fields.columns }, (_, column) => fields.at(row, column)), identity = JSON.stringify(fields_.map(key))
    let group = groups.get(identity)
    if (!group) { group = { key: fields_, values: Array.from({ length: values.columns }, () => []) }; groups.set(identity, group) }
    for (let column = 0; column < values.columns; column++) { const value = values.at(row, column); group.values[column]!.push(value); totals[column]!.push(value) }
  }
  const compare = (left: FormulaValue, right: FormulaValue) => typeof left === 'number' && typeof right === 'number' ? left - right
    : (isFormulaError(left) ? left.code : context.text(left)).toUpperCase().localeCompare((isFormulaError(right) ? right.code : context.text(right)).toUpperCase())
  const sorted = [...groups.values()].sort((left, right) => {
    if (sort && Math.abs(sort) <= fields.columns) return compare(left.key[Math.abs(sort) - 1]!, right.key[Math.abs(sort) - 1]!) * (sort < 0 ? -1 : 1)
    for (let column = 0; column < fields.columns; column++) { const order = compare(left.key[column]!, right.key[column]!); if (order) return order * (sort < 0 ? -1 : 1) }
    return 0
  })
  const valueColumns = values.columns === 1 ? aggregators.length : aggregators.length === 1 || aggregators.length === values.columns ? values.columns : Math.min(values.columns, aggregators.length)
  const columns = fields.columns + valueColumns, output: FormulaValue[] = [], header = aggregators.length > 1
  if (header) output.push(...Array<FormulaValue>(fields.columns).fill(''), ...Array.from({ length: valueColumns }, (_, column) => aggregators[Math.min(column, aggregators.length - 1)] === 'PERCENTOF' ? '%' : aggregators[Math.min(column, aggregators.length - 1)]!))
  const append = (group: Group) => {
    output.push(...group.key)
    for (let column = 0; column < valueColumns; column++) {
      const source = values.columns === 1 ? 0 : column, aggregator = aggregators[Math.min(column, aggregators.length - 1)]!
      output.push(aggregate(aggregator, group.values[source]!, totals[source]!, context))
    }
  }
  sorted.forEach(append)
  if (includeTotal) append({ key: Array.from({ length: fields.columns }, (_, column) => column ? '' : 'Total'), values: totals })
  return formulaArray(sorted.length + Number(includeTotal) + Number(header), columns, output)
}
