import type { CellRange, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import { formulaError, isFormulaError, type FormulaArrayResult, type FormulaValue } from './formula-types.ts'
import { compareFormulaNumbers } from './formula-number-comparison.ts'
import type { FormulaMatrix } from './formula-array-runtime.ts'
import type { FormulaNumericExecutor } from './formula-numeric-runtime.ts'
import type { FormulaRegexExecutor } from './formula-regex-runtime.ts'

export type FormulaFunctionResult = FormulaValue | FormulaArrayResult | undefined
export class FormulaFunctionFailure extends Error {
  readonly code: string;
  constructor(code: string) { super(code);
    this.code = code;
     this.name = 'FormulaFunctionFailure' }
}
export function failFormula(code: string): never { throw new FormulaFunctionFailure(code) }
export interface FormulaFunctionContext {
  numericKernel?: FormulaNumericExecutor
  regexKernel?: FormulaRegexExecutor
  random?: () => number
  count: number
  workbook: WorkbookModel
  sheet: SpreadsheetSheet
  /** Omitted and explicit blank optional arguments use their function default. */
  has(index: number): boolean
  matrix(index: number): FormulaMatrix
  scalar(index: number, fallback?: FormulaValue): FormulaValue
  number(value: FormulaValue, formatted?: boolean): number
  text(value: FormulaValue): string
  truth(value: FormulaValue): boolean
  entries(index: number, skipHidden?: boolean, skipSubtotals?: boolean, skipFiltered?: boolean): Iterable<FormulaValue>
  reference(index: number): { sheet: SpreadsheetSheet; row: number; column: number; rows: number; columns: number } | undefined
  functionNames(index: number): string[]
  read(sheet: SpreadsheetSheet, row: number, column: number): FormulaValue
  readable(sheet: SpreadsheetSheet, range: CellRange): boolean
  aggregate(name: string, values: Array<FormulaValue | FormulaArrayResult>): FormulaValue | FormulaArrayResult
  invoke(index: number, values: Array<FormulaValue | FormulaArrayResult>): FormulaValue | FormulaArrayResult
}
export function formulaArity(context: FormulaFunctionContext, minimum: number, maximum = minimum): void {
  if (context.count < minimum || context.count > maximum) failFormula('#N/A')
}
export function formulaNumber(context: FormulaFunctionContext, index: number, fallback?: number): number {
  return context.number(context.scalar(index, fallback ?? null))
}
export function formulaInteger(context: FormulaFunctionContext, index: number, fallback?: number): number {
  const number = formulaNumber(context, index, fallback)
  if (!Number.isFinite(number)) failFormula('#NUM!')
  return Math.trunc(number)
}
export function formulaFinite(value: number): FormulaValue { return Number.isFinite(value) ? value : formulaError('#NUM!') }
export function formulaNumericValues(context: FormulaFunctionContext, index: number, includeLogical = false, ignoreErrors = false): number[] {
  const matrix = context.matrix(index)
  const array = matrix.referenced || matrix.calculatedArray || matrix.rows * matrix.columns > 1
  const result: number[] = []
  for (const value of context.entries(index)) {
    if (isFormulaError(value)) { if (ignoreErrors) continue; failFormula(value.code) }
    if (value === null) continue
    if (typeof value === 'number') result.push(context.number(value))
    else if (includeLogical) result.push(typeof value === 'boolean' ? Number(value) : array ? 0 : context.number(value))
    else if (!array) result.push(context.number(value))
  }
  return result
}
export function formulaNumericArguments(context: FormulaFunctionContext, start = 0, includeLogical = false, ignoreErrors = false): number[] {
  const result: number[] = []
  for (let index = start; index < context.count; index++) for (const value of formulaNumericValues(context, index, includeLogical, ignoreErrors)) result.push(value)
  return result
}
export function formulaValueCompare(left: FormulaValue, right: FormulaValue): number {
  if (isFormulaError(left)) failFormula(left.code)
  if (isFormulaError(right)) failFormula(right.code)
  if (left === right) return 0
  const rank = (value: FormulaValue) => value === null || typeof value === 'number' ? 0 : typeof value === 'string' ? 1 : 2
  const ranks = rank(left) - rank(right)
  if (ranks) return ranks
  if ((left === null || typeof left === 'number') && (right === null || typeof right === 'number')) return compareFormulaNumbers(Number(left), Number(right))
  if (typeof left === 'string' && typeof right === 'string') return left.toLocaleLowerCase().localeCompare(right.toLocaleLowerCase())
  return Number(left) - Number(right)
}
export function formulaMatches(value: FormulaValue, criterion: FormulaValue): boolean {
  if (isFormulaError(value) || isFormulaError(criterion)) return false
  if (typeof criterion !== 'string') return formulaValueCompare(value, criterion) === 0
  const match = /^(<=|>=|<>|=|<|>)(.*)$/.exec(criterion), operator = match?.[1] ?? '=', text = match?.[2] ?? criterion
  const wanted: FormulaValue = text.trim() !== '' && Number.isFinite(Number(text)) ? Number(text) : text
  if (typeof wanted === 'string' && (operator === '=' || operator === '<>')) {
    let pattern = '^'
    for (let index = 0; index < wanted.length; index++) {
      const character = wanted[index]!
      if (character === '~' && index + 1 < wanted.length) pattern += wanted[++index]!.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
      else pattern += character === '*' ? '.*' : character === '?' ? '.' : character.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    }
    const matches = new RegExp(`${pattern}$`, 'iu').test(value === null ? '' : String(value))
    return operator === '<>' ? !matches : matches
  }
  const comparison = formulaValueCompare(value, wanted)
  return operator === '<' ? comparison < 0 : operator === '>' ? comparison > 0 : operator === '<=' ? comparison <= 0
    : operator === '>=' ? comparison >= 0 : operator === '<>' ? comparison !== 0 : comparison === 0
}
