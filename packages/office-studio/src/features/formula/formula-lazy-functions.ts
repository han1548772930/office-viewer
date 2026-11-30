import { formulaArray, MAX_FORMULA_ARRAY_CELLS, type FormulaMatrix } from './formula-array-runtime.ts'
import { formulaError, isFormulaError, type FormulaArrayResult, type FormulaPresentation, type FormulaValue } from './formula-types.ts'

interface ConditionalContext<T> {
  count: number
  value(index: number): T
  matrix(value: T): FormulaMatrix
  result(value: FormulaValue | FormulaArrayResult): T
  truth(value: FormulaValue): boolean | ReturnType<typeof formulaError>
  compare(left: FormulaValue, right: FormulaValue): boolean
}
const position = (matrix: FormulaMatrix, row: number, column: number) => matrix.rows !== 1 && row >= matrix.rows
  || matrix.columns !== 1 && column >= matrix.columns ? undefined : { row: matrix.rows === 1 ? 0 : row, column: matrix.columns === 1 ? 0 : column }
const read = (matrix: FormulaMatrix, row: number, column: number): FormulaValue => {
  const index = position(matrix, row, column)
  return index ? matrix.at(index.row, index.column) : formulaError('#N/A')
}
const presentation = (matrix: FormulaMatrix, row: number, column: number) => {
  const index = position(matrix, row, column)
  return index ? matrix.presentationAt?.(index.row, index.column) : undefined
}

/** Only selected result branches are evaluated. Array conditions select each result cell independently. */
export function evaluateLazyConditional<T>(name: string, context: ConditionalContext<T>): T | undefined {
  if (!['IF', 'IFERROR', 'IFNA', 'IFS', 'SWITCH'].includes(name)) return undefined
  const error = (code = '#N/A') => context.result(formulaError(code))
  const selectedValue = (index: number): T => {
    const value = context.value(index), matrix = context.matrix(value)
    // A scalar empty branch is a null result, including an empty cell chosen
    // through a reference. It must retain the function's blank coercion order.
    return matrix.rows === 1 && matrix.columns === 1 && matrix.at(0, 0) === null
      && !matrix.presentationAt?.(0, 0) ? context.result(null) : value
  }
  if (name === 'IF') {
    if (context.count < 2 || context.count > 3) return error()
    const condition = context.matrix(context.value(0))
    if (condition.rows * condition.columns === 1) {
      const truth = context.truth(condition.at(0, 0))
      return isFormulaError(truth) ? context.result(truth) : truth ? selectedValue(1) : context.count === 3 ? selectedValue(2) : context.result(false)
    }
    let needTrue = false, needFalse = false
    for (let row = 0; row < condition.rows; row++) for (let column = 0; column < condition.columns; column++) {
      const truth = context.truth(condition.at(row, column))
      if (!isFormulaError(truth)) { needTrue ||= truth; needFalse ||= !truth }
    }
    const trueResult = needTrue ? context.matrix(context.value(1)) : undefined
    const falseResult = needFalse ? context.matrix(context.count === 3 ? context.value(2) : context.result(false)) : undefined
    const rows = Math.max(condition.rows, trueResult?.rows ?? 1, falseResult?.rows ?? 1), columns = Math.max(condition.columns, trueResult?.columns ?? 1, falseResult?.columns ?? 1)
    if (rows * columns > MAX_FORMULA_ARRAY_CELLS) return error('#NUM!')
    const values: FormulaValue[] = [], presentations: Record<number, FormulaPresentation> = {}
    for (let row = 0; row < rows; row++) for (let column = 0; column < columns; column++) {
      const truth = context.truth(read(condition, row, column)), selected = !isFormulaError(truth) ? truth ? trueResult : falseResult : undefined
      const decorated = selected && presentation(selected, row, column)
      if (decorated) presentations[values.length] = decorated
      values.push(isFormulaError(truth) ? truth : selected ? read(selected, row, column) : formulaError('#N/A'))
    }
    return context.result(formulaArray(rows, columns, values, presentations))
  }
  if (name === 'IFERROR' || name === 'IFNA') {
    if (context.count !== 2) return error()
    const original = context.value(0), source = context.matrix(original), catches = (value: FormulaValue) => isFormulaError(value) && (name === 'IFERROR' || value.code === '#N/A')
    let requiresFallback = false
    for (let row = 0; row < source.rows && !requiresFallback; row++) for (let column = 0; column < source.columns; column++) if (catches(source.at(row, column))) { requiresFallback = true; break }
    if (!requiresFallback) return original
    if (source.rows * source.columns === 1) return selectedValue(1)
    const fallback = context.matrix(context.value(1)), rows = Math.max(source.rows, fallback.rows), columns = Math.max(source.columns, fallback.columns)
    if (rows * columns > MAX_FORMULA_ARRAY_CELLS) return error('#NUM!')
    const values: FormulaValue[] = [], presentations: Record<number, FormulaPresentation> = {}
    for (let row = 0; row < rows; row++) for (let column = 0; column < columns; column++) {
      const value = read(source, row, column), selected = catches(value) ? fallback : source, decorated = presentation(selected, row, column)
      if (decorated) presentations[values.length] = decorated
      values.push(catches(value) ? read(fallback, row, column) : value)
    }
    return context.result(formulaArray(rows, columns, values, presentations))
  }
  if (name === 'IFS' && (context.count < 2 || context.count > 255 || context.count % 2 !== 0)
    || name === 'SWITCH' && context.count === 0) return error()
  const expression = name === 'SWITCH' ? context.matrix(context.value(0)) : undefined
  if (expression?.rows === 1 && expression.columns === 1 && isFormulaError(expression.at(0, 0))) return context.result(expression.at(0, 0))
  let rows = expression?.rows ?? 1, columns = expression?.columns ?? 1
  type Selected = { value: FormulaValue; presentation?: FormulaPresentation } | undefined
  let selected: Selected[] = Array<Selected>(rows * columns).fill(undefined)
  const grow = (newRows: number, newColumns: number) => {
    if (newRows * newColumns > MAX_FORMULA_ARRAY_CELLS) return false
    const old = selected, oldRows = rows, oldColumns = columns
    selected = Array.from({ length: newRows * newColumns }, (_, index) => {
      const row = Math.floor(index / newColumns), column = index % newColumns
      return (oldRows !== 1 && row >= oldRows || oldColumns !== 1 && column >= oldColumns)
        ? undefined : old[(oldRows === 1 ? 0 : row) * oldColumns + (oldColumns === 1 ? 0 : column)]
    })
    rows = newRows; columns = newColumns; return true
  }
  const hasDefault = name === 'SWITCH' && context.count % 2 === 0, end = hasDefault ? context.count - 1 : context.count
  for (let index = name === 'SWITCH' ? 1 : 0; index < end; index += 2) {
    if (selected.every(Boolean)) break
    const condition = context.matrix(context.value(index))
    if (!grow(Math.max(rows, condition.rows), Math.max(columns, condition.columns))) return error('#NUM!')
    const eligible = (row: number, column: number) => {
      const value = read(condition, row, column), actual = expression ? read(expression, row, column) : undefined
      if (isFormulaError(actual)) return actual
      if (isFormulaError(value)) return value
      return expression ? context.compare(actual!, value) : context.truth(value)
    }
    let needed = false
    for (let row = 0; row < rows; row++) for (let column = 0; column < columns; column++) {
      if (selected[row * columns + column]) continue
      const matches = eligible(row, column)
      if (isFormulaError(matches)) selected[row * columns + column] = { value: matches }
      else needed ||= matches
    }
    if (!needed) continue
    const rawResult = selectedValue(index + 1)
    if (rows === 1 && columns === 1 && condition.rows === 1 && condition.columns === 1) {
      const result = context.matrix(rawResult)
      return name === 'SWITCH' && result.rows === 1 && result.columns === 1 && result.at(0, 0) === null ? error() : rawResult
    }
    const result = context.matrix(rawResult)
    if (!grow(Math.max(rows, result.rows), Math.max(columns, result.columns))) return error('#NUM!')
    for (let row = 0; row < rows; row++) for (let column = 0; column < columns; column++) {
      if (selected[row * columns + column]) continue
      const matches = eligible(row, column)
      if (isFormulaError(matches)) selected[row * columns + column] = { value: matches }
      else if (matches) selected[row * columns + column] = { value: read(result, row, column), presentation: presentation(result, row, column) }
    }
  }
  if (hasDefault && selected.some(value => value === undefined)) {
    const rawFallback = selectedValue(context.count - 1)
    if (rows === 1 && columns === 1) {
      const fallback = context.matrix(rawFallback)
      return name === 'SWITCH' && fallback.rows === 1 && fallback.columns === 1 && fallback.at(0, 0) === null ? error() : rawFallback
    }
    const fallback = context.matrix(rawFallback)
    if (!grow(Math.max(rows, fallback.rows), Math.max(columns, fallback.columns))) return error('#NUM!')
    for (let row = 0; row < rows; row++) for (let column = 0; column < columns; column++) if (!selected[row * columns + column]) {
      selected[row * columns + column] = { value: read(fallback, row, column), presentation: presentation(fallback, row, column) }
    }
  }
  const presentations: Record<number, FormulaPresentation> = {}, values = selected.map((item, index) => {
    if (item?.presentation) presentations[index] = item.presentation
    return item ? item.value : formulaError('#N/A')
  })
  return context.result(rows * columns === 1 && !Object.keys(presentations).length ? values[0]! : formulaArray(rows, columns, values, presentations))
}
