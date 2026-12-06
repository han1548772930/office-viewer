import { formulaArray, materializeFormulaMatrix, selectFormulaMatrix, MAX_FORMULA_ARRAY_CELLS, type FormulaMatrix } from './formula-array-runtime.ts'
import { formulaError, isFormulaError, type FormulaArrayResult, type FormulaValue, type FormulaPresentation } from './formula-types.ts'
import { failFormula, formulaArity, formulaInteger, formulaNumber, formulaValueCompare, formulaMatches,
  type FormulaFunctionContext, type FormulaFunctionResult } from './formula-function-context.ts'
import { formulaMatrixKernel } from './formula-numeric-functions.ts'

const matrixRows = (matrix: FormulaMatrix): FormulaValue[][] => {
  if (matrix.rows * matrix.columns > MAX_FORMULA_ARRAY_CELLS) failFormula('#NUM!')
  return Array.from({ length: matrix.rows }, (_, row) => Array.from({ length: matrix.columns }, (_, column) => matrix.at(row, column)))
}
const arrayRows = (rows: FormulaValue[][]): FormulaArrayResult | FormulaValue => rows.length && rows[0]!.length
  ? formulaArray(rows.length, rows[0]!.length, rows.flat()) : formulaError('#CALC!')
const identityKey = (value: FormulaValue) => isFormulaError(value) ? `error:${value.code}` : `${typeof value}:${String(value).toLocaleLowerCase()}`
const appendLambdaScalar = (result: FormulaValue | FormulaArrayResult, values: FormulaValue[], presentations: Record<number, FormulaPresentation>) => {
  if (result && typeof result === 'object' && result.kind === 'array') {
    if (result.rows !== 1 || result.columns !== 1) failFormula('#CALC!')
    if (result.presentations?.[0]) presentations[values.length] = result.presentations[0]
    values.push(result.values[0]!)
  } else values.push(result)
}
const matrixItem = (source: FormulaMatrix, row: number, column: number): FormulaValue | FormulaArrayResult => {
  const value = source.at(row, column), presentation = source.presentationAt?.(row, column)
  return presentation ? formulaArray(1, 1, [value], { 0: presentation }) : value
}

/** Scalar and array contracts share the same resolver and formula AST. */
export function evaluateArrayFunctions(name: string, context: FormulaFunctionContext): FormulaFunctionResult {
  if (name === 'SEQUENCE' || name === 'RANDARRAY' || name === 'MUNIT') {
    formulaArity(context, name === 'RANDARRAY' ? 0 : 1, name === 'MUNIT' ? 1 : name === 'SEQUENCE' ? 4 : 5)
    const rows = formulaInteger(context, 0, 1), columns = name === 'MUNIT' ? rows : formulaInteger(context, 1, 1)
    if (rows < 1 || columns < 1 || rows * columns > MAX_FORMULA_ARRAY_CELLS) failFormula('#NUM!')
    const start = formulaNumber(context, 2, name === 'SEQUENCE' ? 1 : 0), end = formulaNumber(context, 3, 1)
    const whole = name === 'RANDARRAY' && context.truth(context.scalar(4, false))
    if (name === 'RANDARRAY' && start > end) failFormula('#VALUE!')
    if (whole && Math.ceil(start) > Math.floor(end)) failFormula('#VALUE!')
    const values = Array.from({ length: rows * columns }, (_, index) => name === 'MUNIT' ? Number(Math.floor(index / columns) === index % columns)
      : name === 'SEQUENCE' ? start + index * end : whole ? Math.floor((context.random?.() ?? Math.random()) * (Math.floor(end) - Math.ceil(start) + 1)) + Math.ceil(start)
        : start + (context.random?.() ?? Math.random()) * (end - start))
    if (values.some(value => !Number.isFinite(value))) failFormula('#NUM!')
    return formulaArray(rows, columns, values)
  }
  if (name === 'TRANSPOSE') {
    formulaArity(context, 1)
    const source = context.matrix(0)
    return selectFormulaMatrix(source, source.columns, source.rows, (row, column) => ({ row: column, column: row }))
  }
  if (name === 'MINVERSE' || name === 'MMULT' || name === 'MDETERM') {
    formulaArity(context, name === 'MMULT' ? 2 : 1)
    const source = context.matrix(0), second = name === 'MMULT' ? context.matrix(1) : undefined
    const pack = (matrix: FormulaMatrix) => {
      if (matrix.rows * matrix.columns > MAX_FORMULA_ARRAY_CELLS) failFormula('#NUM!')
      return Float64Array.from({ length: matrix.rows * matrix.columns }, (_value, index) => {
        const value = matrix.at(Math.floor(index / matrix.columns), index % matrix.columns)
        if (name === 'MDETERM') {
          if (value === null || typeof value === 'boolean') failFormula('#VALUE!')
          return typeof value === 'number' ? value : context.number(value, true)
        }
        if (typeof value !== 'number') failFormula(isFormulaError(value) ? value.code : '#VALUE!')
        return context.number(value)
      })
    }
    const left = pack(source), right = second ? pack(second) : new Float64Array()
    if (second ? source.columns !== second.rows : source.rows !== source.columns) failFormula('#VALUE!')
    if (name === 'MDETERM' && source.rows === 1) return left[0]!
    const columns = second?.columns ?? source.columns
    if (name !== 'MDETERM' && source.rows * columns > MAX_FORMULA_ARRAY_CELLS) failFormula('#NUM!')
    const values = formulaMatrixKernel(context, { kind: 'formulaNumeric', left, right,
      params: { operation: name === 'MMULT' ? 'multiply' : name === 'MINVERSE' ? 'inverse' : 'determinant', rows: source.rows,
        columns: source.columns, rightColumns: second?.columns ?? 0, constant: false } })
    return name === 'MDETERM' ? values[0]! : formulaArray(source.rows, columns, Array.from(values))
  }
  if (name === 'TAKE' || name === 'DROP') {
    formulaArity(context, 2, 3)
    const source = context.matrix(0), countRows = formulaInteger(context, 1), countColumns = context.count > 2 ? formulaInteger(context, 2) : name === 'TAKE' ? source.columns : 0
    const bounds = (length: number, count: number, take: boolean) => take
      ? count > 0 ? [0, Math.min(length, count)] : [Math.max(0, length + count), length]
      : count >= 0 ? [Math.min(length, count), length] : [0, Math.max(0, length + count)]
    if (name === 'TAKE' && (!countRows || !countColumns)) failFormula('#CALC!')
    const [r0, r1] = bounds(source.rows, countRows, name === 'TAKE'), [c0, c1] = bounds(source.columns, countColumns, name === 'TAKE')
    return selectFormulaMatrix(source, r1! - r0!, c1! - c0!, (row, column) => ({ row: row + r0!, column: column + c0! }))
  }
  if (name === 'CHOOSECOLS' || name === 'CHOOSEROWS') {
    formulaArity(context, 2, 255)
    const source = context.matrix(0), byColumn = name === 'CHOOSECOLS', length = byColumn ? source.columns : source.rows, selected: number[] = []
    for (let index = 1; index < context.count; index++) for (const value of context.entries(index)) {
      const position = Math.trunc(context.number(value))
      if (!position || Math.abs(position) > length) failFormula('#VALUE!')
      selected.push(position > 0 ? position - 1 : length + position)
    }
    return selectFormulaMatrix(source, byColumn ? source.rows : selected.length, byColumn ? selected.length : source.columns,
      (row, column) => ({ row: byColumn ? row : selected[row]!, column: byColumn ? selected[column]! : column }))
  }
  if (name === 'EXPAND') {
    formulaArity(context, 2, 4)
    const source = context.matrix(0), rows = formulaInteger(context, 1, source.rows), columns = formulaInteger(context, 2, source.columns)
    if (rows < source.rows || columns < source.columns) failFormula('#VALUE!')
    const pad = context.scalar(3, formulaError('#N/A'))
    if (rows * columns > MAX_FORMULA_ARRAY_CELLS) failFormula('#NUM!')
    return selectFormulaMatrix(source, rows, columns, (row, column) => row < source.rows && column < source.columns ? { row, column } : undefined, pad)
  }
  if (name === 'HSTACK' || name === 'VSTACK') {
    formulaArity(context, 1, 255)
    const matrices = Array.from({ length: context.count }, (_, index) => context.matrix(index)), horizontal = name === 'HSTACK'
    const rows = horizontal ? Math.max(...matrices.map(matrix => matrix.rows)) : matrices.reduce((sum, matrix) => sum + matrix.rows, 0)
    const columns = horizontal ? matrices.reduce((sum, matrix) => sum + matrix.columns, 0) : Math.max(...matrices.map(matrix => matrix.columns))
    if (rows * columns > MAX_FORMULA_ARRAY_CELLS) failFormula('#NUM!')
    const output = Array.from({ length: rows }, () => Array<FormulaValue>(columns).fill(formulaError('#N/A')))
    const presentations: Record<number, FormulaPresentation> = {}
    let offset = 0
    for (const matrix of matrices) {
      for (let row = 0; row < matrix.rows; row++) for (let column = 0; column < matrix.columns; column++) {
        const targetRow = horizontal ? row : row + offset, targetColumn = horizontal ? column + offset : column
        output[targetRow]![targetColumn] = matrix.at(row, column)
        const presentation = matrix.presentationAt?.(row, column)
        if (presentation) presentations[targetRow * columns + targetColumn] = presentation
      }
      offset += horizontal ? matrix.columns : matrix.rows
    }
    return formulaArray(rows, columns, output.flat(), presentations)
  }
  if (name === 'TOCOL' || name === 'TOROW' || name === 'FLATTEN') {
    formulaArity(context, 1, name === 'FLATTEN' ? 255 : 3)
    const ignored = name === 'FLATTEN' ? 0 : formulaInteger(context, 1, 0), byColumn = name !== 'FLATTEN' && context.truth(context.scalar(2, false))
    if (ignored < 0 || ignored > 3) failFormula('#VALUE!')
    const values: FormulaValue[] = [], presentations: Record<number, FormulaPresentation> = {}
    for (let index = 0; index < (name === 'FLATTEN' ? context.count : 1); index++) {
      const source = context.matrix(index)
      if (values.length + source.rows * source.columns > MAX_FORMULA_ARRAY_CELLS) failFormula('#NUM!')
      for (let outer = 0; outer < (byColumn ? source.columns : source.rows); outer++) for (let inner = 0; inner < (byColumn ? source.rows : source.columns); inner++) {
        const value = source.at(byColumn ? inner : outer, byColumn ? outer : inner)
        if ((ignored & 1) && value === null || (ignored & 2) && isFormulaError(value)) continue
        const presentation = source.presentationAt?.(byColumn ? inner : outer, byColumn ? outer : inner)
        if (presentation) presentations[values.length] = presentation
        values.push(value === null ? 0 : value)
      }
    }
    return name === 'TOROW' ? formulaArray(1, values.length, values, presentations) : formulaArray(values.length, 1, values, presentations)
  }
  if (name === 'WRAPROWS' || name === 'WRAPCOLS') {
    formulaArity(context, 2, 3)
    const source = context.matrix(0), count = formulaInteger(context, 1), values = matrixRows(source).flat()
    if (source.rows !== 1 && source.columns !== 1 || count < 1) failFormula('#VALUE!')
    const horizontal = name === 'WRAPROWS', other = Math.ceil(values.length / count), pad = context.scalar(2, formulaError('#N/A'))
    return selectFormulaMatrix(source, horizontal ? other : count, horizontal ? count : other, (row, column) => {
      const index = horizontal ? row * count + column : column * count + row
      return index < values.length ? { row: Math.floor(index / source.columns), column: index % source.columns } : undefined
    }, pad)
  }
  if (name === 'ARRAY_CONSTRAIN') {
    formulaArity(context, 3)
    const source = context.matrix(0), rows = Math.min(source.rows, formulaInteger(context, 1)), columns = Math.min(source.columns, formulaInteger(context, 2))
    if (rows < 1 || columns < 1) failFormula('#VALUE!')
    return selectFormulaMatrix(source, rows, columns, (row, column) => ({ row, column }))
  }
  if (name === 'FILTER') {
    formulaArity(context, 2, 3)
    const source = context.matrix(0), include = context.matrix(1), byRow = include.rows === source.rows && include.columns === 1,
      byColumn = include.rows === 1 && include.columns === source.columns
    if (!byRow && !byColumn) failFormula('#VALUE!')
    const selected: number[] = []
    for (let index = 0; index < (byRow ? source.rows : source.columns); index++) if (context.truth(include.at(byRow ? index : 0, byRow ? 0 : index))) selected.push(index)
    if (!selected.length) return context.count > 2 ? materializeFormulaMatrix(context.matrix(2)) : formulaError('#CALC!')
    return selectFormulaMatrix(source, byRow ? selected.length : source.rows, byRow ? source.columns : selected.length,
      (row, column) => ({ row: byRow ? selected[row]! : row, column: byRow ? column : selected[column]! }))
  }
  if (name === 'UNIQUE') {
    formulaArity(context, 1, 3)
    const source = context.matrix(0), byColumn = context.truth(context.scalar(1, false)), exactlyOnce = context.truth(context.scalar(2, false))
    const records = Array.from({ length: byColumn ? source.columns : source.rows }, (_, index) => Array.from({ length: byColumn ? source.rows : source.columns }, (_, inner) => source.at(byColumn ? inner : index, byColumn ? index : inner)))
    const counts = new Map<string, number>(), keys = records.map(record => JSON.stringify(record.map(identityKey)))
    keys.forEach(key => counts.set(key, (counts.get(key) ?? 0) + 1))
    const seen = new Set<string>(), selected = records.flatMap((_record, index) => {
      const key = keys[index]!
      if (seen.has(key) || exactlyOnce && counts.get(key) !== 1) return []
      seen.add(key); return [index]
    })
    return selectFormulaMatrix(source, byColumn ? source.rows : selected.length, byColumn ? selected.length : source.columns,
      (row, column) => ({ row: byColumn ? row : selected[row]!, column: byColumn ? selected[column]! : column }))
  }
  if (name === 'SORT' || name === 'SORTBY') {
    formulaArity(context, name === 'SORTBY' ? 2 : 1, name === 'SORTBY' ? 255 : 4)
    const source = context.matrix(0)
    const firstKey = name === 'SORTBY' ? context.matrix(1) : undefined
    const byColumn = firstKey ? firstKey.rows === 1 && firstKey.columns > 1 : context.truth(context.scalar(3, false))
    const size = byColumn ? source.columns : source.rows
    const order = Array.from({ length: size }, (_, index) => index)
    const keys: Array<{ at: (index: number) => FormulaValue; direction: number }> = []
    if (name === 'SORT') {
      const key = formulaInteger(context, 1, 1) - 1, direction = formulaInteger(context, 2, 1)
      if (key < 0 || key >= (byColumn ? source.rows : source.columns) || ![-1, 1].includes(direction)) failFormula('#VALUE!')
      keys.push({ direction, at: index => byColumn ? source.at(key, index) : source.at(index, key) })
    } else for (let index = 1; index < context.count; index += 2) {
      const matrix = index === 1 ? firstKey! : context.matrix(index)
      const direction = formulaInteger(context, index + 1, 1)
      // ONLYOFFICE 9.4 SORTBY accepts row or column keys on one common axis.
      if (matrix.rows !== (byColumn ? 1 : size) || matrix.columns !== (byColumn ? size : 1) || ![-1, 1].includes(direction)) failFormula('#VALUE!')
      keys.push({ direction, at: offset => byColumn ? matrix.at(0, offset) : matrix.at(offset, 0) })
    }
    order.sort((left, right) => {
      for (const key of keys) {
        const comparison = formulaValueCompare(key.at(left), key.at(right)) * key.direction
        if (comparison) return comparison
      }
      return left - right
    })
    return selectFormulaMatrix(source, source.rows, source.columns,
      (row, column) => ({ row: byColumn ? row : order[row]!, column: byColumn ? order[column]! : column }))
  }
  if (name === 'XMATCH' || name === 'XLOOKUP' || name === 'LOOKUP') {
    formulaArity(context, name === 'XLOOKUP' ? 3 : 2, name === 'XLOOKUP' ? 6 : name === 'LOOKUP' ? 3 : 4)
    const lookup = context.scalar(0), source = context.matrix(1), vertical = source.columns === 1 || name === 'LOOKUP' && source.rows >= source.columns
    if (!vertical && source.rows !== 1 && name !== 'LOOKUP') failFormula('#VALUE!')
    const matchMode = name === 'LOOKUP' ? -1 : formulaInteger(context, name === 'XMATCH' ? 2 : 4, 0), searchMode = name === 'LOOKUP' ? 1 : formulaInteger(context, name === 'XMATCH' ? 3 : 5, 1)
    if (![0, -1, 1, 2].includes(matchMode) || ![-2, -1, 1, 2].includes(searchMode)) failFormula('#VALUE!')
    const length = vertical ? source.rows : source.columns, reverse = searchMode < 0, indices = Array.from({ length }, (_, index) => reverse ? length - index - 1 : index)
    let selected = -1, best: FormulaValue = null
    for (const index of indices) {
      const value = source.at(vertical ? index : 0, vertical ? 0 : index)
      if (isFormulaError(value)) continue
      const comparison = formulaValueCompare(value, lookup)
      if (matchMode === 2 ? formulaMatches(value, lookup) : comparison === 0) { selected = index; break }
      if ((matchMode === -1 && comparison < 0 || matchMode === 1 && comparison > 0)
        && (selected < 0 || formulaValueCompare(value, best) * matchMode < 0)) { selected = index; best = value }
    }
    if (selected < 0) return name === 'XLOOKUP' && context.count > 3 ? materializeFormulaMatrix(context.matrix(3)) : formulaError('#N/A')
    if (name === 'XMATCH') return selected + 1
    const result = context.count > 2 ? context.matrix(2) : source
    if ((vertical ? result.rows : result.columns) !== length) failFormula('#VALUE!')
    if (name === 'LOOKUP' && context.count === 2) return vertical ? matrixItem(result, selected, result.columns - 1) : matrixItem(result, result.rows - 1, selected)
    return selectFormulaMatrix(result, vertical ? 1 : result.rows, vertical ? result.columns : 1,
      (row, column) => ({ row: vertical ? selected : row, column: vertical ? column : selected }))
  }
  if (name === 'BYROW' || name === 'BYCOL' || name === 'MAP' || name === 'MAKEARRAY' || name === 'REDUCE' || name === 'SCAN') {
    if (name === 'MAKEARRAY') {
      formulaArity(context, 3)
      const rows = formulaInteger(context, 0), columns = formulaInteger(context, 1)
      if (rows < 1 || columns < 1 || rows * columns > MAX_FORMULA_ARRAY_CELLS) failFormula('#VALUE!')
      const values: FormulaValue[] = [], presentations: Record<number, FormulaPresentation> = {}
      for (let row = 0; row < rows; row++) for (let column = 0; column < columns; column++) {
        appendLambdaScalar(context.invoke(2, [row + 1, column + 1]), values, presentations)
      }
      return formulaArray(rows, columns, values, presentations)
    }
    if (name === 'REDUCE' || name === 'SCAN') {
      formulaArity(context, 3)
      const source = context.matrix(1), values: FormulaValue[] = [], presentations: Record<number, FormulaPresentation> = {}, initial = matrixItem(context.matrix(0), 0, 0)
      let accumulator: FormulaValue | FormulaArrayResult = initial
      for (const row of matrixRows(source)) for (const value of row) {
        accumulator = context.invoke(2, [accumulator, value])
        appendLambdaScalar(accumulator, values, presentations)
      }
      return name === 'REDUCE' ? accumulator : formulaArray(source.rows, source.columns, values, presentations)
    }
    if (name === 'MAP') {
      formulaArity(context, 2, 255)
      const matrices = Array.from({ length: context.count - 1 }, (_, index) => context.matrix(index)), first = matrices[0]!
      if (matrices.some(matrix => matrix.rows !== first.rows || matrix.columns !== first.columns)) failFormula('#VALUE!')
      const values: FormulaValue[] = [], presentations: Record<number, FormulaPresentation> = {}
      for (let row = 0; row < first.rows; row++) for (let column = 0; column < first.columns; column++) {
        appendLambdaScalar(context.invoke(context.count - 1, matrices.map(matrix => matrixItem(matrix, row, column))), values, presentations)
      }
      return formulaArray(first.rows, first.columns, values, presentations)
    }
    formulaArity(context, 2)
    const source = context.matrix(0), byRow = name === 'BYROW', values: FormulaValue[] = [], presentations: Record<number, FormulaPresentation> = {}
    for (let index = 0; index < (byRow ? source.rows : source.columns); index++) {
      const part = selectFormulaMatrix(source, byRow ? 1 : source.rows, byRow ? source.columns : 1,
        (row, column) => ({ row: byRow ? index : row, column: byRow ? column : index }))
      const result = context.invoke(1, [part])
      appendLambdaScalar(result, values, presentations)
    }
    return formulaArray(byRow ? source.rows : 1, byRow ? 1 : source.columns, values, presentations)
  }
  if (name === 'ARRAYTOTEXT' || name === 'VALUETOTEXT') {
    formulaArity(context, 1, 2)
    const format = formulaInteger(context, 1, 0)
    if (format !== 0 && format !== 1) failFormula('#VALUE!')
    const source = context.matrix(0), strict = (value: FormulaValue) => typeof value === 'string' && format === 1 ? `"${value.replaceAll('"', '""')}"` : context.text(value)
    if (name === 'VALUETOTEXT') return strict(context.scalar(0))
    const rows = matrixRows(source).map(row => row.map(strict).join(', '))
    return format === 1 ? `{${rows.join('; ')}}` : rows.join(', ')
  }
  if (name === 'TEXTSPLIT') {
    formulaArity(context, 2, 6)
    const text = context.text(context.scalar(0)), ignoreEmpty = context.truth(context.scalar(3, false)), matchMode = formulaInteger(context, 4, 0), pad = context.scalar(5, formulaError('#N/A'))
    if (matchMode !== 0 && matchMode !== 1) failFormula('#VALUE!')
    const delimiters = (index: number) => context.has(index) ? matrixRows(context.matrix(index)).flat().map(value => context.text(value)).filter(Boolean) : []
    const columns = delimiters(1), rows = delimiters(2)
    if (!columns.length && !rows.length) failFormula('#VALUE!')
    const split = (value: string, separators: string[]) => {
      if (!separators.length) return [value]
      const pattern = separators.map(separator => separator.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|')
      return value.split(new RegExp(pattern, matchMode === 1 ? 'iu' : 'u')).filter(part => !ignoreEmpty || part !== '')
    }
    const result = split(text, rows).map(row => split(row, columns)), width = result.reduce((maximum, row) => Math.max(maximum, row.length), 0)
    return arrayRows(result.map(row => Array.from({ length: width }, (_, column) => row[column] ?? pad)))
  }
  if (name === 'FORMULATEXT') {
    formulaArity(context, 1)
    const reference = context.reference(0), cell = reference?.sheet.cells[`${reference.row}:${reference.column}`]
    return cell?.formula && cell.formula.length <= 8192 ? cell.formula : formulaError('#N/A')
  }
  if (name === 'ENCODEURL') { formulaArity(context, 1); return encodeURIComponent(context.text(context.scalar(0))) }
  if (name === 'FILTERXML') {
    formulaArity(context, 2)
    const xml = context.text(context.scalar(0)), xpath = context.text(context.scalar(1)).trim(), tag = /^\/\/([A-Za-z0-9_.-]+)(?:\/text\(\))?$/.exec(xpath)?.[1]
    if (!tag || xml.length > 16 * 1024 * 1024 || /<!DOCTYPE|<!ENTITY/i.test(xml)) failFormula('#VALUE!')
    const values: FormulaValue[] = [], pattern = new RegExp(`<${tag}>([\\s\\S]*?)<\\/${tag}>`, 'g')
    for (const match of xml.matchAll(pattern)) values.push(match[1]!.replace(/&#(x[0-9a-f]+|\d+);|&(lt|gt|amp|quot|apos);/gi,
      (_entity, number: string | undefined, name: string | undefined) => {
        if (!number) return ({ lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" }[name!.toLowerCase()] ?? '')
        const code = number.toLowerCase().startsWith('x') ? parseInt(number.slice(1), 16) : Number(number)
        if (!Number.isInteger(code) || code < 1 || code > 0x10ffff || code >= 0xd800 && code <= 0xdfff) failFormula('#VALUE!')
        return String.fromCodePoint(code)
      }))
    return values.length ? formulaArray(values.length, 1, values) : formulaError('#VALUE!')
  }
  return undefined
}
