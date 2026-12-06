import { createBlankSheet, type SpreadsheetSheet } from '../../domain/model.ts'
import { formulaError, type FormulaArrayResult, type FormulaValue, type FormulaPresentation } from './formula-types.ts'

export const MAX_FORMULA_ARRAY_CELLS = 1_000_000
export interface FormulaMatrix {
  rows: number
  columns: number
  referenced: boolean
  calculatedArray?: boolean
  at(row: number, column: number): FormulaValue
  presentationAt?(row: number, column: number): FormulaPresentation | undefined
}
const calculatedArrays = new WeakMap<SpreadsheetSheet, FormulaArrayResult>()
const calculatedSheets = new WeakMap<FormulaArrayResult, SpreadsheetSheet>()
let arraySequence = 0

export function formulaArray(rows: number, columns: number, values: FormulaValue[], presentations?: Record<number, FormulaPresentation>): FormulaArrayResult | ReturnType<typeof formulaError> {
  if (!Number.isSafeInteger(rows) || !Number.isSafeInteger(columns) || rows < 1 || columns < 1) return formulaError('#CALC!')
  if (rows * columns > MAX_FORMULA_ARRAY_CELLS || values.length !== rows * columns) return formulaError('#NUM!')
  return { kind: 'array', rows, columns, values, ...(presentations && Object.keys(presentations).length ? { presentations } : {}) }
}
export function formulaArraySheet(array: FormulaArrayResult): SpreadsheetSheet {
  const retained = calculatedSheets.get(array)
  if (retained) return retained
  const sheet = createBlankSheet(`\u0000formula-array-${++arraySequence}`)
  sheet.id = sheet.name; sheet.rowCount = array.rows; sheet.columnCount = array.columns
  // Calculated matrices are read through formulaArrayCell. Do not duplicate a million
  // values into author cells with IDs, styles and metadata merely to represent a range.
  sheet.cells = {}
  calculatedArrays.set(sheet, array)
  calculatedSheets.set(array, sheet)
  return sheet
}
export function formulaCalculatedArray(sheet: SpreadsheetSheet): FormulaArrayResult | undefined { return calculatedArrays.get(sheet) }
export function formulaArrayCell(sheet: SpreadsheetSheet, row: number, column: number): FormulaValue {
  const array = calculatedArrays.get(sheet)
  return array && row >= 0 && row < array.rows && column >= 0 && column < array.columns
    ? array.values[row * array.columns + column]! : formulaError('#REF!')
}
export function materializeFormulaMatrix(matrix: FormulaMatrix): FormulaArrayResult | ReturnType<typeof formulaError> {
  if (matrix.rows * matrix.columns > MAX_FORMULA_ARRAY_CELLS) return formulaError('#NUM!')
  const values: FormulaValue[] = []
  const presentations: Record<number, FormulaPresentation> = {}
  for (let row = 0; row < matrix.rows; row++) for (let column = 0; column < matrix.columns; column++) {
    const presentation = matrix.presentationAt?.(row, column)
    if (presentation) presentations[values.length] = presentation
    values.push(matrix.at(row, column))
  }
  return formulaArray(matrix.rows, matrix.columns, values, presentations)
}
/** Excel broadcasts only singleton axes; incompatible axes retain #N/A cells. */
export function broadcastFormulaMatrices(matrices: readonly FormulaMatrix[], calculate: (values: FormulaValue[]) => FormulaValue): FormulaArrayResult | FormulaValue {
  const rows = Math.max(1, ...matrices.map(matrix => matrix.rows)), columns = Math.max(1, ...matrices.map(matrix => matrix.columns))
  if (rows * columns > MAX_FORMULA_ARRAY_CELLS) return formulaError('#NUM!')
  const values: FormulaValue[] = []
  for (let row = 0; row < rows; row++) for (let column = 0; column < columns; column++) {
    values.push(calculate(matrices.map(matrix => (matrix.rows !== 1 && row >= matrix.rows) || (matrix.columns !== 1 && column >= matrix.columns)
      ? formulaError('#N/A') : matrix.at(matrix.rows === 1 ? 0 : row, matrix.columns === 1 ? 0 : column))))
  }
  return rows === 1 && columns === 1 ? values[0]! : formulaArray(rows, columns, values)
}
export function formulaMatrixFromArray(array: FormulaArrayResult): FormulaMatrix {
  return { rows: array.rows, columns: array.columns, referenced: false, calculatedArray: true, at: (row, column) => array.values[row * array.columns + column]!,
    presentationAt: (row, column) => array.presentations?.[row * array.columns + column] }
}
/** Value-preserving transforms keep hyperlinks and in-cell image results with their original source cell. */
export function selectFormulaMatrix(source: FormulaMatrix, rows: number, columns: number,
  locate: (row: number, column: number) => { row: number; column: number } | undefined,
  pad: FormulaValue = formulaError('#N/A')): FormulaArrayResult | FormulaValue {
  return materializeFormulaMatrix({ rows, columns, referenced: false,
    at: (row, column) => { const position = locate(row, column); return position ? source.at(position.row, position.column) : pad },
    presentationAt: (row, column) => { const position = locate(row, column); return position ? source.presentationAt?.(position.row, position.column) : undefined },
  })
}
