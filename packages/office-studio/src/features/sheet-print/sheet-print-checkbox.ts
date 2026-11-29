import type { WorkbookModel } from '../../domain/model.ts'
import { dataValidationsAt } from '../sheet-validation/validation-engine.ts'
import { sheetCheckboxRuleValues, sheetCheckboxState } from '../sheet-validation/validation-checkbox.ts'
import { sheetValidationCellValue, sheetValidationFormulaValue } from '../sheet-validation/validation-value-read.ts'
import { isFormulaError } from '../formula/formula-types.ts'

export function createSheetPrintCheckboxReader(workbook: WorkbookModel, canRead: (sheetId: string, range: import('../../domain/model.ts').CellRange) => boolean) {
  const cache = new Map<string, { checked: boolean } | undefined>()
  return (sheetId: string, row: number, column: number): { checked: boolean } | undefined => {
    const key = `${sheetId}\0${row}:${column}`
    if (cache.has(key)) return cache.get(key)
    const sheet = workbook.sheets.find(sheet => sheet.id === sheetId), rule = sheet && dataValidationsAt(sheet, row, column).find(rule => rule.type === 'checkbox')
    if (!sheet || !rule) { cache.set(key, undefined); return undefined }
    let sourceFailure: unknown
    const read = (source: typeof sheet, range: import('../../domain/model.ts').CellRange) => {
      try { return canRead(source.id, range) } catch (error) { sourceFailure = error; throw error }
    },
      values = sheetCheckboxRuleValues(rule, (formula, anchor) => sheetValidationFormulaValue(formula, workbook, sheetId, anchor, read)),
      actual = sheetValidationCellValue(workbook, sheet, row, column, read), cell = sheet.cells[`${row}:${column}`],
      state = !isFormulaError(actual) && sheetCheckboxState(values, actual, !!cell?.richText?.length, !!cell?.image),
      result = state && state.renderable ? { checked: state.checked } : undefined
    if (sourceFailure) throw sourceFailure
    cache.set(key, result); return result
  }
}
