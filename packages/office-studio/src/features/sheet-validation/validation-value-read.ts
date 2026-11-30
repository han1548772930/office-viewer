import type { CellRange, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import { evaluateFormula, evaluateFormulaReference, type FormulaReferenceCellVisitor } from '../formula/formula-engine.ts'
import { formulaError, type FormulaErrorValue, type FormulaEvaluationOptions, type FormulaResolvedReference, type FormulaValue } from '../formula/formula-types.ts'
import { workbookFormulaClockOptions } from '../formula/workbook-formula-clock.ts'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../sheet-protection/range-protection.ts'

export type SheetValidationSourceReader = (sheet: SpreadsheetSheet, range: CellRange) => boolean

const volatileFormula = /^\s*=.*\b(?:NOW|TODAY|RAND|RANDARRAY|RANDBETWEEN)\s*\(/is

export function hasVolatileValidationSource(workbook: WorkbookModel): boolean {
  return workbook.sheets.some(sheet => sheet.dataValidations?.some(rule =>
    volatileFormula.test(rule.formula1 ?? '') || volatileFormula.test(rule.formula2 ?? '')))
}

export function sheetValidationSourceReader(userId?: string): SheetValidationSourceReader | undefined {
  return userId === undefined ? undefined : (sheet, range) => canViewWorksheetProtection(sheet, userId)
    && canViewProtectedRanges(sheet, [range, ...sheet.mergedRanges.filter(merge => merge.startRow <= range.endRow
      && merge.endRow >= range.startRow && merge.startCol <= range.endCol && merge.endCol >= range.startCol)], userId)
}

/** Permission policy is passed into the shared formula engine, including nested formula dependencies. */
export function sheetValidationFormulaValue(formula: string, workbook: WorkbookModel, sheetId: string,
  position?: { row: number; column: number }, canReadSource?: SheetValidationSourceReader): FormulaValue {
  return evaluateFormula(formula, workbook, sheetId, formulaReadOptions(workbook, position, canReadSource))
}

/** Names and dynamic candidates preserve the shared engine's reference result instead of reparsing formula text. */
export function sheetValidationFormulaReference(formula: string, workbook: WorkbookModel, sheetId: string,
  position: { row: number; column: number } | undefined, canReadSource: SheetValidationSourceReader | undefined,
  visitCell: FormulaReferenceCellVisitor): FormulaResolvedReference | FormulaErrorValue {
  return evaluateFormulaReference(formula, workbook, sheetId, formulaReadOptions(workbook, position, canReadSource), visitCell)
}

function formulaReadOptions(workbook: WorkbookModel, position?: { row: number; column: number },
  canReadSource?: SheetValidationSourceReader): FormulaEvaluationOptions {
  return { ...workbookFormulaClockOptions(workbook), formulaCell: position, canReadRange: canReadSource,
    canReadCell: canReadSource && ((sheet, row, column) => canReadSource(sheet,
      { startRow: row, endRow: row, startCol: column, endCol: column })) }
}

export function sheetValidationCellValue(workbook: WorkbookModel, sheet: SpreadsheetSheet, row: number, column: number,
  canReadSource?: SheetValidationSourceReader): FormulaValue {
  if (canReadSource && !canReadSource(sheet, { startRow: row, endRow: row, startCol: column, endCol: column })) return formulaError('#REF!')
  const cell = sheet.cells[`${row}:${column}`]
  return cell?.formula ? sheetValidationFormulaValue(cell.formula, workbook, sheet.id, { row, column }, canReadSource) : cell?.value ?? null
}
