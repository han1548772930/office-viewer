import type { FormulaEvaluationOptions } from '../formula/formula-types.ts'
import { canEditProtectedRanges, canEditWorksheetProtection, canViewProtectedRanges, canViewWorksheetProtection } from '../sheet-protection/range-protection.ts'

/** Formula reads and calculated spill publication use the same host/user permissions as editing. */
export function sheetFormulaHostPolicy(userId: string): Pick<FormulaEvaluationOptions, 'canReadCell' | 'canReadRange' | 'canSpillRange'> {
  return {
    canReadCell: (sheet, row, column) => canViewWorksheetProtection(sheet, userId) && canViewProtectedRanges(sheet,
      [{ startRow: row, endRow: row, startCol: column, endCol: column }], userId),
    canReadRange: (sheet, range) => canViewWorksheetProtection(sheet, userId) && canViewProtectedRanges(sheet, [range], userId),
    canSpillRange: (sheet, range) => canViewWorksheetProtection(sheet, userId) && canViewProtectedRanges(sheet, [range], userId)
      && canEditWorksheetProtection(sheet, userId) && canEditProtectedRanges(sheet, [range], userId),
  }
}
