import type { SpreadsheetCell, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import { validateSheetDataValidationChanges, type SheetValidationResult } from '../sheet-validation/validation-engine.ts'
import { sheetValidationSourceReader } from '../sheet-validation/validation-value-read.ts'

export interface SheetRangeValidationContext { userId?: string; region?: string }

function contentIdentity(cell: SpreadsheetCell | undefined): string {
  return JSON.stringify([cell?.value ?? null, cell?.formula ?? null, cell?.richText ?? null])
}

/** Return warnings and STOP failures from the complete candidate, including
 * generated calculated cells and formulas on other worksheets. */
export function validateSheetRangeChangedValues(before: SpreadsheetSheet, after: WorkbookModel, sheetId: string,
  context: SheetRangeValidationContext = {}): SheetValidationResult {
  const sheet = after.sheets.find(candidate => candidate.id === sheetId)
  if (!sheet) throw new Error('找不到目标工作表。')
  if (!sheet.dataValidations?.length) return { valid: true, blocked: false, issues: [] }
  const positions = [...new Set([...Object.keys(before.cells), ...Object.keys(sheet.cells)])].flatMap(key => {
    const previous = before.cells[key], next = sheet.cells[key]
    if (contentIdentity(previous) === contentIdentity(next)) return []
    const cell = next ?? previous!
    return [{ row: cell.row, column: cell.col }]
  })
  return validateSheetDataValidationChanges(after, sheetId, positions, sheetValidationSourceReader(context.userId), context.region)
}

/** Validate the complete candidate before any range-edit transaction is committed. */
export function assertSheetRangeChangedValuesValid(before: SpreadsheetSheet, after: WorkbookModel, sheetId: string,
  context: SheetRangeValidationContext = {}): void {
  const validation = validateSheetRangeChangedValues(before, after, sheetId, context)
  if (validation.blocked) throw new Error(validation.issues.find(issue => issue.severity === 'stop')?.message ?? '内容未通过数据验证，数据没有修改。')
}
