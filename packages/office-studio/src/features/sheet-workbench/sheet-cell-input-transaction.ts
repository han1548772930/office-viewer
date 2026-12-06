import type { CellRange, WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import { applySheetTableWriteExpansion, planSheetTableTabNavigation, type SheetTableTabSelection } from '../sheet-tables/sheet-table-auto-expand.ts'
import { planSheetTableRowCommand, SheetTableRowMergeConfirmationError } from '../sheet-tables/sheet-table-rows.ts'
import type { SheetCellShiftEdit } from '../../domain/sheet-cell-shift.ts'
import { planSheetCellInput, type SheetCellInputCommandInput, type SheetCellInputCommandResult, type SheetCellInputDefaults } from './sheet-cell-input-command.ts'
import { compactSheetClipboardRanges } from './sheet-clipboard-changes.ts'
import { assertSheetClipboardWorkbookChangesEditable } from './sheet-clipboard-permissions.ts'
import { validateSheetRangeChangedValues } from './sheet-range-editor-validation.ts'
import { applyWorkbookTableConfigResources } from './sheet-table-config-resources.ts'
import { normalizeSheetSelection, resolveVisibleSheetSelection, type SheetSelectionState } from './sheet-selection.ts'
import { clearSpreadsheetCellContent } from './sheet-clear-command.ts'
import { sheetRangeContainsCell, sheetRangesIntersect } from './sheet-range-command.ts'
import { recalculateWorkbookFormulas } from '../formula/formula-engine.ts'
import { sheetFormulaHostPolicy } from './sheet-formula-policy.ts'
import type { SheetExternalFormulaCommit } from './sheet-formula-external-reference.ts'

export interface SheetCellInputTransactionPlan {
  workbook: WorkbookModel
  result: SheetCellInputCommandResult
  affected: Record<string, CellRange[]>
  navigation?: { row: number; column: number }
  edit?: SheetCellShiftEdit
}

/** Use the same merged/visible selection normalization as the editor. Call
 * again on the committed workbook because recalculation can change filters. */
export function resolveSheetCellInputNavigationSelection(workbook: WorkbookModel, sheetId: string,
  point: { row: number; column: number }): SheetSelectionState {
  const sheet = workbook.sheets.find(sheet => sheet.id === sheetId)
  if (!sheet) throw new Error('输入导航的工作表已移除。')
  const selection = normalizeSheetSelection([{ startRow: point.row, endRow: point.row, startCol: point.column, endCol: point.column, rangeType: 0 }], sheet,
    { primary: point, activeRangeIndex: 0 })
  const filtered = (workbook.tables ?? []).filter(table => table.sheetId === sheetId).flatMap(table => table.autoFilter?.filteredRows ?? [])
  return resolveVisibleSheetSelection(selection, { ...sheet, rowCount: sheet.rowCount ?? 1_048_576, columnCount: sheet.columnCount ?? 16_384,
    filteredRows: sheet.autoFilter?.filteredRows }, filtered)
}

/** Input, metadata growth, generated formulas and physical Tab append share
 * one detached candidate. No intermediate input or selection is published. */
export function planSheetCellInputTransaction(workbook: WorkbookModel, input: SheetCellInputCommandInput,
  defaults: SheetCellInputDefaults, selection?: SheetTableTabSelection | null, external?: SheetExternalFormulaCommit): SheetCellInputTransactionPlan {
  const plan = planSheetCellInput(workbook, input, { ...defaults, deferValidation: true, preparedFormula: external?.formula })
  if (!plan.result.accepted) return { workbook, result: plan.result, affected: {} }
  // An unchanged edit may still navigate. Keep the source read-only until an
  // actual content write is needed; the table-row planner detaches its own
  // structural candidate when Tab appends a row.
  let candidate = plan.result.changed || external ? cloneModel(workbook) : workbook
  if (external) candidate.externalLinks = external.catalog
  if (plan.result.changed && plan.cell) {
    const sheet = candidate.sheets.find(sheet => sheet.id === input.sheetId)!
    const array = input.arrayRange
    if (array) for (const [key, cell] of Object.entries(sheet.cells)) {
      if (key !== plan.cell.id && sheetRangeContainsCell(array, cell.row, cell.col)) sheet.cells[key] = clearSpreadsheetCellContent(cell)
    }
    sheet.cells[plan.cell.id] = cloneModel(plan.cell)
    if (!array && !plan.formattingOnly) {
      const { row, column } = plan.position
      const expansion = applySheetTableWriteExpansion(candidate, workbook, { sheetId: input.sheetId, source: 'input',
        ranges: [{ startRow: row, endRow: row, startCol: column, endCol: column }] })
      for (const tableId of expansion.tableIds) applyWorkbookTableConfigResources(candidate, workbook, tableId)
    }
  }
  // Explicit API input may target a different cell from the editor selection.
  // Such a write cannot use that unrelated selection to append a table row.
  const targetSelected = selection?.primary?.row === plan.position.row && selection.primary.column === plan.position.column
  const navigation = input.navigation && targetSelected
    ? planSheetTableTabNavigation(candidate, input.sheetId, selection, { shift: input.navigation === 'shift-tab' }) : undefined
  let edit: SheetCellShiftEdit | undefined, structuralAffected: Record<string, CellRange[]> = {}
  if (navigation?.append) {
    const append = planSheetTableRowCommand(candidate, { unitId: input.unitId, sheetId: input.sheetId, tableId: navigation.tableId,
      index: navigation.append.index, count: navigation.append.count, dismantlePartialMerges: input.dismantleMerges },
    'insert', defaults.userId, defaults.region)
    if (append.requiresConfirmation) throw new SheetTableRowMergeConfirmationError(append.mergeRanges)
    candidate = append.workbook; edit = append.edit; structuralAffected = append.affected
  }
  if (candidate === workbook) return { workbook, affected: {}, navigation: navigation?.nextCell,
    result: { ...plan.result, changed: false } }
  const affected = assertSheetClipboardWorkbookChangesEditable(workbook, candidate, defaults.userId)
  for (const [sheetId, ranges] of Object.entries(structuralAffected)) affected[sheetId] = compactSheetClipboardRanges([...(affected[sheetId] ?? []), ...ranges])
  if (input.arrayRange) affected[input.sheetId] = compactSheetClipboardRanges([...(affected[input.sheetId] ?? []), input.arrayRange])
  // Only intersecting validation rules require the calculated output before the
  // transaction commits; the preview is never the author/history candidate.
  const array = input.arrayRange, targetSheet = workbook.sheets.find(sheet => sheet.id === input.sheetId)
  const validationCandidate = array && plan.cell?.formula
    && targetSheet?.dataValidations?.some(rule => rule.ranges.some(range => sheetRangesIntersect(range, array)))
    ? recalculateWorkbookFormulas(candidate, undefined, { ...sheetFormulaHostPolicy(defaults.userId), initialCalculation: 'whenEmpty' }).workbook : candidate
  const validations = workbook.sheets.map(sheet => {
    const key = `${plan.position.row}:${plan.position.column}`
    // Inline formatting keeps the pre-existing value's validation status.
    // Appended/generated cells still validate against their real old values.
    const before = plan.formattingOnly && sheet.id === input.sheetId ? { ...sheet, cells: { ...sheet.cells,
      [key]: candidate.sheets.find(next => next.id === sheet.id)!.cells[key]! } } : sheet
    return validateSheetRangeChangedValues(before, sheet.id === input.sheetId ? validationCandidate : candidate, sheet.id, defaults)
  })
  const issues = validations.flatMap(validation => validation.issues)
  if (validations.some(validation => validation.blocked)) {
    const issue = issues.find(value => value.severity === 'stop')!
    return { workbook, affected: {}, result: { accepted: false, changed: false, reason: 'validation', issues: cloneModel(issues),
      message: `${issue.title}：${issue.message}` } }
  }
  return { workbook: candidate, affected, edit, navigation: navigation?.nextCell,
    result: { accepted: true, changed: !equivalentModelData(workbook, candidate, ['modified', 'activeSheetId']), issues: cloneModel(issues) } }
}
