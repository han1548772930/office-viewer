import { SheetDataValidationTypes, isSheetListValidation } from '../../domain/sheet-validation-types.ts'
import { SheetAxes, SheetAxisEditKinds } from '../../domain/sheet-axis-structure.ts'
import { mapSparklineReferences } from '../sparkline/sparkline-references.ts'
import { sheetTableTotalsSourceCells } from '../sheet-tables/sheet-table-totals-source.ts'
import type { CellRange, SheetTableModel, WorkbookModel } from '../../domain/model.ts'
import { inverseSheetCellShiftPosition, type SheetCellShiftEdit } from '../../domain/sheet-cell-shift.ts'
import { invalidateFormulaTableColumns } from '../formula/formula-structured-column-edit.ts'
import { rewriteFormulaImportCell } from '../formula/formula-import-context.ts'
import { rewriteWorkbookFormulaDefinedNames } from '../formula/formula-defined-names.ts'
import { transformFormulaReferenceAreasForCellShift } from '../formula/formula-reference-areas.ts'
import { mapConditionalFormatFormulas } from '../conditional-formatting/conditional-format-formulas.ts'

const contains = (range: CellRange, row: number, col: number): boolean => row >= range.startRow && row <= range.endRow && col >= range.startCol && col <= range.endCol

/** Coordinate rewrites already ran for cell/rule/name formulas. Table metadata
 * formulas need the same mapping; removed structured fields then become #REF!
 * in every modeled owner, with implicit references bound to the original cell. */
export function rewriteWorkbookTableColumnReferences(workbook: WorkbookModel, original: WorkbookModel,
  table: SheetTableModel, edit: SheetCellShiftEdit): void {
  const removed = new Set(edit.axis === SheetAxes.Column && edit.kind === SheetAxisEditKinds.Delete ? table.columns.slice(edit.start - table.range.startCol,
    edit.start - table.range.startCol + edit.count).map(column => column.name.toLowerCase()) : [])
  const current = workbook.tables!.find(candidate => candidate.id === table.id)!
  const hidden = new Set(Object.values(current.totalsRowSource?.columns ?? {}).map(source => source.cell))
  const targetName = original.sheets.find(sheet => sheet.id === table.sheetId)!.name
  const rewrite = (formula: string, implicit = false): string => invalidateFormulaTableColumns(formula, table.name, removed, implicit)
  for (const sheet of workbook.sheets) {
    const local = sheet.id === table.sheetId
    for (const cell of [...Object.values(sheet.cells), ...sheetTableTotalsSourceCells(workbook, sheet.id)]) {
      const point = local ? inverseSheetCellShiftPosition(cell.row, cell.col, edit) : undefined
      const implicit = !!point && contains(table.range, point.row, point.col) || local && hidden.has(cell)
      if (cell.formula) rewriteFormulaImportCell(cell, rewrite(cell.formula, implicit))
      if (cell.sparkline) cell.sparkline = mapSparklineReferences(cell.sparkline, text => rewrite(text, implicit))
    }
    const ownsRanges = (ranges: readonly CellRange[]): boolean => local && ranges.length > 0 && ranges.every(range =>
      contains(current.range, range.startRow, range.startCol) && contains(current.range, range.endRow, range.endCol))
    if (sheet.conditionalFormats) sheet.conditionalFormats = sheet.conditionalFormats.map(rule =>
      mapConditionalFormatFormulas(rule, formula => rewrite(formula, ownsRanges(rule.ranges))))
    if (sheet.dataValidations) sheet.dataValidations = sheet.dataValidations.map(rule => {
      if (rule.type === SheetDataValidationTypes.Checkbox) return rule
      const implicit = ownsRanges(rule.ranges)
      return { ...rule,
        ...(rule.formula1 && (!isSheetListValidation(rule.type) || rule.formula1.trimStart().startsWith('='))
          ? { formula1: rewrite(rule.formula1, implicit) } : {}),
        ...(rule.formula2 ? { formula2: rewrite(rule.formula2, implicit) } : {}),
      }
    })
  }
  rewriteWorkbookFormulaDefinedNames(workbook, formula => rewrite(formula))
  for (const candidate of workbook.tables ?? []) {
    const owner = original.sheets.find(sheet => sheet.id === candidate.sheetId)?.name
    const implicit = candidate.id === table.id
    for (const column of candidate.columns) for (const key of ['formula', 'totalsRowFormula'] as const) {
      const formula = column[key]
      // The fixed table row operation retains its first-data-row template.
      // Existing cells move normally; newly inserted/appended rows are filled
      // from this definition at the new first-data anchor, not a moved cell.
      if (edit.axis === SheetAxes.Row && candidate.id === table.id && key === 'formula') continue
      if (typeof formula === 'string') column[key] = rewrite(transformFormulaReferenceAreasForCellShift(formula, edit, owner, targetName), implicit)
    }
  }
}
