import { SheetDataValidationTypes, isSheetListValidation } from '../../domain/sheet-validation-types.ts'
import { mapSparklineReferences } from '../sparkline/sparkline-references.ts'
import { sheetTableTotalsSourceCells, reconcileSheetTableTotalsRowSources } from '../sheet-tables/sheet-table-totals-source.ts'
import type { CellRange, WorkbookModel } from '../../domain/model.ts'
import { mapConditionalFormatFormulas } from '../conditional-formatting/conditional-format-formulas.ts'
import { indexFormulaDefinedNames, resolveFormulaDefinedName, rewriteWorkbookFormulaDefinedNames } from '../formula/formula-defined-names.ts'
import { rewriteFormulaImportCell, rewriteFormulaImportTableAliases } from '../formula/formula-import-context.ts'
import { invalidateFormulaTableColumns } from '../formula/formula-structured-column-edit.ts'
import { renameFormulaTableReferences } from '../formula/formula-table-rename.ts'
import { reconcileSlicerConnectionResources } from '../slicer/slicer-connections-lifecycle.ts'
import { refreshSheetTableFilter } from '../sheet-tables/sheet-table-filter.ts'

const contains = (range: CellRange, row: number, col: number): boolean => row >= range.startRow && row <= range.endRow
  && col >= range.startCol && col <= range.endCol

/** Metadata edits change the table's footprint, not worksheet coordinates.
 * Every modeled expression and table-bound control uses the same old identity.
 * Static-range chart/pivot sources retain their authored ranges. */
export function applyWorkbookTableConfigResources(candidate: WorkbookModel, original: WorkbookModel, tableId: string): void {
  rewriteWorkbookTableReferences(candidate, original, tableId)
  reconcileSheetTableTotalsRowSources(candidate, original)
  // Reconciliation also removes disconnected table caches for deleted fields.
  // It never treats a static pivot source equal to a table range as a binding.
  reconcileSlicerConnectionResources(original, candidate)
  for (const table of candidate.tables ?? []) {
    const sheet = candidate.sheets.find(sheet => sheet.id === table.sheetId)
    if (sheet) refreshSheetTableFilter(sheet, table, candidate)
  }
}

/** Table configuration uses the original cell coordinates. Axis edits have
 * already relocated cells, so implicit references use the surviving footprint. */
export function rewriteWorkbookTableReferences(candidate: WorkbookModel, original: WorkbookModel, tableId: string,
  relocatedRange?: CellRange | null): void {
  const before = original.tables?.find(table => table.id === tableId), after = candidate.tables?.find(table => table.id === tableId)
  if (!before) throw new RangeError('找不到表格配置的原始目标。')
  if (after && after.sheetId !== before.sheetId) throw new RangeError('表格配置不能隐式移动到其他工作表。')
  const remaining = new Set(after?.columns.map(column => column.id) ?? [])
  const removed = new Set(before.columns.filter(column => !remaining.has(column.id)).map(column => column.name.toLowerCase()))
  const renamed = before.name !== after?.name
  if (renamed || removed.size) {
    const hidden = new Set(Object.values(after?.totalsRowSource?.columns ?? {}).map(source => source.cell))
    const names = indexFormulaDefinedNames(original)
    const byName = new Map(original.sheets.map(sheet => [sheet.name.toLowerCase(), sheet.id]))
    const rewrite = (formula: string, owner: string, implicit = false): string => {
      const invalidated = after ? invalidateFormulaTableColumns(formula, before.name, removed, implicit) : formula
      return renamed ? renameFormulaTableReferences(invalidated, before.name, after?.name,
        qualifier => {
          const sheetId = qualifier ? byName.get(qualifier.toLowerCase()) : owner
          return sheetId !== undefined && resolveFormulaDefinedName(names, before.name, sheetId) === undefined
        }, implicit) : invalidated
    }
    for (const sheet of candidate.sheets) {
      const local = sheet.id === before.sheetId && relocatedRange !== null
      const range = relocatedRange ?? before.range
      for (const cell of [...Object.values(sheet.cells), ...sheetTableTotalsSourceCells(candidate, sheet.id)]) {
        const implicit = local && (contains(range, cell.row, cell.col) || hidden.has(cell))
        if (cell.formula) rewriteFormulaImportCell(cell, rewrite(cell.formula, sheet.id, implicit))
        if (cell.sparkline) cell.sparkline = mapSparklineReferences(cell.sparkline, text => rewrite(text, sheet.id, implicit))
      }
      const ownsRanges = (ranges: readonly CellRange[]): boolean => local && ranges.length > 0 && ranges.every(area =>
        contains(range, area.startRow, area.startCol) && contains(range, area.endRow, area.endCol))
      if (sheet.conditionalFormats) sheet.conditionalFormats = sheet.conditionalFormats.map(rule =>
        mapConditionalFormatFormulas(rule, formula => rewrite(formula, sheet.id, ownsRanges(rule.ranges))))
      if (sheet.dataValidations) sheet.dataValidations = sheet.dataValidations.map(rule => {
        if (rule.type === SheetDataValidationTypes.Checkbox) return rule
        const implicit = ownsRanges(rule.ranges)
        return { ...rule,
          ...(rule.formula1 && (!isSheetListValidation(rule.type) || rule.formula1.trimStart().startsWith('='))
            ? { formula1: rewrite(rule.formula1, sheet.id, implicit) } : {}),
          ...(rule.formula2 ? { formula2: rewrite(rule.formula2, sheet.id, implicit) } : {}),
        }
      })
      if (renamed) rewriteFormulaImportTableAliases(sheet, before.name, after?.name)
    }
    rewriteWorkbookFormulaDefinedNames(candidate, (formula, _sheetName, name) => rewrite(formula, name.defaultOwner))
    for (const table of candidate.tables ?? []) for (const column of table.columns) for (const key of ['formula', 'totalsRowFormula'] as const) {
      const formula = column[key]
      if (typeof formula === 'string') column[key] = rewrite(formula, table.sheetId, table.id === tableId)
    }
  }
}
