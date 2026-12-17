import { SheetDataValidationTypes, isSheetListValidation } from '../../domain/sheet-validation-types.ts'
import { mapSparklineReferences } from '../sparkline/sparkline-references.ts'
import { sheetTableTotalsSourceCells, reconcileSheetTableTotalsRowSources } from '../sheet-tables/sheet-table-totals-source.ts'
import type { CellRange, WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { mapConditionalFormatFormulas } from '../conditional-formatting/conditional-format-formulas.ts'
import { indexFormulaDefinedNames, readFormulaDefinedNames, rewriteWorkbookFormulaDefinedNames } from '../formula/formula-defined-names.ts'
import { rewriteFormulaImportCell, rewriteFormulaImportTableAliases } from '../formula/formula-import-context.ts'
import { mapFormulaTableReferences } from '../formula/formula-table-rename.ts'
import { convertFormulaTableReferencesToRanges, type FormulaTableToRangeContext } from '../formula/formula-table-to-range.ts'
import { reconcileSlicerConnectionResources } from '../slicer/slicer-connections-lifecycle.ts'
import { refreshSheetTableFilter } from '../sheet-tables/sheet-table-filter.ts'
import { sheetRangesIntersect } from './sheet-range-command.ts'

const contains = (range: CellRange, row: number, column: number): boolean => row >= range.startRow && row <= range.endRow && column >= range.startCol && column <= range.endCol

/** Rewrites references before removing the target table and its bound control
 * resources. The caller owns visible-style materialization, complete candidate
 * permissions/DV and the single commit. Static chart/pivot geometry stays data. */
export function convertWorkbookTableReferencesToRanges(target: WorkbookModel, original: WorkbookModel, tableId: string): void {
  if (target === original || target.id !== original.id) throw new TypeError('转换表格需要同一工作簿的独立候选。')
  // Publish this helper's result only after every formula owner and resource
  // has been handled. A rejected union/context cannot half-rewrite a caller's
  // prepared style candidate, including a shallow copy of the original.
  const candidate = cloneModel(target)
  const table = original.tables?.find(table => table.id === tableId)
  if (!table) throw new RangeError('找不到要转换的原表格。')
  const names = indexFormulaDefinedNames(original)
  const hasImplicit = (formula: string): boolean => {
    let implicit = false
    mapFormulaTableReferences(formula, table.name, token => { implicit ||= token.tableName === undefined; return token.source }, () => false, true)
    return implicit
  }
  // An implicit name is bound in its caller's table, and can serve multiple
  // tables. Do not globally freeze it to whichever table is converted first.
  for (const name of readFormulaDefinedNames(original)) if (name.expression && hasImplicit(name.expression)) {
    throw new Error('TABLE_CONVERT_CONTEXT_REQUIRED: 定义名称含调用位置相关的隐式表格引用，需要逐调用者适配，表格未转换。')
  }
  const rewrite = (formula: string, context: Omit<FormulaTableToRangeContext, 'names'>): string =>
    convertFormulaTableReferencesToRanges(formula, original, table, { ...context, names })
  for (const sheet of candidate.sheets) {
    const local = sheet.id === table.sheetId
    for (const cell of [...Object.values(sheet.cells), ...sheetTableTotalsSourceCells(candidate, sheet.id)]) {
      const implicit = local && contains(table.range, cell.row, cell.col)
      if (cell.formula) rewriteFormulaImportCell(cell, rewrite(cell.formula, { sheetId: sheet.id, row: cell.row, column: cell.col, implicit }))
      if (cell.sparkline) cell.sparkline = mapSparklineReferences(cell.sparkline, text => rewrite(text,
        { sheetId: sheet.id, row: cell.row, column: cell.col, implicit }))
      const marker = cell.metadata?.tableCalculatedColumn
      if (marker && typeof marker === 'object' && !Array.isArray(marker) && (marker as Record<string, unknown>).tableId === table.id) delete cell.metadata!.tableCalculatedColumn
    }
    const owns = (formula: string, ranges: readonly CellRange[]): boolean => {
      if (!local || !hasImplicit(formula)) return false
      const intersects = ranges.some(range => sheetRangesIntersect(range, table.range))
      const inside = ranges.length > 0 && ranges.every(range => contains(table.range, range.startRow, range.startCol) && contains(table.range, range.endRow, range.endCol))
      if (intersects && !inside) throw new Error('TABLE_CONVERT_CONTEXT_REQUIRED: 跨表格边界的规则含隐式引用，需要保留完整统计范围的逐区域适配，表格未转换。')
      return inside
    }
    if (sheet.conditionalFormats) sheet.conditionalFormats = sheet.conditionalFormats.map(rule => mapConditionalFormatFormulas(rule,
      formula => rewrite(formula, { sheetId: sheet.id, implicit: owns(formula, rule.ranges), dynamicThisRow: true })))
    if (sheet.dataValidations) sheet.dataValidations = sheet.dataValidations.map(rule => {
      if (rule.type === SheetDataValidationTypes.Checkbox) return rule
      const convert = (formula: string): string => rewrite(formula, { sheetId: sheet.id, implicit: owns(formula, rule.ranges), dynamicThisRow: true })
      return { ...rule,
        ...(rule.formula1 && (!isSheetListValidation(rule.type) || rule.formula1.trimStart().startsWith('=')) ? { formula1: convert(rule.formula1) } : {}),
        ...(rule.formula2 ? { formula2: convert(rule.formula2) } : {}),
      }
    })
    rewriteFormulaImportTableAliases(sheet, table.name)
  }
  rewriteWorkbookFormulaDefinedNames(candidate, (formula, _sheetName, name) => rewrite(formula, { sheetId: name.defaultOwner, dynamicThisRow: true }))
  for (const peer of candidate.tables ?? []) if (peer.id !== tableId) for (const column of peer.columns) for (const key of ['formula', 'totalsRowFormula'] as const) {
    const formula = column[key]
    if (typeof formula === 'string') column[key] = rewrite(formula, { sheetId: peer.sheetId, dynamicThisRow: true })
  }
  candidate.tables = candidate.tables?.filter(peer => peer.id !== tableId)
  reconcileSheetTableTotalsRowSources(candidate, original)
  reconcileSlicerConnectionResources(original, candidate)
  for (const peer of candidate.tables ?? []) {
    const sheet = candidate.sheets.find(sheet => sheet.id === peer.sheetId)
    if (sheet) refreshSheetTableFilter(sheet, peer, candidate)
  }
  Object.assign(target, candidate)
}
