import type { CellRange, SheetTableModel, WorkbookModel } from '../../domain/model.ts'
import { indexFormulaDefinedNames, resolveFormulaDefinedName, type FormulaDefinedName } from './formula-defined-names.ts'
import { mapFormulaTableReferences } from './formula-table-rename.ts'
import { readFormulaStructuredParts, resolveFormulaStructuredRange } from './formula-structured-references.ts'

export interface FormulaTableToRangeContext {
  sheetId: string
  row?: number
  column?: number
  /** Only actual owners inside this table may bind unqualified [fields]. */
  implicit?: boolean
  /** CF/DV, defined names and other calculated-column templates have a live
   * caller row. INDEX preserves the reference and its out-of-table #REF. */
  dynamicThisRow?: boolean
  names?: ReadonlyMap<string, FormulaDefinedName>
}

function columnName(column: number): string {
  let name = '', value = column + 1
  while (value) { name = String.fromCharCode(65 + (value - 1) % 26) + name; value = Math.floor((value - 1) / 26) }
  return name
}
function reference(range: CellRange, sheetName: string): string {
  const first = `$${columnName(range.startCol)}$${range.startRow + 1}`, last = `$${columnName(range.endCol)}$${range.endRow + 1}`
  return `'${sheetName.replace(/'/g, "''")}'!${first}${first === last ? '' : ':' + last}`
}

/** Convert only references actually owned by the selected table. Existing
 * structured-range resolution supplies the same selectors/column identity as
 * the calculation engine; values and unrelated formula text are untouched. */
export function convertFormulaTableReferencesToRanges(formula: string, workbook: WorkbookModel, table: SheetTableModel,
  context: FormulaTableToRangeContext): string {
  const sheet = workbook.sheets.find(sheet => sheet.id === table.sheetId)
  if (!sheet) throw new RangeError('转换表格的工作表已移除。')
  const names = context.names ?? indexFormulaDefinedNames(workbook)
  const sheets = new Map(workbook.sheets.map(sheet => [sheet.name.toLowerCase(), sheet.id]))
  return mapFormulaTableReferences(formula, table.name, token => {
    if (token.sheetName && sheets.get(token.sheetName.toLowerCase()) !== table.sheetId) return '#REF!'
    const specifier = token.specifier ?? '[#Data]', parts = readFormulaStructuredParts(specifier)
    if (parts && (parts.columns.length > 2 || parts.columns.length === 2 && !parts.interval
      || parts.selectors.has('#headers') && parts.selectors.has('#totals') && !parts.selectors.has('#data')
        && table.range.endRow - Number(table.showTotalsRow) >= table.range.startRow + Number(table.showHeaderRow))) {
      throw new Error('TABLE_CONVERT_UNION_REQUIRED: 不连续结构化区域需要无损联合引用适配，表格未转换。')
    }
    if (parts?.thisRow && context.dynamicThisRow) {
      const first = table.range.startRow + Number(table.showHeaderRow), last = table.range.endRow - Number(table.showTotalsRow)
      const columns = resolveFormulaStructuredRange(workbook, table, specifier, { row: first, column: table.range.startCol })
      if (!columns || last < first) return '#REF!'
      const source = reference({ ...columns, startRow: first, endRow: last }, sheet.name), height = last - first + 1
      // A row outside the old table must stay #REF; INDEX's zero row means the
      // whole column, so an out-of-range positive sentinel is required.
      return `INDEX(${source},IF(AND(ROW()>=${first + 1},ROW()<=${last + 1}),ROW()-${first},${height + 1}),0)`
    }
    const position = context.row === undefined || context.column === undefined ? undefined : { row: context.row, column: context.column }
    const range = resolveFormulaStructuredRange(workbook, table, specifier, position)
    return range ? reference(range, sheet.name) : '#REF!'
  }, qualifier => {
    const owner = qualifier ? sheets.get(qualifier.toLowerCase()) : context.sheetId
    return owner !== undefined && (!qualifier || owner === table.sheetId) && resolveFormulaDefinedName(names, table.name, owner) === undefined
  }, context.implicit)
}
