import { createCell, type SheetTableColumn, type SheetTableModel, type SheetTableTotalsRowSource, type SpreadsheetCell, type WorkbookModel } from '../../domain/model.ts'
import { applyCellValue } from '../../api/model-utils.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { captureSheetTableTotalsStyleDependencies, hydrateSheetTableTotalsStyleDependencies, normalizeSheetTableTotalsRowSource } from './sheet-table-totals-source.ts'

export const SHEET_TABLE_TOTALS_FUNCTIONS = ['none', 'average', 'count', 'countNums', 'max', 'min', 'sum', 'stdDev', 'var', 'custom'] as const
export type SheetTableTotalsFunction = typeof SHEET_TABLE_TOTALS_FUNCTIONS[number]
const subtotalFunctions: Readonly<Record<string, number>> = { average: 101, countNums: 102, count: 103, max: 104, min: 105, stdDev: 107, sum: 109, var: 110 }
export function sheetTableTotalsFormula(table: SheetTableModel, column: SheetTableColumn): string | undefined {
  const subtotal = subtotalFunctions[column.totalsRowFunction ?? ''], escaped = column.name.replace(/[\[\]#@']/g, value => `'${value}`)
  return column.totalsRowFormula?.trim() || (subtotal ? `=SUBTOTAL(${subtotal},${table.name}[${escaped}])` : undefined)
}
/** Capture current author content, then unmark the physical row. Virtual source
 * coordinates stay outside worksheet cells and survive the subsequent shift. */
export function captureSheetTableTotalsRowSource(workbook: WorkbookModel, table: SheetTableModel): void {
  if (!table.showTotalsRow) throw new TypeError('只能保存当前已显示的汇总行。')
  const sheet = workbook.sheets.find(sheet => sheet.id === table.sheetId)
  if (!sheet) throw new RangeError('汇总行来源工作表已关闭。')
  const row = table.range.endRow
  const columns: SheetTableTotalsRowSource['columns'] = Object.create(null)
  for (const [index, column] of table.columns.entries()) {
    const col = table.range.startCol + index, original = sheet.cells[`${row}:${col}`] ?? createCell(row, col, null), marker = original.metadata?.nativeFormula
    const cell = cloneModel(original)
    if (cell.formula) {
      const array = !!marker && typeof marker === 'object' && !Array.isArray(marker)
        && (marker as Record<string, unknown>).type === 'array' && (marker as Record<string, unknown>).formula === cell.formula
      // Native array intent needs an actual totalsRowFormula node; a builtin
      // function alone cannot own its array attribute. Preserve the expression
      // as a custom formula instead of dropping the single-cell CSE intent.
      const keepBuiltin = !array && column.totalsRowFunction !== 'custom' && column.totalsRowFunction !== 'none' && cell.formula === sheetTableTotalsFormula(table, column)
      if (!keepBuiltin) { column.totalsRowFormula = cell.formula; column.totalsRowFunction = 'custom' }
      column.totalsRowLabel = null
      column.totalsRowFormulaIsArray = array
    } else {
      column.totalsRowFormula = null; column.totalsRowFormulaIsArray = false; column.totalsRowFunction = 'none'
      // Non-text content is carried by the source cell, never a lossy label.
      column.totalsRowLabel = typeof cell.value === 'string' && !cell.richText?.length ? cell.value : null
    }
    const styles = captureSheetTableTotalsStyleDependencies(workbook, cell)
    columns[column.id] = { cell, columnFormula: sheetTableTotalsFormula(table, column) ?? null, formulaIsArray: column.totalsRowFormulaIsArray ?? false,
      ...(Object.keys(styles).length ? { styles } : {}) }
  }
  table.showTotalsRow = false
  // Validate the final hidden geometry first, including a footer at Office's
  // last row. The owned intermediate then uses a virtual point outside the
  // still-unremoved footer; it is never admitted as worksheet content.
  const admitted = normalizeSheetTableTotalsRowSource(cloneModel({ version: 1, columns }),
    { ...table, range: { ...table.range, endRow: row - 1 } })
  for (const source of Object.values(admitted.columns)) { source.cell.row = row + 1; source.cell.id = `${source.cell.row}:${source.cell.col}` }
  table.totalsRowSource = admitted
}
/** Restore a proven source at the new physical footer; successful show consumes
 * the hidden source so there is one current author record for each cell. */
export function restoreSheetTableTotalsRowSource(workbook: WorkbookModel, table: SheetTableModel): Set<string> {
  const restored = new Set<string>()
  if (!table.totalsRowSource) return restored
  hydrateSheetTableTotalsStyleDependencies(workbook)
  // A row inserted at Office's final row can briefly put the virtual source
  // one row beyond the grid. Validate its identity before projecting it back
  // to the final physical row; public source admission remains strict.
  const projected = cloneModel(table.totalsRowSource), row = table.range.endRow
  for (const [id, source] of Object.entries(projected.columns)) {
    const index = table.columns.findIndex(column => column.id === id), col = table.range.startCol + index
    if (index < 0 || source.cell.row !== row + 1 || source.cell.col !== col || source.cell.id !== `${row + 1}:${col}`) throw new TypeError('隐藏汇总行来源不匹配新汇总行。')
    source.cell.row = row; source.cell.id = `${row}:${col}`
  }
  const source = normalizeSheetTableTotalsRowSource(projected, { ...table, showTotalsRow: false, range: { ...table.range, endRow: row - 1 } })
  const sheet = workbook.sheets.find(sheet => sheet.id === table.sheetId)
  if (!sheet) throw new RangeError('汇总行来源工作表已关闭。')
  for (const [index, column] of table.columns.entries()) {
    const saved = source.columns[column.id]
    if (!saved) continue
    const cell = cloneModel(saved.cell), row = table.range.endRow, col = table.range.startCol + index
    cell.id = `${row}:${col}`; cell.row = row; cell.col = col
    sheet.cells[cell.id] = cell; restored.add(column.id)
  }
  delete table.totalsRowSource
  return restored
}
function totalsCell(workbook: WorkbookModel, table: SheetTableModel, column: SheetTableColumn, row: number, col: number,
  before?: SpreadsheetCell): SpreadsheetCell | undefined {
  const formula = sheetTableTotalsFormula(table, column)
  if (!formula && column.totalsRowLabel === undefined) return undefined
  const sheet = workbook.sheets.find(sheet => sheet.id === table.sheetId)!, marker = before?.metadata?.nativeFormula
  const next = applyCellValue(before, row, col, formula ? { f: formula, v: null } : { v: column.totalsRowLabel, t: 'string' }, workbook, sheet)
  if (before?.formula && before.formula !== formula && next.metadata) {
    for (const source of ['unresolvedNativeFormula', 'chartDependencyFormulaSource', 'chartDependencyDateSource']) delete next.metadata[source]
  }
  if (formula && before?.formula === formula) {
    next.value = before.value; next.cachedDataType = before.cachedDataType; next.display = before.display
    for (const source of ['unresolvedNativeFormula', 'chartDependencyFormulaSource', 'chartDependencyDateSource']) {
      if (before.metadata?.[source] !== undefined) next.metadata = { ...next.metadata, [source]: cloneModel(before.metadata[source]) }
    }
  }
  if (formula && column.totalsRowFormulaIsArray !== false && before?.formula === formula && marker && typeof marker === 'object' && !Array.isArray(marker)
    && (marker as Record<string, unknown>).type === 'array' && (marker as Record<string, unknown>).formula === formula) {
    next.metadata = { ...next.metadata, nativeFormula: cloneModel(marker) }
  }
  if (formula && column.totalsRowFormulaIsArray && !next.metadata?.nativeFormula) next.metadata = { ...next.metadata,
    nativeFormula: marker && typeof marker === 'object' && !Array.isArray(marker) && (marker as Record<string, unknown>).type === 'array'
      && (marker as Record<string, unknown>).formula === before?.formula ? { ...cloneModel(marker), formula } : { type: 'array', formula } }
  delete next.richText
  return next
}
/** An explicit author edit replaces the owned ghost through the same cell input
 * path as a visible footer; old import/array intent is never re-stamped. */
export function updateHiddenSheetTableTotalsCell(workbook: WorkbookModel, table: SheetTableModel, columnId: string): void {
  const index = table.columns.findIndex(column => column.id === columnId)
  if (index < 0 || table.showTotalsRow) throw new RangeError('隐藏汇总字段目标无效。')
  const column = table.columns[index]!, row = table.range.endRow + 1, col = table.range.startCol + index
  const before = table.totalsRowSource?.columns[columnId]?.cell
  const cell = totalsCell(workbook, table, column, row, col, before) ?? createCell(row, col, null)
  const styles = captureSheetTableTotalsStyleDependencies(workbook, cell)
  table.totalsRowSource = { version: 1, columns: { ...table.totalsRowSource?.columns,
    [columnId]: { cell, columnFormula: sheetTableTotalsFormula(table, column) ?? null, formulaIsArray: column.totalsRowFormulaIsArray ?? false,
      ...(Object.keys(styles).length ? { styles } : {}) } } }
}
/** One formula/cell path is shared by creation, table design and restored totals. */
export function fillSheetTableTotalsRow(workbook: WorkbookModel, table: SheetTableModel, columnIds?: ReadonlySet<string>): void {
  if (!table.showTotalsRow) return
  const sheet = workbook.sheets.find(sheet => sheet.id === table.sheetId)
  if (!sheet) throw new RangeError('汇总行目标工作表已关闭。')
  for (const [index, column] of table.columns.entries()) {
    if (columnIds && !columnIds.has(column.id)) continue
    const row = table.range.endRow, col = table.range.startCol + index, key = `${row}:${col}`
    const next = totalsCell(workbook, table, column, row, col, sheet.cells[key])
    if (next) sheet.cells[key] = next
  }
}
