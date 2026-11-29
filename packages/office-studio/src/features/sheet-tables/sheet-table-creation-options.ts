import type { CellRange, SheetFilterCriteria, SheetTableColumn, SheetTableModel, WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { applyCellValue } from '../../api/model-utils.ts'
import { normalizeSheetTablePublicColumn, type SheetTablePublicColumnInput, type SheetTablePublicOptions } from './sheet-table-public-api.ts'
import { configureSheetTableFilter, sheetTableCriteriaFromPublic, sheetTableDataRows } from './sheet-table-filter.ts'
import { fillSheetTableCalculatedColumns } from './sheet-table-calculated-columns.ts'
import { sheetTableThemeByName } from './sheet-table-style.ts'
import { fillSheetTableTotalsRow } from './sheet-table-totals.ts'

const object = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)
export interface SheetTableCreateOptions extends Omit<SheetTablePublicOptions, 'filters'> { filters?: Array<SheetFilterCriteria | null> }
export const SHEET_TABLE_CREATE_MATERIALIZATION_BYTES = 256 * 1024 * 1024
/** Admission estimate, not measured heap or a verified Worker/WASM crossover. */
export function assertSheetTableCreateBudget(workbook: WorkbookModel, range: CellRange, options: SheetTableCreateOptions): void {
  const header = options.showHeader ?? true, footer = options.showFooter ?? options.hasTotalRow ?? false
  const rows = Math.max(0, range.endRow - range.startRow + 1 - Number(header) - Number(footer))
  let bytes = 8 * 1024 * 1024 + JSON.stringify(workbook).length * 2 * 4
    + (header ? range.endCol - range.startCol + 1 : 0) * 1_536 * 4
  for (const column of options.columns ?? []) {
    if (column.formula?.trim()) bytes += rows * (2_048 + column.formula.length * 6) * 4
    if (footer && (column.totalsRowFormula || column.totalsRowFunction || column.totalsRowLabel !== undefined)) bytes += (2_048 + (column.totalsRowFormula?.length ?? 0) * 6) * 4
  }
  if (!Number.isSafeInteger(bytes) || bytes > SHEET_TABLE_CREATE_MATERIALIZATION_BYTES) throw new RangeError('TABLE_CREATE_MEMORY_LIMIT: 创建表格的单元格、格式和撤销历史预计内存超过本次预算。')
}
export function normalizeSheetTableCreateOptions(raw: unknown, width: number): SheetTableCreateOptions {
  if (raw === undefined) return {}
  if (!object(raw) || Object.keys(raw).some(key => !['showHeader', 'showFooter', 'showAutoFilter', 'tableStyleId', 'hasTotalRow', 'columns', 'filters'].includes(key))) throw new TypeError('创建表格选项包含无效字段。')
  for (const key of ['showHeader', 'showFooter', 'showAutoFilter', 'hasTotalRow']) if (raw[key] !== undefined && typeof raw[key] !== 'boolean') throw new TypeError('创建表格显示开关无效。')
  if (raw.showFooter !== undefined && raw.hasTotalRow !== undefined && raw.showFooter !== raw.hasTotalRow) throw new TypeError('创建表格的汇总行别名冲突。')
  if (raw.tableStyleId !== undefined && (typeof raw.tableStyleId !== 'string' || !raw.tableStyleId.trim() || raw.tableStyleId.length > 255
    || /[\u0000-\u001f\u007f]/u.test(raw.tableStyleId) || [...raw.tableStyleId].some(character => { const code = character.codePointAt(0)!; return code >= 0xd800 && code <= 0xdfff }))) throw new TypeError('创建表格样式名称无效。')
  const result: SheetTableCreateOptions = {}
  for (const key of ['showHeader', 'showFooter', 'showAutoFilter', 'hasTotalRow', 'tableStyleId'] as const) if (raw[key] !== undefined) Object.assign(result, { [key]: raw[key] })
  if (raw.columns !== undefined) {
    const columns = raw.columns
    if (!Array.isArray(columns) || columns.length > width || Object.keys(columns).length !== columns.length
      || Object.keys(columns).some(key => !/^(?:0|[1-9]\d*)$/.test(key) || Number(key) >= columns.length)) throw new TypeError('创建表格字段必须是长度不超过表格宽度的稠密数组。')
    result.columns = columns.map(normalizeSheetTablePublicColumn)
  }
  if (raw.filters !== undefined) {
    const filters = raw.filters
    if (!Array.isArray(filters) || filters.length > width || Object.keys(filters).some(key => !/^(?:0|[1-9]\d*)$/.test(key) || Number(key) >= filters.length)) throw new TypeError('创建表格筛选数量或索引无效。')
    // Normalize Date-containing public conditions before any JSON candidate copy.
    result.filters = Array.from(filters, filter => { const criteria = sheetTableCriteriaFromPublic(filter); return criteria && cloneModel(criteria) })
  }
  return result
}
function publicColumn(column: SheetTableColumn, source: SheetTablePublicColumnInput): SheetTableColumn {
  const formula = source.formula?.trim() ?? '', totals = source.totalsRowFormula?.trim()
  return { ...column, id: source.id, name: source.displayName, formula: formula && !formula.startsWith('=') ? `=${formula}` : formula,
    formulaIsArray: source.formulaIsArray, totalsRowFormulaIsArray: source.totalsRowFormulaIsArray, showFilterButton: source.showFilterButton,
    totalsRowLabel: source.totalsRowLabel, totalsRowFunction: source.totalsRowFunction,
    totalsRowFormula: totals && !totals.startsWith('=') ? `=${totals}` : totals,
    publicSource: { dataType: source.dataType ?? 'string', meta: cloneModel(source.meta ?? {}), style: cloneModel(source.style ?? {}) } }
}
/** Hydrates actual Canvas cells, formulas and filters before the caller's single transaction. */
export function applySheetTableCreationOptions(candidate: WorkbookModel, table: SheetTableModel, options: SheetTableCreateOptions): void {
  const sheet = candidate.sheets.find(sheet => sheet.id === table.sheetId)!
  table.showHeaderRow = options.showHeader ?? true; table.showTotalsRow = options.showFooter ?? options.hasTotalRow ?? false
  table.showAutoFilter = options.showAutoFilter ?? true; table.styleName = options.tableStyleId ?? 'table-default-0'
  if (!sheetTableThemeByName(table.styleName, candidate)) throw new TypeError('创建表格样式尚未注册。')
  const ids = new Set((candidate.tables ?? []).filter(peer => peer.id !== table.id).flatMap(peer => peer.columns.map(column => column.id))), names = new Set<string>()
  table.columns = table.columns.map((column, index) => {
    const value = options.columns?.[index] ? publicColumn(column, options.columns[index]!) : column
    normalizeSheetTablePublicColumn({ id: value.id, displayName: value.name })
    if (ids.has(value.id) || names.has(value.name.toLowerCase())) throw new TypeError('创建表格的字段ID或名称重复。')
    ids.add(value.id); names.add(value.name.toLowerCase()); return value
  })
  if (table.showHeaderRow) for (const [index, column] of table.columns.entries()) {
    const row = table.range.startRow, col = table.range.startCol + index, key = `${row}:${col}`, before = sheet.cells[key]
    const caption = before?.richText?.map(run => run.text).join('') ?? (before?.value == null ? '' : String(before.value))
    if (before && !before.formula && caption === column.name) continue
    const next = applyCellValue(before, row, col, { v: column.name, t: 'string' }, candidate, sheet)
    delete next.richText
    sheet.cells[key] = next
  }
  const data = sheetTableDataRows(table)
  fillSheetTableCalculatedColumns(sheet, table, data.startRow, data.endRow)
  fillSheetTableTotalsRow(candidate, table)
  const columns = Object.fromEntries((options.filters ?? []).flatMap((criteria, offset) => {
    if (criteria?.kind === 'values' && criteria.recordSelection && criteria.recordDate1904 === undefined) criteria.recordDate1904 = candidate.date1904
    return criteria ? [[table.range.startCol + offset, criteria]] : []
  }))
  configureSheetTableFilter(candidate, { unitId: candidate.id!, sheetId: table.sheetId, tableId: table.id, columns })
}
