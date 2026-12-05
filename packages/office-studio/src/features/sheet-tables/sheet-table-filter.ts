import { normalizeSheetSortPredicate, sheetSortLevelKey } from '../sheet-sort-filter/sheet-sort-predicate.ts'
import type { CellRange, SheetFilterCriteria, SheetSortCriterion, SheetTableModel, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { normalizeRecordSelection, recordValueScalar } from '../../domain/record-value.ts'
import { compileSheetCellFilterCriteria, refreshAutoFilter, sheetFilterColumnHiddenRows } from '../sheet-sort-filter/sort-filter-engine.ts'
import type { SheetFilterDataRows } from '../sheet-sort-filter/sheet-filter-column.ts'
import type { SheetTableCommandContext } from './sheet-table-create.ts'
import { normalizeSheetTableConditionInfo } from './sheet-table-condition.ts'

export const SHEET_TABLE_FILTER_COMMANDS = {
  configure: 'sheet.command.configure-table-filter', setColumn: 'sheet.command.set-table-filter',
  clear: 'sheet.command.clear-table-filter', reapply: 'sheet.command.reapply-table-filter',
  toggle: 'sheet.command.toggle-table-filter', sort: 'sheet.command.sort-table', setSortState: 'sheet.command.set-table-sort-state',
  buttons: 'sheet.command.set-table-filter-buttons',
} as const
export interface SheetTableFilterTarget extends SheetTableCommandContext {
  unitId: string
  tableId: string
  sheetId?: string
  subUnitId?: string
}
export interface ConfigureSheetTableFilterInput extends SheetTableFilterTarget {
  columns: Record<number, SheetFilterCriteria>
  remove?: boolean
}
export interface SetSheetTableFilterInput extends SheetTableFilterTarget {
  /** Public Univer index is relative to the table's first column. */
  column?: number
  /** Local typed entry uses the stable column ID. */
  columnId?: string
  criteria?: SheetFilterCriteria | null
  tableFilter?: unknown
}
export interface SheetTableSortInput extends SheetTableFilterTarget {
  /** Local criteria use absolute worksheet columns, like the shared range sorter. */
  criteria: readonly SheetSortCriterion[]
  locale?: string
  signal?: AbortSignal
  timeoutMs?: number
  onProgress?: (progress: import('../../compute/protocol.ts').ComputeProgress) => void
  assertCurrent?: () => void
}
export interface SheetTableFilterButtonsInput extends SheetTableFilterTarget {
  showAutoFilter?: boolean
  columns?: Record<string, boolean>
}

export function requireSheetTable(workbook: WorkbookModel, tableId: string, sheetId?: string): SheetTableModel {
  const table = workbook.tables?.find(table => table.id === tableId)
  if (!table || sheetId !== undefined && table.sheetId !== sheetId) throw new RangeError('表格不存在或不属于目标工作表。')
  return table
}
export function sheetTableDataRows(table: SheetTableModel): SheetFilterDataRows {
  return { startRow: table.range.startRow + (table.showHeaderRow ? 1 : 0), endRow: table.range.endRow - (table.showTotalsRow ? 1 : 0) }
}
export function sheetTableDataRange(table: SheetTableModel): CellRange | null {
  const rows = sheetTableDataRows(table)
  return rows.startRow <= rows.endRow ? { ...table.range, ...rows } : null
}
/** A physical reference is retained for empty tables; only dataRows participates in filtering. */
export function sheetTableAutoFilterRange(table: SheetTableModel): CellRange {
  return { ...table.range, endRow: Math.max(table.range.startRow, table.range.endRow - (table.showTotalsRow ? 1 : 0)) }
}
export function sheetTableColumnIndex(table: SheetTableModel, input: { column?: number; columnId?: string }): number {
  const relative = input.columnId === undefined ? input.column : table.columns.findIndex(column => column.id === input.columnId)
  if (!Number.isSafeInteger(relative) || relative === undefined || relative < 0 || relative >= table.columns.length
    || input.column !== undefined && input.column !== relative) throw new RangeError('筛选列不属于目标表格。')
  return table.range.startCol + relative
}
export function sheetTableHeaderFilterVisible(table: SheetTableModel, column: number): boolean {
  return Number.isSafeInteger(column) && table.showHeaderRow && table.showAutoFilter !== false && column >= table.range.startCol && column <= table.range.endCol
    && table.columns[column - table.range.startCol]?.showFilterButton !== false
}
function normalizedTableColumns(sheet: SpreadsheetSheet, table: SheetTableModel, columns: Record<number, SheetFilterCriteria>, workbook?: WorkbookModel, now = Date.now()) {
  if (!columns || typeof columns !== 'object' || Array.isArray(columns)) throw new TypeError('表格筛选列必须是条件对象。')
  const normalized: Record<number, SheetFilterCriteria> = {}
  for (const [key, criteria] of Object.entries(columns)) {
    if (!/^(?:0|[1-9]\d*)$/.test(key) || Number(key) < table.range.startCol || Number(key) > table.range.endCol) throw new RangeError('筛选列不在表格范围内。')
    const canonical = criteria.kind === 'tableCondition' ? { kind: 'tableCondition' as const, filterInfo: normalizeSheetTableConditionInfo(criteria.filterInfo) } : criteria
    compileSheetCellFilterCriteria(canonical, { sheet, workbook, range: sheetTableAutoFilterRange(table), column: Number(key), dataRows: sheetTableDataRows(table), now })
    normalized[Number(key)] = cloneModel(canonical)
  }
  return normalized
}
/** Shares the worksheet predicate, with explicit header/totals boundaries. Never changes sheet.autoFilter. */
export function refreshSheetTableFilter(sheet: SpreadsheetSheet, table: SheetTableModel, workbook?: WorkbookModel, now = Date.now()): number[] {
  if (!table.autoFilter) return []
  const columns = normalizedTableColumns(sheet, table, table.autoFilter.columns, workbook, now), range = sheetTableAutoFilterRange(table)
  const rows = sheetTableDataRows(table), hidden = new Set<number>()
  for (const [column, criteria] of Object.entries(columns)) {
    for (const row of sheetFilterColumnHiddenRows(sheet, range, Number(column), criteria, workbook, rows, now)) {
      if (row >= rows.startRow && row <= rows.endRow) hidden.add(row)
    }
  }
  table.autoFilter = { range, columns, filteredRows: [...hidden].sort((a, b) => a - b) }
  return [...table.autoFilter.filteredRows]
}
export function configureSheetTableFilter(workbook: WorkbookModel, input: ConfigureSheetTableFilterInput): void {
  const table = requireSheetTable(workbook, input.tableId, input.sheetId ?? input.subUnitId)
  const sheet = workbook.sheets.find(sheet => sheet.id === table.sheetId)
  if (!sheet || workbook.id !== input.unitId) throw new RangeError('表格所属工作簿或工作表不存在。')
  if (input.remove !== undefined && typeof input.remove !== 'boolean') throw new TypeError('移除表格筛选参数无效。')
  const columns = normalizedTableColumns(sheet, table, input.columns, workbook)
  if (input.remove) { table.autoFilter = null; table.showAutoFilter = false; return }
  table.autoFilter = { range: sheetTableAutoFilterRange(table), columns, filteredRows: [] }
  refreshSheetTableFilter(sheet, table, workbook)
}
/** Detached projection for candidates: only the target table's other columns narrow its values. */
export function sheetTableFilterSource(sheet: SpreadsheetSheet, table: SheetTableModel, workbook?: WorkbookModel): SpreadsheetSheet {
  const copy = cloneModel(table)
  refreshSheetTableFilter(sheet, copy, workbook)
  return { ...sheet, autoFilter: copy.autoFilter ?? undefined }
}
/** All hide reasons participate in sorting, while every owning filter retains its own identity. */
export function sheetTableSortSource(workbook: WorkbookModel, sheet: SpreadsheetSheet): SpreadsheetSheet {
  const hidden = new Set(sheet.hiddenRows ?? [])
  if (sheet.autoFilter) for (const row of refreshAutoFilter({ ...sheet, autoFilter: cloneModel(sheet.autoFilter) }, workbook)) hidden.add(row)
  for (const table of workbook.tables ?? []) if (table.sheetId === sheet.id && table.autoFilter) {
    for (const row of refreshSheetTableFilter(sheet, cloneModel(table), workbook)) hidden.add(row)
  }
  return { ...sheet, hiddenRows: [...hidden], autoFilter: undefined }
}
export function sheetTableSortInfo(table: SheetTableModel, criteria: readonly SheetSortCriterion[], locale?: string): NonNullable<SheetTableModel['sortInfo']> {
  if (!Array.isArray(criteria) || !criteria.length || criteria.length > 64) throw new TypeError('请至少选择一个表格排序字段。')
  const seen = new Set<string>()
  const result = Array.from(criteria, criterion => {
    const by = normalizeSheetSortPredicate(criterion?.by), identity = sheetSortLevelKey(criterion?.column, by)
    if (!criterion || !Number.isSafeInteger(criterion.column) || seen.has(identity)
      || criterion.column < table.range.startCol || criterion.column > table.range.endCol
      || criterion.direction !== 'ascending' && criterion.direction !== 'descending') throw new RangeError('表格排序字段或方向无效。')
    seen.add(identity)
    return { columnId: table.columns[criterion.column - table.range.startCol]!.id, direction: criterion.direction, ...(by ? { by } : {}) }
  })
  if (locale !== undefined) {
    if (typeof locale !== 'string' || !locale.trim()) throw new TypeError('排序语言无效。')
    new Intl.Collator(locale)
  }
  return { criteria: result, ...(locale === undefined ? {} : { locale }) }
}

/** Public v1.6 table filter DTOs are adapted at the command boundary, never stored as ad-hoc model fields. */
export function sheetTableCriteriaFromPublic(value: unknown): SheetFilterCriteria | null {
  if (value === undefined || value === null) return null
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('表格筛选条件无效。')
  if ('kind' in value) return value as SheetFilterCriteria
  const type = Reflect.get(value, 'filterType')
  if (type === 'manual') {
    if (Reflect.get(value, 'isAllSelected') === true) return null
    const selected = Reflect.get(value, 'values')
    if (!Array.isArray(selected) || [...selected].some(item => typeof item !== 'string')) throw new TypeError('手动表格筛选需要文本成员。')
    return { kind: 'values', selectedItems: [...selected], comparison: 'tableText' }
  }
  if (type === 'record') {
    const selection = normalizeRecordSelection({ mode: Reflect.get(value, 'mode'), values: Reflect.get(value, 'values') })
    if (selection.mode === 'all') return null
    return { kind: 'values', selectedItems: selection.values.map(recordValueScalar), selectionMode: selection.mode,
      recordSelection: { mode: selection.mode, values: selection.values } }
  }
  if (type === 'color') {
    const fill: unknown = Reflect.get(value, 'cellFillColors'), text: unknown = Reflect.get(value, 'cellTextColors')
    if (fill !== undefined && (!Array.isArray(fill) || [...fill].some(item => item !== null && typeof item !== 'string'))
      || text !== undefined && (!Array.isArray(text) || [...text].some(item => item !== null && typeof item !== 'string'))) throw new TypeError('表格颜色筛选成员无效。')
    return { kind: 'color', ...(Array.isArray(fill) ? { cellFillColors: fill } : {}),
      ...(Array.isArray(text) ? { cellTextColors: text.map(item => item ?? '#000000') } : {}) }
  }
  if (type === 'condition') {
    return { kind: 'tableCondition', filterInfo: normalizeSheetTableConditionInfo(Reflect.get(value, 'filterInfo')) }
  }
  throw new TypeError('未知的表格筛选类型。')
}
