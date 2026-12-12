import { createCell, type CellRange, type SheetTableColumn, type SheetTableModel, type WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { readFormulaDefinedNames } from '../formula/formula-defined-names.ts'
import { normalizeSheetCommandRange, sheetRangesIntersect } from '../sheet-workbench/sheet-range-command.ts'
import { allocateSheetTableColumns } from '../sheet-workbench/sheet-table-column-structure.ts'
import { assertSheetTableCommandContext } from './sheet-table-create.ts'
import { sheetTableCalculatedColumnInput, type SheetTableCalculatedColumnInput } from './sheet-table-calculated-columns.ts'
import { requireSheetTable, sheetTableAutoFilterRange, type SheetTableFilterTarget } from './sheet-table-filter.ts'
import { assertSheetTableRowOperation } from './sheet-table-rows.ts'
import { isSheetTableName } from './sheet-tables.ts'
import { sheetTableThemeByName } from './sheet-table-style.ts'
import { normalizeSheetTablePublicColumn as publicColumn, type SheetTablePublicColumnInput } from './sheet-table-public-api.ts'
export type { SheetTablePublicColumnInput } from './sheet-table-public-api.ts'
import type { SheetTableColumnPublication } from './sheet-table-columns.ts'

export const SHEET_TABLE_CONFIG_COMMAND = 'sheet.command.set-table-config'
export const DELETE_SHEET_TABLE_COMMAND = 'sheet.command.delete-table'
export const OPEN_SHEET_TABLE_SETTINGS_OPERATION = 'sheet.operation.open-table-settings'
export type SheetTableConfigPublication = SheetTableColumnPublication & { removed?: true }
export type SheetTableConfigRange = (CellRange | { startRow: number; endRow: number; startColumn: number; endColumn: number }) & {
  rangeType?: 0 | 1 | 2 | 3; startAbsoluteRefType?: 0 | 1 | 2 | 3; endAbsoluteRefType?: 0 | 1 | 2 | 3
}
export interface SheetTableConfigInput extends SheetTableFilterTarget {
  name?: string
  updateRange?: { newRange: SheetTableConfigRange }
  rowColOperation?: { operationType: 'insert' | 'delete'; rowColType: 'row' | 'column'; index: number; count: number; columnsJson?: SheetTablePublicColumnInput[] }
  theme?: string
  options?: { showHeader?: boolean }
  filterButtons?: { showAutoFilter?: boolean; columns?: Record<string, boolean> }
  calculatedColumn?: SheetTableCalculatedColumnInput['calculatedColumn']
  /** A public index is relative. This field stores the sort indicator only. */
  sortInfo?: { columnIndex: number; sortState: 'asc' | 'desc' | 'none' } | null
}
type NormalizedSheetTableConfigInput = Omit<SheetTableConfigInput, 'updateRange'> & { updateRange?: { newRange: CellRange } }
const object = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)
const contextFields = ['unitId', 'sheetId', 'subUnitId', 'tableId', 'expectedRevision', 'expectedHistoryGeneration', 'expectedUserId', 'host']
const configFields = ['name', 'updateRange', 'rowColOperation', 'theme', 'options', 'filterButtons', 'calculatedColumn', 'sortInfo']
function keys(value: Record<string, unknown>, allowed: readonly string[], message: string): void {
  if (Object.keys(value).some(key => !allowed.includes(key))) throw new TypeError(message)
}
function text(value: unknown, label: string, maximum = 32768): string {
  if (typeof value !== 'string' || value.length > maximum || /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/.test(value)) throw new TypeError(`${label}无效。`)
  if ([...value].some(character => { const point = character.codePointAt(0)!; return point >= 0xd800 && point <= 0xdfff })) throw new TypeError(`${label}包含无效Unicode。`)
  return value
}
export function sheetTableConfigInput(raw: unknown): NormalizedSheetTableConfigInput {
  assertSheetTableCommandContext(raw)
  if (!object(raw)) throw new TypeError('表格配置无效。')
  keys(raw, [...contextFields, ...configFields], '表格配置包含未知字段。')
  if (typeof raw.unitId !== 'string' || !raw.unitId.trim() || typeof raw.tableId !== 'string' || !raw.tableId.trim()) throw new TypeError('表格配置目标无效。')
  const input: NormalizedSheetTableConfigInput = { unitId: raw.unitId, tableId: raw.tableId, sheetId: raw.sheetId, subUnitId: raw.subUnitId,
    expectedRevision: raw.expectedRevision, expectedHistoryGeneration: raw.expectedHistoryGeneration, expectedUserId: raw.expectedUserId, host: raw.host }
  if (raw.name !== undefined) input.name = text(raw.name, '表格名称', 255).trim()
  if (raw.theme !== undefined) input.theme = text(raw.theme, '表格样式', 255).trim()
  if (raw.updateRange !== undefined) {
    if (!object(raw.updateRange)) throw new TypeError('表格范围配置无效。')
    keys(raw.updateRange, ['newRange'], '表格范围配置包含未知字段。')
    const range = raw.updateRange.newRange
    if (!object(range) || typeof range.startRow !== 'number' || typeof range.endRow !== 'number') throw new TypeError('表格新范围无效。')
    keys(range, ['startRow', 'endRow', 'startCol', 'endCol', 'startColumn', 'endColumn', 'rangeType', 'startAbsoluteRefType', 'endAbsoluteRefType'], '表格新范围包含未知字段。')
    if (range.startCol !== undefined && range.startColumn !== undefined && range.startCol !== range.startColumn
      || range.endCol !== undefined && range.endColumn !== undefined && range.endCol !== range.endColumn) throw new TypeError('表格新范围列坐标别名冲突。')
    for (const key of ['rangeType', 'startAbsoluteRefType', 'endAbsoluteRefType']) if (range[key] !== undefined
      && (typeof range[key] !== 'number' || !Number.isInteger(range[key]) || (range[key] as number) < 0 || (range[key] as number) > 3)) throw new TypeError('表格新范围引用类型无效。')
    const startCol = range.startCol ?? range.startColumn, endCol = range.endCol ?? range.endColumn
    if (typeof startCol !== 'number' || typeof endCol !== 'number') throw new TypeError('表格新范围无效。')
    input.updateRange = { newRange: normalizeSheetCommandRange({ startRow: range.startRow, endRow: range.endRow, startCol, endCol }) }
  }
  if (raw.rowColOperation !== undefined) {
    const op = raw.rowColOperation
    if (!object(op)) throw new TypeError('表格模型行列配置无效。')
    keys(op, ['operationType', 'rowColType', 'index', 'count', 'columnsJson'], '表格模型行列配置包含未知字段。')
    if (op.operationType !== 'insert' && op.operationType !== 'delete' || op.rowColType !== 'row' && op.rowColType !== 'column'
      || typeof op.index !== 'number' || !Number.isSafeInteger(op.index) || op.index < 0 || typeof op.count !== 'number' || !Number.isSafeInteger(op.count) || op.count < 1) throw new TypeError('表格模型行列配置无效。')
    const count = op.count
    if (op.columnsJson !== undefined && (op.operationType !== 'insert' || op.rowColType !== 'column' || !Array.isArray(op.columnsJson)
      || op.columnsJson.length !== op.count || Object.keys(op.columnsJson).length !== op.count
      || Object.keys(op.columnsJson).some(key => !/^(?:0|[1-9]\d*)$/.test(key) || Number(key) >= count))) throw new TypeError('columnsJson只用于对应数量的稠密新增列数组。')
    input.rowColOperation = { operationType: op.operationType, rowColType: op.rowColType, index: op.index, count: op.count,
      ...(Array.isArray(op.columnsJson) ? { columnsJson: op.columnsJson.map(publicColumn) } : {}) }
  }
  if (raw.options !== undefined) {
    if (!object(raw.options)) throw new TypeError('表格显示配置无效。')
    keys(raw.options, ['showHeader'], '表格显示配置包含未知字段。')
    if (raw.options.showHeader !== undefined && typeof raw.options.showHeader !== 'boolean') throw new TypeError('表格标题开关无效。')
    input.options = typeof raw.options.showHeader === 'boolean' ? { showHeader: raw.options.showHeader } : {}
  }
  if (raw.filterButtons !== undefined) {
    if (!object(raw.filterButtons)) throw new TypeError('表格按钮配置无效。')
    keys(raw.filterButtons, ['showAutoFilter', 'columns'], '表格按钮配置包含未知字段。')
    const { showAutoFilter, columns } = raw.filterButtons
    if (showAutoFilter !== undefined && typeof showAutoFilter !== 'boolean' || columns !== undefined && (!object(columns) || Object.values(columns).some(value => typeof value !== 'boolean'))) throw new TypeError('表格按钮开关无效。')
    input.filterButtons = { ...(typeof showAutoFilter === 'boolean' ? { showAutoFilter } : {}),
      ...(object(columns) ? { columns: Object.fromEntries(Object.entries(columns).map(([id, visible]) => [id, visible === true])) } : {}) }
  }
  if (raw.calculatedColumn !== undefined) {
    if (input.updateRange || input.rowColOperation) throw new TypeError('计算列配置不能与结构范围变更混合。')
    input.calculatedColumn = sheetTableCalculatedColumnInput({ unitId: input.unitId, tableId: input.tableId, calculatedColumn: raw.calculatedColumn }).calculatedColumn
    text(input.calculatedColumn.formula, '计算列公式'); text(input.calculatedColumn.columnId, '计算列ID', 512)
  }
  if (Object.hasOwn(raw, 'sortInfo')) {
    const sort = raw.sortInfo
    if (sort === undefined || sort === null) input.sortInfo = null
    else {
      if (!object(sort)) throw new TypeError('表格排序状态无效。')
      keys(sort, ['columnIndex', 'sortState'], '表格排序状态包含未知字段。')
      if (typeof sort.columnIndex !== 'number' || !Number.isSafeInteger(sort.columnIndex) || sort.columnIndex < 0
        || typeof sort.sortState !== 'string' || !['asc', 'desc', 'none'].includes(sort.sortState)) throw new TypeError('表格排序状态无效。')
      input.sortInfo = { columnIndex: sort.columnIndex, sortState: sort.sortState as 'asc' | 'desc' | 'none' }
    }
  }
  if (!configFields.some(key => Object.hasOwn(input, key))) throw new TypeError('请提供至少一项表格配置。')
  return input
}

export function assertSheetTableRename(workbook: WorkbookModel, table: SheetTableModel, name: string): void {
  const lower = name.toLowerCase()
  if (!name || name.length > 255 || !isSheetTableName(name) || /^[A-Za-z]{1,3}\d+$|^R\d+C\d+$/i.test(name)
    || workbook.sheets.some(sheet => sheet.name.toLowerCase() === lower) || workbook.tables?.some(peer => peer.id !== table.id && peer.name.toLowerCase() === lower)
    || readFormulaDefinedNames(workbook).some(value => value.name.toLowerCase() === lower)) throw new TypeError('表格名称无效，或与工作表、表格、定义名称冲突。')
}
function validateGeometry(workbook: WorkbookModel, table: SheetTableModel, changed: boolean): void {
  normalizeSheetCommandRange(table.range)
  if (table.columns.length !== table.range.endCol - table.range.startCol + 1 || table.range.endRow - table.range.startRow + 1 < Math.max(1, Number(table.showHeaderRow) + Number(table.showTotalsRow))) throw new RangeError('表格范围不能容纳其标题、汇总行或字段。')
  if (workbook.tables?.some(peer => peer.id !== table.id && peer.sheetId === table.sheetId && sheetRangesIntersect(peer.range, table.range))) throw new RangeError('表格新范围与其他表格重叠。')
  if (workbook.pivotTables?.some(pivot => pivot.anchor.subUnitId === table.sheetId && pivot.outputRange && sheetRangesIntersect(pivot.outputRange, table.range))) throw new RangeError('表格新范围与透视输出重叠。')
  if (changed && workbook.sheets.find(sheet => sheet.id === table.sheetId)?.mergedRanges.some(range => sheetRangesIntersect(range, table.range))) throw new RangeError('表格新范围不能覆盖合并单元格。')
}
function insertPublicColumn(column: SheetTableColumn, source: SheetTablePublicColumnInput): SheetTableColumn {
  return { ...column, id: source.id, name: source.displayName, formula: source.formula ?? '', formulaIsArray: source.formulaIsArray,
    totalsRowLabel: source.totalsRowLabel, totalsRowFunction: source.totalsRowFunction, totalsRowFormula: source.totalsRowFormula, totalsRowFormulaIsArray: source.totalsRowFormulaIsArray,
    showFilterButton: source.showFilterButton, publicSource: { dataType: source.dataType ?? 'string', meta: cloneModel(source.meta ?? {}), style: cloneModel(source.style ?? {}) } }
}
/** Configuration changes table metadata; the physical insert/remove commands
 * own content movement. New header cells are the only structural hydration. */
export function prepareSheetTableConfigMetadata(workbook: WorkbookModel, raw: SheetTableConfigInput): WorkbookModel {
  const input = sheetTableConfigInput(raw), candidate = cloneModel(workbook)
  if (candidate.id !== input.unitId) throw new RangeError('表格配置工作簿不一致。')
  const table = requireSheetTable(candidate, input.tableId, input.sheetId ?? input.subUnitId), before = cloneModel(table)
  const sheet = candidate.sheets.find(sheet => sheet.id === table.sheetId)!
  if (input.name !== undefined) { assertSheetTableRename(candidate, table, input.name); table.name = input.name }
  if (input.rowColOperation) {
    const op = input.rowColOperation
    if (op.rowColType === 'row') {
      assertSheetTableRowOperation(table, op.index, op.count, op.operationType === 'insert' ? 'insert' : 'remove')
      table.range.endRow += op.operationType === 'insert' ? op.count : -op.count
    } else {
      const offset = op.index - table.range.startCol
      if (offset < 0 || offset > table.columns.length - Number(op.operationType === 'delete') || op.operationType === 'delete' && (offset + op.count > table.columns.length || op.count >= table.columns.length)) throw new RangeError('表格模型列操作越界。')
      if (op.operationType === 'insert') {
        const columns = allocateSheetTableColumns(table, op.count, offset).map((column, index) => op.columnsJson?.[index] ? insertPublicColumn(column, op.columnsJson[index]!) : column)
        const occupied = new Set(candidate.tables?.flatMap(table => table.columns.map(column => column.id)) ?? [])
        for (const column of columns) { if (occupied.has(column.id)) throw new TypeError('新增表列ID重复。'); occupied.add(column.id) }
        table.columns.splice(offset, 0, ...columns)
      } else table.columns.splice(offset, op.count)
      table.range.endCol += op.operationType === 'insert' ? op.count : -op.count
    }
  }
  if (input.updateRange) {
    const range = input.updateRange.newRange, previous = cloneModel(table), count = Array.from({ length: range.endCol - range.startCol + 1 }, (_, offset) => range.startCol + offset)
      .filter(col => col < previous.range.startCol || col > previous.range.endCol).length
    const inserted = allocateSheetTableColumns(table, count)
    let index = 0
    table.columns = Array.from({ length: range.endCol - range.startCol + 1 }, (_, offset) => {
      const col = range.startCol + offset
      return col >= previous.range.startCol && col <= previous.range.endCol ? previous.columns[col - previous.range.startCol]! : inserted[index++]!
    })
    table.range = { ...range }
  }
  if (input.options?.showHeader !== undefined) table.showHeaderRow = input.options.showHeader
  if (input.theme !== undefined) {
    const registered = sheetTableThemeByName(input.theme, candidate)
    if (!input.theme || input.theme !== before.styleName && !registered) throw new TypeError('表格样式尚未注册。')
    if (input.theme !== before.styleName || registered && before.nativeStyleSource) delete table.styleDefinition
    if (registered) delete table.nativeStyleSource
    table.styleName = input.theme
  }
  if (input.filterButtons) {
    if (input.filterButtons.showAutoFilter !== undefined) table.showAutoFilter = input.filterButtons.showAutoFilter
    for (const [id, visible] of Object.entries(input.filterButtons.columns ?? {})) {
      const column = table.columns.find(column => column.id === id)
      if (!column) throw new RangeError('筛选按钮字段不属于当前表格。')
      column.showFilterButton = visible
    }
  }
  const suppliedIds = new Set(input.rowColOperation?.columnsJson?.map(column => column.id) ?? [])
  const oldIds = new Set(before.columns.map(column => column.id)), usedHeaderNames = new Set(table.columns.filter(column => oldIds.has(column.id) || suppliedIds.has(column.id)).map(column => column.name.toLowerCase()))
  if (table.showHeaderRow) for (const [index, column] of table.columns.entries()) if (!oldIds.has(column.id) && !suppliedIds.has(column.id)) {
    const cell = sheet.cells[`${table.range.startRow}:${table.range.startCol + index}`]
    const header = cell?.richText?.map(run => typeof run.text === 'string' ? run.text : '').join('') ?? (cell?.value === null || cell?.value === undefined ? '' : String(cell.value))
    const base = header.trim().slice(0, 255) || column.name
    let name = base, suffix = 2
    while (usedHeaderNames.has(name.toLowerCase())) { const ending = `_${suffix++}`; name = base.slice(0, 255 - ending.length) + ending }
    column.name = name; usedHeaderNames.add(name.toLowerCase())
  }
  const names = new Set<string>(), ids = new Set<string>()
  for (const column of table.columns) {
    text(column.name, '表列名', 255)
    if (!column.name.trim() || column.name.length > 255 || names.has(column.name.toLowerCase()) || ids.has(column.id)) throw new TypeError('表格字段名称或ID重复。')
    names.add(column.name.toLowerCase()); ids.add(column.id)
  }
  if (table.autoFilter) {
    const rules = new Map(before.columns.map((column, index) => [column.id, before.autoFilter?.columns[before.range.startCol + index]]))
    table.autoFilter.range = sheetTableAutoFilterRange(table)
    table.autoFilter.columns = Object.fromEntries(table.columns.flatMap((column, index) => {
      const rule = rules.get(column.id)
      return rule ? [[table.range.startCol + index, cloneModel(rule)]] : []
    }))
  }
  if (table.sortInfo) table.sortInfo.criteria = table.sortInfo.criteria.filter(criterion => ids.has(criterion.columnId))
  if (Object.hasOwn(input, 'sortInfo')) {
    const sort = input.sortInfo
    if (sort && sort.columnIndex >= table.columns.length) throw new RangeError('排序状态字段不属于当前表格。')
    table.sortInfo = { criteria: !sort || sort.sortState === 'none' ? [] : [{ columnId: table.columns[sort.columnIndex]!.id, direction: sort.sortState === 'asc' ? 'ascending' : 'descending' }] }
  }
  const changed = JSON.stringify(before.range) !== JSON.stringify(table.range)
  validateGeometry(candidate, table, changed)
  sheet.rowCount = Math.max(sheet.rowCount ?? 1_048_576, table.range.endRow + 1); sheet.columnCount = Math.max(sheet.columnCount ?? 16_384, table.range.endCol + 1)
  if (table.showHeaderRow) for (const [index, column] of table.columns.entries()) if (!before.columns.some(old => old.id === column.id)) {
    const row = table.range.startRow, col = table.range.startCol + index, key = `${row}:${col}`, previous = sheet.cells[key]
    const caption = previous?.richText?.map(run => run.text).join('') ?? String(previous?.value ?? '')
    if (previous && !previous.formula && caption === column.name) continue
    const cell = createCell(row, col, column.name)
    if (previous) for (const field of ['style', 'authoredStyle', 'authoredStyleReference', 'clearedStyleProperties', 'themeStyle'] as const) {
      if (previous[field] !== undefined) Object.assign(cell, { [field]: cloneModel(previous[field]) })
    }
    sheet.cells[key] = cell
  }
  return candidate
}
