import type { SheetTableColumn, SheetTableColumnPublicSource, SheetTableConditionInfo, SheetTableModel, WorkbookModel } from '../../domain/model.ts'
import type { RecordValue } from '../../domain/record-value.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { isSheetTableName } from './sheet-tables.ts'
import { normalizeSheetTableColumnPublicSource } from './sheet-table-column-source.ts'
import { parseSheetAddress } from '../sheet-workbench/sheet-workbench.ts'

export const TableColumnFilterTypeEnum = Object.freeze({ manual: 'manual', condition: 'condition', color: 'color', record: 'record' } as const)
export const TableConditionTypeEnum = Object.freeze({ Date: 'date', Number: 'number', String: 'string', Logic: 'logic' } as const)
export const TableNumberCompareTypeEnum = Object.freeze({ Equal: 'equal', NotEqual: 'notEqual', GreaterThan: 'greaterThan', GreaterThanOrEqual: 'greaterThanOrEqual',
  LessThan: 'lessThan', LessThanOrEqual: 'lessThanOrEqual', Between: 'between', NotBetween: 'notBetween', Above: 'above', Below: 'below', TopN: 'topN',
  BottomN: 'bottomN', TopPercent: 'topPercent', BottomPercent: 'bottomPercent' } as const)
export const TableStringCompareTypeEnum = Object.freeze({
  Equal: 'equal', NotEqual: 'notEqual', Contains: 'contains', NotContains: 'notContains',
  StartsWith: 'startsWith', NotStartsWith: 'notStartsWith', EndsWith: 'endsWith', NotEndsWith: 'notEndsWith',
} as const)
export const TableDateCompareTypeEnum = Object.freeze({ Equal: 'equal', NotEqual: 'notEqual', After: 'after', AfterOrEqual: 'afterOrEqual', Before: 'before', BeforeOrEqual: 'beforeOrEqual',
  Between: 'between', NotBetween: 'notBetween', Today: 'today', Yesterday: 'yesterday', Tomorrow: 'tomorrow', ThisWeek: 'thisWeek', LastWeek: 'lastWeek', NextWeek: 'nextWeek',
  ThisMonth: 'thisMonth', LastMonth: 'lastMonth', NextMonth: 'nextMonth', ThisQuarter: 'thisQuarter', LastQuarter: 'lastQuarter', NextQuarter: 'nextQuarter',
  ThisYear: 'thisYear', LastYear: 'lastYear', NextYear: 'nextYear', YearToDate: 'yearToDate', Quarter: 'quarter', Month: 'month',
  M1: 'm1', M2: 'm2', M3: 'm3', M4: 'm4', M5: 'm5', M6: 'm6', M7: 'm7', M8: 'm8', M9: 'm9', M10: 'm10', M11: 'm11', M12: 'm12', Q1: 'q1', Q2: 'q2', Q3: 'q3', Q4: 'q4' } as const)
export interface SheetTablePublicColumnInput {
  id: string; displayName: string; dataType?: SheetTableColumnPublicSource['dataType']; formula?: string; formulaIsArray?: boolean
  totalsRowLabel?: string; totalsRowFunction?: string; totalsRowFormula?: string; totalsRowFormulaIsArray?: boolean; showFilterButton?: boolean
  meta?: Record<string, unknown>; style?: Record<string, unknown>
}
export interface SheetTablePublicColumn extends SheetTablePublicColumnInput { dataType: SheetTableColumnPublicSource['dataType']; formula: string;
  meta: Record<string, unknown>; style: Record<string, unknown>; showFilterButton: boolean }
export type SheetTablePublicCondition = Exclude<SheetTableConditionInfo, { conditionType: 'date' | 'logic' }> | { conditionType: 'date'; compareType: typeof TableDateCompareTypeEnum[keyof typeof TableDateCompareTypeEnum];
  expectedValue?: string | [string, string] | Date | [Date, Date]; anchorTime?: number }
  | { conditionType: 'logic'; compareType: 'and' | 'or'; expectedValue: SheetTablePublicCondition[] }
export type SheetTablePublicFilter = { filterType: 'manual'; values: string[]; isAllSelected?: boolean }
  | { filterType: 'condition'; filterInfo: SheetTablePublicCondition }
  | { filterType: 'color'; cellFillColors?: Array<string | null>; cellTextColors?: Array<string | null> }
  | { filterType: 'record'; mode: 'include' | 'exclude'; values: RecordValue[] }
export interface SheetTablePublicOptions {
  showHeader?: boolean; showFooter?: boolean; showAutoFilter?: boolean; tableStyleId?: string; hasTotalRow?: boolean
  columns?: SheetTablePublicColumnInput[]; filters?: Array<SheetTablePublicFilter | undefined>
}
export interface SheetTableInfo {
  id: string; name: string; subUnitId: string; range: { startRow: number; startColumn: number; endRow: number; endColumn: number }
  meta: Record<string, unknown>; columns: SheetTablePublicColumn[]; showHeader: boolean; showAutoFilter: boolean
}
export interface SheetTableInfoWithUnitId extends SheetTableInfo { unitId: string }
const object = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)

function text(value: unknown, label: string, maximum = 32768): string {
  if (typeof value !== 'string' || value.length > maximum || /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/u.test(value)
    || [...value].some(character => { const point = character.codePointAt(0)!; return point >= 0xd800 && point <= 0xdfff })) throw new TypeError(`${label}无效。`)
  return value
}
/** Shared by public creation and structural config; no second column authority. */
export function normalizeSheetTablePublicColumn(value: unknown): SheetTablePublicColumnInput {
  if (!object(value) || Object.keys(value).some(key => !['id', 'displayName', 'dataType', 'formula', 'formulaIsArray', 'totalsRowLabel', 'totalsRowFunction', 'totalsRowFormula', 'totalsRowFormulaIsArray', 'showFilterButton', 'meta', 'style'].includes(key))) throw new TypeError('公开表列包含无效字段。')
  const id = text(value.id, '表列ID', 512), displayName = text(value.displayName, '表列名', 255)
  if (!id.trim() || !displayName.trim()) throw new TypeError('表列ID和名称不能为空。')
  const source = normalizeSheetTableColumnPublicSource({ dataType: value.dataType ?? 'string', meta: value.meta ?? {}, style: value.style ?? {} })
  const result: SheetTablePublicColumnInput = { id, displayName, ...source }
  for (const key of ['formulaIsArray', 'totalsRowFormulaIsArray', 'showFilterButton'] as const) if (value[key] !== undefined) {
    if (typeof value[key] !== 'boolean') throw new TypeError('公开表列开关无效。')
    result[key] = value[key]
  }
  for (const key of ['formula', 'totalsRowLabel', 'totalsRowFunction', 'totalsRowFormula'] as const) if (value[key] !== undefined) result[key] = text(value[key], key)
  if (result.formula?.trim() === '=' || result.totalsRowFormula?.trim() === '=') throw new TypeError('公开表列公式无效。')
  if (result.totalsRowFunction !== undefined && !['none', 'sum', 'min', 'max', 'average', 'count', 'countNums', 'stdDev', 'var', 'custom'].includes(result.totalsRowFunction)) throw new TypeError('表列汇总函数无效。')
  return result
}
export function sheetTableColumnToPublic(column: SheetTableColumn): SheetTablePublicColumn {
  return { id: column.id, displayName: column.name, dataType: column.publicSource?.dataType ?? 'string', formula: column.formula ?? '',
    ...(column.formulaIsArray === undefined ? {} : { formulaIsArray: column.formulaIsArray }),
    ...(column.totalsRowLabel == null ? {} : { totalsRowLabel: column.totalsRowLabel }),
    ...(column.totalsRowFunction == null ? {} : { totalsRowFunction: column.totalsRowFunction }),
    ...(column.totalsRowFormula == null ? {} : { totalsRowFormula: column.totalsRowFormula }),
    ...(column.totalsRowFormulaIsArray === undefined ? {} : { totalsRowFormulaIsArray: column.totalsRowFormulaIsArray }),
    showFilterButton: column.showFilterButton !== false, meta: cloneModel(column.publicSource?.meta ?? {}), style: cloneModel(column.publicSource?.style ?? {}) }
}
/** Detached fixed info DTO; native IDs remain available through the local table handle. */
export function sheetTableInfo(table: SheetTableModel, unitId: string): SheetTableInfoWithUnitId {
  return { unitId, id: table.id, name: table.name, subUnitId: table.sheetId,
    range: { startRow: table.range.startRow, endRow: table.range.endRow, startColumn: table.range.startCol, endColumn: table.range.endCol },
    meta: cloneModel(table.meta ?? {}), columns: table.columns.map(sheetTableColumnToPublic), showHeader: table.showHeaderRow, showAutoFilter: table.showAutoFilter !== false }
}
/** Fixed Facade validates names before dispatch; the lower command may allocate an automatic name. */
export function isSheetTablePublicName(workbook: WorkbookModel, name: unknown): name is string {
  return typeof name === 'string' && name === name.trim() && name.length <= 255 && isSheetTableName(name)
    && !workbook.sheets.some(sheet => sheet.name.toLowerCase() === name.toLowerCase())
    && !parseSheetAddress(name, { rowCount: 1_048_576, columnCount: 16_384 }) && !/^[A-Za-z]{1,3}\d+$|^R\d+C\d+$/i.test(name)
}
