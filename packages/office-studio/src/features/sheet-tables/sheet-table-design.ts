import type { SheetCellShiftEdit } from '../../domain/sheet-cell-shift.ts'
import type { SheetTableModel, WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { applyCellValue } from '../../api/model-utils.ts'
import { assertSheetTableCommandContext } from './sheet-table-create.ts'
import { prepareSheetTableConfigMetadata, sheetTableConfigInput, type SheetTableConfigInput } from './sheet-table-config.ts'
import { requireSheetTable, sheetTableDataRows, type SheetTableFilterTarget } from './sheet-table-filter.ts'
import { prepareSheetTableCalculatedColumn } from './sheet-table-calculated-columns.ts'
import { planSheetTableRowCommand, SheetTableRowMergeConfirmationError } from './sheet-table-rows.ts'
import { normalizeSheetTablePublicColumn } from './sheet-table-public-api.ts'
import { assertSheetTableConvertibleStyle } from './sheet-table-convert.ts'
import { captureSheetTableTotalsRowSource, restoreSheetTableTotalsRowSource, updateHiddenSheetTableTotalsCell,
  fillSheetTableTotalsRow, SHEET_TABLE_TOTALS_FUNCTIONS, type SheetTableTotalsFunction } from './sheet-table-totals.ts'
import { normalizeSheetTableTotalsRowSource } from './sheet-table-totals-source.ts'
import { applyWorkbookTableConfigResources } from '../sheet-workbench/sheet-table-config-resources.ts'

export const SHEET_TABLE_DESIGN_COMMAND = 'sheet.command.set-table-design'
export interface SheetTableDesignColumnInput { columnId: string; function: SheetTableTotalsFunction; formula?: string; formulaIsArray?: boolean; label?: string }
export interface SheetTableDesignInput extends SheetTableFilterTarget {
  showTotalsRow?: boolean; showFirstColumn?: boolean; showLastColumn?: boolean; showRowStripes?: boolean; showColumnStripes?: boolean
  totalsColumns?: SheetTableDesignColumnInput[]
  settings?: Pick<SheetTableConfigInput, 'options' | 'filterButtons' | 'calculatedColumn'>
  dismantlePartialMerges?: boolean
}
export type SheetTableDesignChanges = Pick<SheetTableDesignInput, 'showTotalsRow' | 'showFirstColumn' | 'showLastColumn' | 'showRowStripes' | 'showColumnStripes' | 'totalsColumns'>
export interface SheetTableDesignPlan { workbook: WorkbookModel; edits: SheetCellShiftEdit[] }
export class SheetTableDesignError extends Error {
  readonly code: 'TABLE_DESIGN_STYLE_REQUIRED' | 'TABLE_TOTALS_SOURCE_REQUIRED';
  constructor(code: 'TABLE_DESIGN_STYLE_REQUIRED' | 'TABLE_TOTALS_SOURCE_REQUIRED', message: string) { super(message);
    this.code = code;
     this.name = 'SheetTableDesignError' }
}
const object = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)
const flags = ['showTotalsRow', 'showFirstColumn', 'showLastColumn', 'showRowStripes', 'showColumnStripes', 'dismantlePartialMerges'] as const
const configTarget = (input: SheetTableFilterTarget): SheetTableFilterTarget => ({ unitId: input.unitId, tableId: input.tableId,
  sheetId: input.sheetId, subUnitId: input.subUnitId, expectedRevision: input.expectedRevision,
  expectedHistoryGeneration: input.expectedHistoryGeneration, expectedUserId: input.expectedUserId, host: input.host })
export function sheetTableDesignInput(raw: unknown): SheetTableDesignInput {
  assertSheetTableCommandContext(raw)
  const source = raw as Record<string, unknown>
  if (typeof source.unitId !== 'string' || !source.unitId.trim() || typeof source.tableId !== 'string' || !source.tableId.trim()
    || Object.keys(source).some(key => !['unitId', 'sheetId', 'subUnitId', 'tableId', 'expectedRevision', 'expectedHistoryGeneration', 'expectedUserId', 'host', ...flags, 'totalsColumns', 'settings'].includes(key))) throw new TypeError('表格设计参数无效。')
  const input: SheetTableDesignInput = { unitId: source.unitId, tableId: source.tableId, sheetId: raw.sheetId, subUnitId: raw.subUnitId,
    expectedRevision: raw.expectedRevision, expectedHistoryGeneration: raw.expectedHistoryGeneration, expectedUserId: raw.expectedUserId, host: raw.host }
  for (const key of flags) if (source[key] !== undefined) {
    if (typeof source[key] !== 'boolean') throw new TypeError('表格设计开关必须是布尔值。')
    input[key] = source[key]
  }
  if (source.totalsColumns !== undefined) {
    const columns = source.totalsColumns, ids = new Set<string>()
    if (!Array.isArray(columns) || columns.length > 16_384 || Object.keys(columns).length !== columns.length
      || Object.keys(columns).some(key => !/^(?:0|[1-9]\d*)$/.test(key) || Number(key) >= columns.length)) throw new TypeError('汇总字段配置必须是稠密数组。')
    input.totalsColumns = columns.map(raw => {
      if (!object(raw) || Object.keys(raw).some(key => !['columnId', 'function', 'formula', 'formulaIsArray', 'label'].includes(key)) || !SHEET_TABLE_TOTALS_FUNCTIONS.some(value => value === raw.function)) throw new TypeError('汇总字段函数无效。')
      const column = normalizeSheetTablePublicColumn({ id: raw.columnId, displayName: '_', totalsRowFunction: raw.function,
        ...(raw.formulaIsArray === undefined ? {} : { totalsRowFormulaIsArray: raw.formulaIsArray }),
        ...(raw.formula === undefined ? {} : { totalsRowFormula: raw.formula }), ...(raw.label === undefined ? {} : { totalsRowLabel: raw.label }) })
      const formula = column.totalsRowFormula?.trim()
      if (ids.has(column.id)) throw new TypeError('汇总字段配置不能重复。')
      ids.add(column.id)
      if (raw.function === 'custom' && !formula || raw.function !== 'custom' && (formula || raw.formulaIsArray !== undefined) || raw.function !== 'none' && column.totalsRowLabel) throw new TypeError('汇总函数、公式与标签配置冲突。')
      return { columnId: column.id, function: raw.function as SheetTableTotalsFunction,
        ...(formula ? { formula: formula.startsWith('=') ? formula : `=${formula}` } : {}),
        ...(column.totalsRowFormulaIsArray === undefined ? {} : { formulaIsArray: column.totalsRowFormulaIsArray }),
        ...(column.totalsRowLabel === undefined ? {} : { label: column.totalsRowLabel }) }
    })
  }
  if (source.settings !== undefined) {
    if (!object(source.settings) || Object.keys(source.settings).some(key => !['options', 'filterButtons', 'calculatedColumn'].includes(key))) throw new TypeError('表格设计只可合并标题、筛选按钮与计算列设置。')
    if (Object.keys(source.settings).length) {
      const parsed = sheetTableConfigInput({ ...source.settings, ...configTarget(input) })
      input.settings = { ...(parsed.options ? { options: parsed.options } : {}), ...(parsed.filterButtons ? { filterButtons: parsed.filterButtons } : {}),
        ...(parsed.calculatedColumn ? { calculatedColumn: parsed.calculatedColumn } : {}) }
    }
  }
  if (!flags.slice(0, 5).some(key => input[key] !== undefined) && !input.totalsColumns?.length && !input.settings) throw new TypeError('请至少提供一个表格设计字段。')
  return input
}
function totalSourceUnsupported(workbook: WorkbookModel, table: SheetTableModel): boolean {
  const sheet = workbook.sheets.find(sheet => sheet.id === table.sheetId)!
  return table.columns.some((column, index) => {
    const cell = table.showTotalsRow ? sheet.cells[`${table.range.endRow}:${table.range.startCol + index}`]
      : table.totalsRowSource?.columns[column.id]?.cell
    const marker = cell?.metadata?.nativeFormula
    const unresolved = cell?.metadata?.unresolvedNativeFormula
    if (object(unresolved) && unresolved.formula === cell?.formula) return true
    if (!marker || typeof marker !== 'object' || Array.isArray(marker) || (marker as Record<string, unknown>).type !== 'array'
      || (marker as Record<string, unknown>).formula !== cell?.formula) return false
    const source = marker as Record<string, unknown>
    return source.reference !== undefined || source.ref !== undefined
  })
}
/** Physical totals changes reuse table row-band movement and one final candidate. */
export function planSheetTableDesignCommand(workbook: WorkbookModel, raw: SheetTableDesignInput, userId: string, region?: string): SheetTableDesignPlan {
  const input = sheetTableDesignInput(raw), original = requireSheetTable(workbook, input.tableId, input.sheetId ?? input.subUnitId)
  if (workbook.id !== input.unitId) throw new RangeError('表格设计工作簿不一致。')
  const changedTotals = input.showTotalsRow !== undefined && input.showTotalsRow !== original.showTotalsRow
  const changedStyle = (['showFirstColumn', 'showLastColumn', 'showRowStripes', 'showColumnStripes'] as const).some(key => input[key] !== undefined && input[key] !== original[key])
  if (changedTotals || changedStyle) {
    try { assertSheetTableConvertibleStyle(original, workbook) }
    catch { throw new SheetTableDesignError('TABLE_DESIGN_STYLE_REQUIRED', '此表格样式尚未完整投影，设计修改可能丢失格式；已保留原表格。') }
  }
  if (changedTotals && totalSourceUnsupported(workbook, original)) throw new SheetTableDesignError('TABLE_TOTALS_SOURCE_REQUIRED',
    '原汇总行含尚未映射的多格数组公式来源，显示切换前需要完整数组适配；已保留原表格。')
  const metadata = { ...(input.settings?.options ? { options: input.settings.options } : {}), ...(input.settings?.filterButtons ? { filterButtons: input.settings.filterButtons } : {}) }
  let candidate = cloneModel(workbook)
  const edits: SheetCellShiftEdit[] = []
  const shift = (index: number, action: 'insert' | 'remove', finalize?: (owned: WorkbookModel) => void) => {
    const plan = planSheetTableRowCommand(candidate, { unitId: input.unitId, sheetId: original.sheetId, tableId: original.id, index, count: 1,
      dismantlePartialMerges: input.dismantlePartialMerges }, action, userId, region, finalize)
    if (plan.requiresConfirmation) throw new SheetTableRowMergeConfirmationError(plan.mergeRanges)
    candidate = plan.workbook; edits.push(plan.edit)
  }
  const finish = (owned: WorkbookModel, restored: ReadonlySet<string> = new Set()) => {
    // The shared planner keeps its target sheet object while computing capacity;
    // adopt cloned service plans without replacing that already-owned identity.
    const adopt = (next: WorkbookModel) => {
      const sheets = owned.sheets
      for (const sheet of sheets) Object.assign(sheet, next.sheets.find(item => item.id === sheet.id)!)
      Object.assign(owned, next, { sheets })
    }
    if (Object.keys(metadata).length) adopt(prepareSheetTableConfigMetadata(owned, { ...configTarget(input), ...metadata }))
    const table = requireSheetTable(owned, original.id)
    for (const key of ['showFirstColumn', 'showLastColumn', 'showRowStripes', 'showColumnStripes'] as const) if (input[key] !== undefined) table[key] = input[key]
    const changedColumns = new Set<string>()
    for (const entry of input.totalsColumns ?? []) {
      const column = table.columns.find(column => column.id === entry.columnId)
      if (!column) throw new RangeError('汇总字段不属于目标表格。')
      const footer = table.showTotalsRow ? owned.sheets.find(sheet => sheet.id === table.sheetId)!.cells[`${table.range.endRow}:${table.range.startCol + table.columns.indexOf(column)}`]
        : table.totalsRowSource?.columns[column.id]?.cell
      const marker = footer?.metadata?.nativeFormula
      if (entry.function === 'custom' && entry.formula !== footer?.formula && footer?.metadata?.unresolvedNativeFormula) {
        throw new SheetTableDesignError('TABLE_TOTALS_SOURCE_REQUIRED', '此汇总格含未解析数组来源，需先完成数组公式适配；当前设计配置未改变原公式。')
      }
      const existingArray = !!marker && typeof marker === 'object' && !Array.isArray(marker) && (marker as Record<string, unknown>).type === 'array'
        && (marker as Record<string, unknown>).formula === footer?.formula
      column.totalsRowFunction = entry.function; column.totalsRowFormula = entry.function === 'custom' ? entry.formula! : null
      column.totalsRowFormulaIsArray = entry.function === 'custom' ? entry.formulaIsArray ?? (existingArray || column.totalsRowFormulaIsArray) : false
      column.totalsRowLabel = entry.function === 'none' ? entry.label ?? null : null; changedColumns.add(column.id)
      if (!table.showTotalsRow) updateHiddenSheetTableTotalsCell(owned, table, column.id)
    }
    if (table.showTotalsRow && (changedTotals || changedColumns.size)) {
      const write = changedTotals ? new Set(table.columns.filter(column => !restored.has(column.id) || changedColumns.has(column.id)).map(column => column.id)) : changedColumns
      fillSheetTableTotalsRow(owned, table, write)
    }
    if (input.settings?.calculatedColumn) adopt(prepareSheetTableCalculatedColumn(owned,
      { unitId: input.unitId, sheetId: original.sheetId, tableId: original.id, calculatedColumn: input.settings.calculatedColumn }))
    applyWorkbookTableConfigResources(owned, workbook, original.id)
    const finalTable = requireSheetTable(owned, original.id)
    if (finalTable.totalsRowSource) finalTable.totalsRowSource = normalizeSheetTableTotalsRowSource(finalTable.totalsRowSource, finalTable)
  }
  let table = requireSheetTable(candidate, original.id)
  if (changedTotals && input.showTotalsRow) {
    shift(table.range.endRow + 1, 'insert', owned => {
      const table = requireSheetTable(owned, original.id), sheet = owned.sheets.find(sheet => sheet.id === table.sheetId)!
      for (let col = table.range.startCol; col <= table.range.endCol; col++) sheet.cells[`${table.range.endRow}:${col}`] =
        applyCellValue(sheet.cells[`${table.range.endRow}:${col}`], table.range.endRow, col, { v: null }, owned, sheet)
      const restored = restoreSheetTableTotalsRowSource(owned, table)
      table.showTotalsRow = true
      finish(owned, restored)
    })
  } else if (changedTotals) {
    const data = sheetTableDataRows(table)
    if (!table.showHeaderRow && data.startRow > data.endRow) { shift(table.range.endRow, 'insert'); table = requireSheetTable(candidate, original.id) }
    const row = table.range.endRow
    captureSheetTableTotalsRowSource(candidate, table)
    shift(row, 'remove', owned => finish(owned))
  } else finish(candidate)
  return { workbook: candidate, edits }
}

/** Only a removed totals cell needs an in-table clamp; other primary points retain their coordinates. */
export function sheetTableDesignPrimary(before: SheetTableModel, after: SheetTableModel, primary: { row: number; column: number }): { row: number; column: number } {
  if (primary.row >= before.range.startRow && primary.row <= before.range.endRow && primary.column >= before.range.startCol && primary.column <= before.range.endCol) {
    return { row: Math.max(after.range.startRow, Math.min(after.range.endRow, primary.row)),
      column: Math.max(after.range.startCol, Math.min(after.range.endCol, primary.column)) }
  }
  return { ...primary }
}
