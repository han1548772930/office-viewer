import type { CellRange, SheetTableModel, WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { planWorkbookCellShiftCommand, type SheetCellShiftCandidateFinalizer } from '../sheet-workbench/sheet-cell-shift-command.ts'
import { assertSheetTableCommandContext } from './sheet-table-create.ts'
import { requireSheetTable, sheetTableDataRows, type SheetTableFilterTarget } from './sheet-table-filter.ts'

export const SHEET_TABLE_ROW_COMMANDS = {
  insert: 'sheet.command.table-insert-row-at', remove: 'sheet.command.table-remove-row-at',
  append: 'sheet.command.table-append-rows', insertSelection: 'sheet.command.table-insert-row', removeSelection: 'sheet.command.table-remove-row',
} as const
export interface SheetTableRowCommandInput extends SheetTableFilterTarget { index: number; count?: number; dismantlePartialMerges?: boolean }
export interface SheetTableAppendRowsInput extends SheetTableFilterTarget { count?: number; dismantlePartialMerges?: boolean }
export class SheetTableRowMergeConfirmationError extends Error {
  readonly ranges: CellRange[]
  constructor(ranges: readonly CellRange[]) {
    super('下方移动区域包含跨越表格列带的合并单元格，确认后将拆分这些合并。')
    this.name = 'SheetTableRowMergeConfirmationError'; this.ranges = cloneModel([...ranges])
  }
}
const contextFields = ['unitId', 'tableId', 'sheetId', 'subUnitId', 'count', 'dismantlePartialMerges',
  'expectedRevision', 'expectedHistoryGeneration', 'expectedUserId', 'host']
export function sheetTableRowCommandInput(value: unknown): SheetTableRowCommandInput {
  assertSheetTableCommandContext(value)
  if (Object.keys(value).some(key => ![...contextFields, 'index'].includes(key))) throw new TypeError('表格行命令包含未知字段。')
  if (typeof value.unitId !== 'string' || !value.unitId.trim() || !('tableId' in value) || typeof value.tableId !== 'string' || !value.tableId.trim()
    || !('index' in value) || typeof value.index !== 'number' || !Number.isSafeInteger(value.index) || value.index < 0 || value.index >= 1_048_576) throw new TypeError('表格行目标或位置无效。')
  const count = 'count' in value ? value.count : undefined, dismantle = 'dismantlePartialMerges' in value ? value.dismantlePartialMerges : undefined
  if (count !== undefined && (typeof count !== 'number' || !Number.isSafeInteger(count) || count < 1 || count > 1_048_576)) throw new RangeError('表格行数量须为1至1048576的整数。')
  if (dismantle !== undefined && typeof dismantle !== 'boolean') throw new TypeError('拆分合并选项须为布尔值。')
  return { unitId: value.unitId, tableId: value.tableId, sheetId: value.sheetId, subUnitId: value.subUnitId, index: value.index,
    count: typeof count === 'number' ? count : 1, ...(typeof dismantle === 'boolean' ? { dismantlePartialMerges: dismantle } : {}),
    expectedRevision: value.expectedRevision, expectedHistoryGeneration: value.expectedHistoryGeneration, expectedUserId: value.expectedUserId, host: value.host }
}
export function sheetTableAppendRowsInput(value: unknown): SheetTableAppendRowsInput {
  assertSheetTableCommandContext(value)
  if (Object.keys(value).some(key => !contextFields.includes(key))) throw new TypeError('表格追加行命令包含未知字段。')
  const { index: _index, ...input } = sheetTableRowCommandInput({ ...value, index: 0 })
  return input
}
/** Only data rows participate. The header/totals stay physical rows, including
 * when the final data row is deleted; a table without either retains one row. */
export function assertSheetTableRowOperation(table: SheetTableModel, index: number, count: number, action: 'insert' | 'remove'): void {
  const rows = sheetTableDataRows(table)
  if (!Number.isSafeInteger(count) || count < 1 || !Number.isSafeInteger(index) || index < rows.startRow
    || index > rows.endRow + (action === 'insert' ? 1 : 0) || action === 'remove' && index + count - 1 > rows.endRow
    || action === 'remove' && table.range.endRow - table.range.startRow + 1 - count < Math.max(1, Number(table.showHeaderRow) + Number(table.showTotalsRow))) {
    throw new RangeError('仅能编辑表格数据行，标题和汇总行须保留；无标题及汇总的表格至少保留一行。')
  }
  if (action === 'insert' && table.range.endRow + count >= 1_048_576) throw new RangeError('表格新增行超出Office行上限。')
}
export function planSheetTableRowCommand(workbook: WorkbookModel, raw: SheetTableRowCommandInput, action: 'insert' | 'remove', userId: string, region?: string,
  finalizeCandidate?: SheetCellShiftCandidateFinalizer) {
  const input = sheetTableRowCommandInput(raw), table = requireSheetTable(workbook, input.tableId, input.sheetId ?? input.subUnitId), count = input.count ?? 1
  if (input.unitId !== workbook.id) throw new RangeError('表格行目标工作簿不一致。')
  if (action !== 'insert' && action !== 'remove') throw new TypeError('表格行动作无效。')
  assertSheetTableRowOperation(table, input.index, count, action)
  const range = { startRow: input.index, endRow: input.index + count - 1, startCol: table.range.startCol, endCol: table.range.endCol }
  return planWorkbookCellShiftCommand(workbook, table.sheetId, range, action === 'insert' ? 'down' : 'up', userId,
    input.dismantlePartialMerges ?? false, [range], region, undefined, table.id, finalizeCandidate)
}
