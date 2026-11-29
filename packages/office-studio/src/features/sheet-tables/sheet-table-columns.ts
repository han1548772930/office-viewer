import type { CellRange, WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { assertSheetTableCommandContext } from './sheet-table-create.ts'
import { requireSheetTable, type SheetTableFilterTarget } from './sheet-table-filter.ts'
import { planWorkbookCellShiftCommand } from '../sheet-workbench/sheet-cell-shift-command.ts'

export const SHEET_TABLE_COLUMN_COMMANDS = {
  insert: 'sheet.command.table-insert-column-at', remove: 'sheet.command.table-remove-column-at',
} as const
export interface SheetTableColumnCommandInput extends SheetTableFilterTarget {
  /** Absolute worksheet column, as in the fixed public command. */
  index: number
  count?: number
  dismantlePartialMerges?: boolean
}
export interface SheetTableColumnPublication {
  unitId: string
  sheetId: string
  tableId: string
  baseRevision: number
  revision: number
  historyGeneration: number
  userId: string
  range: CellRange
  columnIds: string[]
  primary: { row: number; column: number }
}
export class SheetTableColumnMergeConfirmationError extends Error {
  readonly ranges: CellRange[]
  constructor(ranges: readonly CellRange[]) {
    super('移动的尾部包含跨越表格行带的合并单元格，确认后将拆分这些合并。')
    this.name = 'SheetTableColumnMergeConfirmationError'
    this.ranges = cloneModel([...ranges])
  }
}
export function sheetTableColumnCommandInput(value: unknown): SheetTableColumnCommandInput {
  assertSheetTableCommandContext(value)
  if (Object.keys(value).some(key => !['unitId', 'tableId', 'sheetId', 'subUnitId', 'index', 'count', 'dismantlePartialMerges',
    'expectedRevision', 'expectedHistoryGeneration', 'expectedUserId', 'host'].includes(key))) throw new TypeError('表格列命令包含未知字段。')
  if (!('tableId' in value) || typeof value.tableId !== 'string' || !value.tableId.trim()
    || !('unitId' in value) || typeof value.unitId !== 'string' || !value.unitId.trim()
    || !('index' in value) || typeof value.index !== 'number' || !Number.isSafeInteger(value.index) || value.index < 0 || value.index >= 16_384) throw new TypeError('表格列目标或插入位置无效。')
  const count: unknown = 'count' in value ? value.count : undefined
  const dismantle: unknown = 'dismantlePartialMerges' in value ? value.dismantlePartialMerges : undefined
  if (count !== undefined && (typeof count !== 'number' || !Number.isSafeInteger(count) || count < 1 || count > 16_384)) throw new RangeError('表格列数量须为1至16384的整数。')
  if (dismantle !== undefined && typeof dismantle !== 'boolean') throw new TypeError('拆分合并选项须为布尔值。')
  return { unitId: value.unitId, tableId: value.tableId, sheetId: value.sheetId, subUnitId: value.subUnitId, index: value.index,
    count: typeof count === 'number' ? count : 1, ...(typeof dismantle === 'boolean' ? { dismantlePartialMerges: dismantle } : {}),
    expectedRevision: value.expectedRevision, expectedHistoryGeneration: value.expectedHistoryGeneration, expectedUserId: value.expectedUserId, host: value.host }
}
export function planSheetTableColumnCommand(workbook: WorkbookModel, raw: SheetTableColumnCommandInput, action: 'insert' | 'remove', userId: string, region?: string) {
  const input = sheetTableColumnCommandInput(raw), table = requireSheetTable(workbook, input.tableId, input.sheetId ?? input.subUnitId)
  const count = input.count ?? 1
  if (input.unitId !== workbook.id) throw new RangeError('表格列目标工作簿不一致。')
  if (action !== 'insert' && action !== 'remove') throw new TypeError('表格列动作无效。')
  if (input.index < table.range.startCol || input.index > table.range.endCol + (action === 'insert' ? 1 : 0)
    || action === 'remove' && (input.index + count - 1 > table.range.endCol || count >= table.columns.length)) throw new RangeError('操作列必须位于目标表格内，且至少保留一列。')
  const range = { startRow: table.range.startRow, endRow: table.range.endRow, startCol: input.index, endCol: input.index + count - 1 }
  return planWorkbookCellShiftCommand(workbook, table.sheetId, range, action === 'insert' ? 'right' : 'left', userId,
    input.dismantlePartialMerges ?? false, [range], region, table.id)
}
