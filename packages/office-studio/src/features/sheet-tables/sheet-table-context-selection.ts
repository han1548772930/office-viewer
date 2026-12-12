import type { CellRange } from '../../domain/model.ts'

export const SHEET_TABLE_SELECTION_COLUMN_COMMANDS = {
  insert: 'sheet.command.table-insert-col', remove: 'sheet.command.table-remove-col',
} as const

interface SelectionRectangle { startRow: number; endRow: number; startColumn: number; endColumn: number }

/** Only one fully contained rectangle can address a table structure command. */
export function sheetTableContextSelection(table: CellRange, ranges: readonly SelectionRectangle[]) {
  const range = ranges[0]
  if (!range || ranges.length !== 1 || ![range.startRow, range.endRow, range.startColumn, range.endColumn].every(Number.isSafeInteger)
    || range.startRow < table.startRow || range.startColumn < table.startCol || range.endRow > table.endRow || range.endColumn > table.endCol
    || range.startRow > range.endRow || range.startColumn > range.endColumn) return
  return { ...range, columns: { index: range.startColumn, count: range.endColumn - range.startColumn + 1 },
    rows: { index: range.startRow, count: range.endRow - range.startRow + 1 } }
}


/** Workbench context invocations must identify the same session that produced the menu. */
export function sheetTableSettingsTarget(params: unknown, owner: { unitId: string; sheetId: string; userId: string; revision: number; history: number }) {
  if (!params || typeof params !== 'object' || Array.isArray(params)) return
  const target = params as Record<string, unknown>
  if (target.unitId !== owner.unitId || (target.sheetId ?? target.subUnitId) !== owner.sheetId
    || target.subUnitId !== undefined && target.subUnitId !== owner.sheetId || !owner.unitId || !owner.sheetId
    || target.expectedUserId !== owner.userId || target.expectedRevision !== owner.revision
    || target.expectedHistoryGeneration !== owner.history || typeof target.tableId !== 'string' || !target.tableId.trim()) return
  return target.tableId
}
