import type { SheetCellThread } from '../../domain/sheet-cell-threads.ts'
import { canEditSheetThreadMessage } from './sheet-cell-thread-edit.ts'

export interface SheetThreadRow { sheetId: string; sheetName: string; key: string; thread: SheetCellThread }
export type SheetThreadStatus = 'all' | 'unsolved' | 'resolved' | 'concern_me'
export type SheetThreadScope = 'all' | 'current'

/** Accept only the rows the host has already authorized. Preserve sheet/row/column order. */
export function sheetThreadPanelRows(rows: readonly SheetThreadRow[], scope: SheetThreadScope, status: SheetThreadStatus,
  activeSheetId: string, userId: string): SheetThreadRow[] {
  return rows.filter(({ sheetId, thread }) => {
    if (scope === 'current' && sheetId !== activeSheetId) return false
    if (status === 'resolved') return thread.resolved
    if (status === 'unsolved') return !thread.resolved
    if (status === 'concern_me' && userId) return canEditSheetThreadMessage(thread.root, userId)
      || !!thread.replies?.some(message => canEditSheetThreadMessage(message, userId))
    return true
  })
}

export function sheetThreadPanelMark(rows: readonly SheetThreadRow[], activeSheetId: string, hover?: { sheetId: string; rootId: string }, activeId?: string) {
  if (!hover || hover.sheetId !== activeSheetId || hover.rootId === activeId) return
  const thread = rows.find(row => row.sheetId === activeSheetId && row.thread.root.id === hover.rootId)?.thread
  if (!thread || thread.resolved) return
  return { row: thread.row, column: thread.col }
}
