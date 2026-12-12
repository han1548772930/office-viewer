import type { SheetCellThread } from '../../domain/sheet-cell-threads.ts'
import { canEditSheetThreadMessage } from './sheet-cell-thread-edit.ts'

export interface SheetThreadRow { sheetId: string; sheetName: string; key: string; thread: SheetCellThread }
export interface SheetThreadTarget { sheetId: string; rootId: string }

export function sheetThreadTargetRow(rows: readonly SheetThreadRow[], target?: SheetThreadTarget) {
  return target && rows.find(row => row.sheetId === target.sheetId && row.thread.root.id === target.rootId && !row.thread.resolved)
}

export type SheetThreadStatus = 'all' | 'unsolved' | 'resolved' | 'concern_me'
export type SheetThreadScope = 'all' | 'current'

/** Accept only the rows the host has already authorized. Keep sheet/row/column order within each status. */
export function sheetThreadPanelRows(rows: readonly SheetThreadRow[], scope: SheetThreadScope, status: SheetThreadStatus,
  activeSheetId: string, userId: string): SheetThreadRow[] {
  const filtered = rows.filter(({ sheetId, thread }) => {
    if (scope === 'current' && sheetId !== activeSheetId) return false
    if (status === 'resolved') return thread.resolved
    if (status === 'unsolved') return !thread.resolved
    if (status === 'concern_me' && userId) return canEditSheetThreadMessage(thread.root, userId)
      || !!thread.replies?.some(message => canEditSheetThreadMessage(message, userId))
    return true
  })
  if (status === 'resolved' || status === 'unsolved') return filtered
  const firstSolved = filtered.findIndex(row => row.thread.resolved)
  if (firstSolved < 0 || !filtered.slice(firstSolved).some(row => !row.thread.resolved)) return filtered
  return [...filtered.filter(row => !row.thread.resolved), ...filtered.filter(row => row.thread.resolved)]
}

export function sheetThreadPanelMark(rows: readonly SheetThreadRow[], activeSheetId: string, hover?: SheetThreadTarget, activeId?: string) {
  if (!hover || hover.sheetId !== activeSheetId || hover.rootId === activeId) return
  const thread = sheetThreadTargetRow(rows, hover)?.thread
  if (!thread) return
  return { row: thread.row, column: thread.col }
}
