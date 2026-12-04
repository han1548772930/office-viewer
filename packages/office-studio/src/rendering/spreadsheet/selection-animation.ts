import type { GridRange, GridViewport, SpreadsheetGeometry } from './layout.ts'
import type { RenderRect } from '../contracts.ts'

export const SHEET_SELECTION_MOVE_DURATION = 120
export const SHEET_COPY_DASH_PERIOD = 8
export const SHEET_COPY_DASH_STEP = .6
export const SHEET_CARET_BLINK_ON = 500
export const SHEET_CARET_BLINK_OFF = 500
export interface SheetSelectionMotion { from: GridRange; to: GridRange; startedAt: number }
export function sheetSelectionMotionProgress(motion: SheetSelectionMotion, now: number): number {
  const progress = Math.max(0, Math.min(1, (now - motion.startedAt) / SHEET_SELECTION_MOVE_DURATION))
  return 1 - (1 - progress) ** 3
}
export function sheetSelectionMotionRects(geometry: SpreadsheetGeometry, viewport: GridViewport, motion: SheetSelectionMotion,
  now: number): { from: RenderRect; to: RenderRect; progress: number } {
  const bounds = (range: GridRange) => {
    const first = geometry.cellRect(range.startRow, range.startColumn, viewport, false)
    const last = geometry.cellRect(range.endRow, range.endColumn, viewport, false)
    return { x: first.x, y: first.y, width: last.x + last.width - first.x, height: last.y + last.height - first.y }
  }
  return { from: bounds(motion.from), to: bounds(motion.to), progress: sheetSelectionMotionProgress(motion, now) }
}
export function nextSheetCopyDashOffset(current: number): number { return current + SHEET_COPY_DASH_STEP > 160 ? 0 : current + SHEET_COPY_DASH_STEP }
export function canAnimateSheetSelection(geometry: SpreadsheetGeometry, ranges: readonly GridRange[], primary: { row: number; column: number } | undefined,
  target: GridRange, event: Pick<MouseEvent, 'button' | 'ctrlKey' | 'metaKey' | 'shiftKey' | 'altKey'>, reducedMotion: boolean): boolean {
  if (reducedMotion || ranges.length !== 1 || !primary || event.button !== 0 || event.ctrlKey || event.metaKey || event.shiftKey || event.altKey) return false
  const source = geometry.expandMergedRange(ranges[0]!), owner = geometry.expandMergedRange({ startRow: primary.row, endRow: primary.row,
    startColumn: primary.column, endColumn: primary.column })
  return (source.rangeType ?? 0) === 0 && source.startRow === owner.startRow && source.endRow === owner.endRow
    && source.startColumn === owner.startColumn && source.endColumn === owner.endColumn
    && (source.startRow < geometry.frozenRows) === (target.startRow < geometry.frozenRows)
    && (source.startColumn < geometry.frozenColumns) === (target.startColumn < geometry.frozenColumns)
}
