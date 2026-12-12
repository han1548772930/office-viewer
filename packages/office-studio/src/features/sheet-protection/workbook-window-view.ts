import type { NativeWindowSheetView } from '../../domain/workbook-views.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import { parseAddress } from '../../rendering/spreadsheet/layout.ts'

/** Windows may provide just sqref. Keep the original order of disjoint areas. */
export function windowSelection(view: NativeWindowSheetView) {
  const references = view.ranges ?? (view.activeCell ? [view.activeCell] : [])
  if (!references.length) return undefined
  const ranges = []
  for (const reference of references) {
    const [start, end = start] = reference.split(':')
    const first = parseAddress(start!), last = parseAddress(end!)
    if (!first || !last || first.row > last.row || first.column > last.column) return undefined
    ranges.push({ startRow: first.row, endRow: last.row, startColumn: first.column, endColumn: last.column })
  }
  const primary = view.activeCell ? parseAddress(view.activeCell) : undefined
  if (primary && !ranges.some(range => primary.row >= range.startRow && primary.row <= range.endRow
    && primary.column >= range.startColumn && primary.column <= range.endColumn)) return undefined
  return { ranges, options: primary ? { primary } : {} }
}

/** A viewport may have fallen back to a safe selection. Never persist that fallback on a zoom-only change. */
export function changedWindowSheetView(saved: NativeWindowSheetView | undefined, initial: NativeWindowSheetView, current: NativeWindowSheetView) {
  if (initial.sheetId !== current.sheetId || saved && saved.sheetId !== current.sheetId) throw new Error('次窗口工作表身份已变化。')
  const result: NativeWindowSheetView = { ...saved, sheetId: current.sheetId }
  if (saved?.ranges) result.ranges = [...saved.ranges]
  if (current.zoomPercent !== initial.zoomPercent && current.zoomPercent !== undefined) result.zoomPercent = current.zoomPercent
  if (current.zoomToFit !== initial.zoomToFit && current.zoomToFit !== undefined) result.zoomToFit = current.zoomToFit
  if (current.activeCell !== initial.activeCell || !equivalentModelData(current.ranges, initial.ranges)) {
    if (current.activeCell) result.activeCell = current.activeCell
    else delete result.activeCell
    if (current.ranges) result.ranges = [...current.ranges]
    else delete result.ranges
  }
  return result
}
