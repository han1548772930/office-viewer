import type { DocumentModel } from '../../../domain/model'
import type { DocumentSelection, DocumentTableViewSelection } from '../model/document-model'
import { documentTableTouchKey, documentTableTouchRange } from './document-table-touch-slice'
import type { LayoutRect, LayoutTableFragment } from './document-layout-types'
import { documentTableFragmentColumns, documentTableFragmentRows, documentTablePageBounds, documentTableVisibleRect, type DocumentTableHit } from './document-table-interaction'
import { intersectTableRect } from './document-table-measurement'

// Docs host policy, independent of the desktop floating-toolbar toggle.
export const usesCompactTableTools = (width: number) => width > 0 && width <= 640
export type TableCorner = 'start' | 'end'
type Point = Pick<LayoutRect, 'x' | 'y'>
export interface TableSelectionFrame {
  bounds: LayoutRect
  handles: Array<Point & { corner: TableCorner }>
}

/** Project logical owners through the physical fragment, then clip. Clipping may
 * hide a corner, but must never move it to the edge of a scroll container. */
export function documentTableSelectionFrame(fragment: LayoutTableFragment, view: DocumentTableViewSelection,
  viewport: LayoutRect): TableSelectionFrame | undefined {
  const { startRow, endRow, startColumn, endColumn } = view.range
  if (view.tableId !== fragment.tableId || view.kind === 'range' && startRow === endRow && startColumn === endColumn) return
  const columns = documentTableFragmentColumns(fragment), left = columns[startColumn], right = columns[endColumn]
  const rows = documentTableFragmentRows(fragment).filter(row => row.row >= startRow && row.row <= endRow)
  const top = rows[0], bottom = rows.at(-1)
  if (!left || !right || !top || !bottom) return
  const bounds = intersectTableRect({ x: left.start, y: top.y, width: right.end - left.start, height: bottom.y + bottom.height - top.y },
    intersectTableRect(documentTableVisibleRect(fragment), viewport))
  if (!(bounds.width > 0 && bounds.height > 0)) return
  const handles: TableSelectionFrame['handles'] = []
  if (view.pageAffinity === undefined || view.pageAffinity === fragment.page) {
    if (top.row === startRow && left.start >= bounds.x && top.y >= bounds.y)
      handles.push({ corner: 'start', x: left.start, y: top.y })
    if (bottom.row === endRow && right.end <= bounds.x + bounds.width + 1e-6 && bottom.y + bottom.height <= bounds.y + bounds.height + 1e-6)
      handles.push({ corner: 'end', x: right.end, y: bottom.y + bottom.height })
  }
  return { bounds, handles }
}

/** 1.6.3 docs-table-ui hc/gc. Hit radius is measured in viewport CSS pixels. */
export function documentTableCornerAt(fragments: readonly LayoutTableFragment[], view: DocumentTableViewSelection,
  viewport: LayoutRect, point: Point, scale: number, pages?: readonly (LayoutRect & { isParityBlank?: boolean })[]): TableCorner | undefined {
  if (!Number.isFinite(scale) || scale <= 0) return
  let best: TableCorner | undefined, distance = 22
  for (const fragment of fragments) {
    if (fragment.tableId !== view.tableId || view.pageAffinity !== undefined && fragment.page !== view.pageAffinity) continue
    const page = pages?.[fragment.page]
    if (pages && !page) continue
    // Capture uses the original endpoints, even when scrolling has just hidden
    // the painted handle. Never promote the clipped edge to a new endpoint.
    const { startRow, endRow, startColumn, endColumn } = view.range
    const first = fragment.rows.find(row => row.row === startRow)
    const last = fragment.rows.find(row => row.row === endRow)
    const columns = documentTableFragmentColumns(fragment)
    const left = columns[startColumn], right = columns[endColumn]
    if (!first || !last || !left || !right) continue
    const visible = page ? intersectTableRect(viewport, documentTablePageBounds(page, fragment)) : viewport
    if (visible.width <= 0 || visible.height <= 0 || point.x < visible.x || point.x > visible.x + visible.width
      || point.y < visible.y || point.y > visible.y + visible.height) continue
    const handles = [{ corner: 'start', x: left.start, y: first.y },
      { corner: 'end', x: right.end, y: last.y + last.height }] as const
    for (const handle of handles) {
      if (page && (page.isParityBlank || handle.y < page.y || handle.y > page.y + page.height
        || !fragment.tableViewportBounds && (handle.x < page.x || handle.x > page.x + page.width))) continue
      const delta = Math.hypot(point.x - handle.x, point.y - handle.y) * scale
      if (delta < distance || delta === distance && (!best || handle.corner === 'start')) {
        best = handle.corner
        distance = delta
      }
    }
  }
  return best
}

export function documentTableCornerSelection(model: DocumentModel, initial: DocumentSelection, corner: TableCorner,
  hit: DocumentTableHit, key?: string): DocumentSelection | undefined {
  const range = initial.tableSelection && documentTableCornerRange(initial.tableSelection, corner, hit, key)
  return range && documentTableTouchRange(model, hit.fragment, range, initial)
}

export function documentTableCornerRange(view: DocumentTableViewSelection, corner: TableCorner, hit: DocumentTableHit, key?: string) {
  if (!view || view.tableId !== hit.fragment.tableId || view.pageAffinity !== undefined && view.pageAffinity !== hit.fragment.page
    || key !== undefined && key !== documentTableTouchKey(hit.fragment)) return
  const row = corner === 'start' ? view.range.endRow : view.range.startRow
  const column = corner === 'start' ? view.range.endColumn : view.range.startColumn
  const { row: targetRow, columnIndex: targetColumn } = hit.cell
  if (targetRow === undefined || targetColumn === undefined) return
  // Keep the opposite endpoint fixed even after crossing it. The canonical
  // selection constructor expands this rectangle over merged cells.
  return {
    startRow: Math.min(row, targetRow), endRow: Math.max(row, targetRow),
    startColumn: Math.min(column, targetColumn), endColumn: Math.max(column, targetColumn),
  }
}

export interface TableCellTap { tableId: string; cellId: string; row?: number; column?: number; time: number }
export function documentTableTapAction(focused: string | undefined, last: TableCellTap | undefined, tap: TableCellTap) {
  if (focused !== tap.tableId) return 'table'
  const sameOwner = last && tap.row !== undefined && tap.column !== undefined && last.row !== undefined && last.column !== undefined
    ? last.row === tap.row && last.column === tap.column : last?.cellId === tap.cellId
  if (last?.tableId === tap.tableId && sameOwner && tap.time >= last.time && tap.time - last.time <= 450) return 'edit'
  return 'cell'
}

/** Fixed docs-ui mobile selection controller. The host scroll element already
 * uses scaled CSS pixels. Only pointer projection goes through document zoom. */
export function documentTablePan(start: Point, startTime: number, traditional: boolean) {
  let previous = start, time = startTime, moved = false, dx = 0, dy = 0
  const samples: Point[] = []
  return {
    get moved() { return moved },
    move(point: Point, now: number) {
      if (!moved && Math.hypot(point.x - start.x, point.y - start.y) < 12) return
      moved = true
      const x = traditional ? previous.x - point.x : 0, y = previous.y - point.y
      const elapsed = now - time
      previous = point
      time = now
      if (elapsed > 0) {
        dx += Math.abs(x)
        dy += Math.abs(y)
        samples.push({ x: x * 16 / elapsed, y: y * 16 / elapsed })
        if (samples.length > 5) samples.shift()
      }
      return { x, y }
    },
    velocity(now: number): Point | undefined {
      if (!samples.length) return
      let x = 0, y = 0, total = 0
      for (const [i, sample] of samples.entries()) {
        const weight = (i + 1) ** 2
        x += sample.x * weight
        y += sample.y * weight
        total += weight
      }
      x /= total
      y /= total
      const speed = Math.hypot(x, y), distance = Math.hypot(dx, dy), duration = now - startTime
      let gain = 0.025 * (1 + Math.min(1, speed / 5))
      if (duration < 240 && distance > 30) {
        gain = 0.05 + 0.21 * (duration > 0 ? Math.min(1, distance / duration / 2) : 0)
        if (duration < 150 && speed > 3) gain *= 1.3
      }
      const main = Math.max(-12, Math.min(12, (dx > dy ? x : y) * gain))
      if (Math.abs(main) <= 0.44) return
      return dx > dy ? { x: main, y: 0 } : { x: 0, y: main }
    },
  }
}

export function documentTableInertiaStep(velocity: Point, elapsed: number) {
  const decay = 0.992 ** elapsed, integral = (decay - 1) / Math.log(0.992)
  const x = velocity.x * decay, y = velocity.y * decay
  return { x: x * integral, y: y * integral, next: Math.hypot(x, y) > 0.22 ? { x, y } : undefined }
}
