import type { DocumentModel } from '../../../domain/model'
import { documentBlockHostId } from '../model/document-block-host'
import { findDocumentBlock, tableForBlock, type DocumentSelection, type DocumentTableViewSelection } from '../model/document-model'
import { documentTableGrid, type DocumentTableCellRange } from '../model/document-table-grid'
import { createDocumentTableViewSelection, resolveDocumentTableViewSelection } from '../model/document-table-selection'
import type { LayoutRect, LayoutTableFragment, LayoutTableRowMetric } from './document-layout-types'
import { documentTableFragmentRows, documentTableVisibleRect } from './document-table-interaction'

/** The same logical table may occupy several columns on one physical page.
 * Keep this location in the viewport only, outside selection/history DTOs. */
export function documentTableTouchKey(fragment: LayoutTableFragment): string {
  return JSON.stringify([fragment.tableId, fragment.page, fragment.sectionId, fragment.sectionFragment,
    fragment.column, fragment.depth, fragment.host && documentBlockHostId(fragment.host)])
}

/** appendSlice emits a separate header strip. The mobile table controller
 * sees it and the following body as one skeleton with original row indices. */
export function documentTableTouchSlice(fragments: readonly LayoutTableFragment[], key: string): LayoutTableFragment | undefined {
  const strips = fragments.filter(fragment => documentTableTouchKey(fragment) === key)
    .sort((a, b) => a.y - b.y)
  const first = strips[0], last = strips.at(-1)
  if (!first || !last) return
  const top = documentTableVisibleRect(first), rows: LayoutTableRowMetric[] = []
  let bottom = top.y
  for (const strip of strips) {
    const clip = documentTableVisibleRect(strip)
    if (Math.abs(strip.x - first.x) > 1e-6 || Math.abs(strip.width - first.width) > 1e-6
      || clip.height <= 0 || clip.width <= 0 || Math.abs(clip.y - bottom) > 1e-6
      || Math.abs(clip.x - top.x) > 1e-6 || Math.abs(clip.width - top.width) > 1e-6) return
    bottom = clip.y + clip.height
    for (const { row, id, visibleTop, visibleBottom } of documentTableFragmentRows(strip)) {
      if (visibleBottom - visibleTop <= 1e-6) continue
      const previous = rows.at(-1)
      if (previous?.row === row) previous.height = visibleBottom - previous.y
      else rows.push({ row, id, y: visibleTop, height: visibleBottom - visibleTop })
    }
  }
  if (!rows.length) return
  return { ...last, gridInsetTop: first.gridInsetTop, rows, y: top.y, height: bottom - top.y, clip: { ...top, height: bottom - top.y } }
}


/** One entry per physical skeleton, including any adjacent repeat strip.
 * The ordinal plays the role of the release tableSliceId across reflow. */
export function documentTableTouchKeys(fragments: readonly LayoutTableFragment[], tableId: string): string[] {
  return [...new Set(fragments.filter(fragment => fragment.tableId === tableId).map(documentTableTouchKey))]
}

/** Rebind by source slice, then last pointer, then first available slice.
 * Endpoint visibility is a separate drawing decision. A merged selection
 * spanning pages must never silently change its logical range. */
export function documentTableRebindTouch(fragments: readonly LayoutTableFragment[], tableId: string,
  ordinal: number, point?: Pick<LayoutRect, 'x' | 'y'>, scale = 1): LayoutTableFragment | undefined {
  const keys = documentTableTouchKeys(fragments, tableId)
  const preferred = keys[ordinal]
  if (preferred) return documentTableTouchSlice(fragments, preferred)
  if (point && scale > 0) {
    for (const strip of fragments) {
      if (strip.tableId !== tableId) continue
      const rect = documentTableVisibleRect(strip)
      if (point.x >= rect.x - 16 / scale && point.x <= rect.x + rect.width + 6 / scale
        && point.y >= rect.y - 22 / scale && point.y <= rect.y + rect.height)
        return documentTableTouchSlice(fragments, documentTableTouchKey(strip))
    }
  }
  return keys[0] ? documentTableTouchSlice(fragments, keys[0]) : undefined
}

/** Mobile selection rectangles need two physical endpoints on this skeleton.
 * Desktop, API and print layouts retain their original fragments. */
export function documentTableDisplayFragments(fragments: LayoutTableFragment[], key?: string, view?: DocumentTableViewSelection) {
  if (!key) return fragments
  const active = documentTableTouchSlice(fragments, key)
  if (!active || !view || active.tableId !== view.tableId || view.pageAffinity !== undefined && view.pageAffinity !== active.page) return []
  const { startRow, endRow } = view.range
  return active.rows.some(item => item.row === startRow) && active.rows.some(item => item.row === endRow) ? [active] : []
}

/** docs-table normalizes a proposed Table or Range after merge expansion.
 * Explicit Cell gestures use documentTableSelectionAtHit separately. */
export function documentTableTouchView(model: DocumentModel, fragment: LayoutTableFragment,
  range: DocumentTableCellRange): DocumentTableViewSelection | undefined {
  const block = findDocumentBlock(model, fragment.tableId), table = block && tableForBlock(block)
  if (!table) return
  const grid = documentTableGrid(table)
  if (range.endRow >= grid.rowCount || range.endColumn >= grid.columnCount) return
  const view = resolveDocumentTableViewSelection(model, { tableId: fragment.tableId, range, kind: 'range', pageAffinity: fragment.page })
  const { startRow, endRow, startColumn, endColumn } = view.range
  const whole = startRow === 0 && endRow === grid.rowCount - 1 && startColumn === 0 && endColumn === grid.columnCount - 1
  const kind = whole ? 'table' : startRow === endRow && startColumn === endColumn ? 'cell' : 'range'
  return { ...view, kind }
}

export function documentTableTouchRange(model: DocumentModel, fragment: LayoutTableFragment,
  range: DocumentTableCellRange, fallback: DocumentSelection): DocumentSelection | undefined {
  const view = documentTableTouchView(model, fragment, range)
  return view && createDocumentTableViewSelection(model, view.tableId, view.range, view.kind, view.pageAffinity, fallback)
}

export function documentTableSliceView(model: DocumentModel, active: LayoutTableFragment): DocumentTableViewSelection | undefined {
  const first = active.rows[0], last = active.rows.at(-1)
  if (!first || !last || !active.columnWidths.length) return
  return documentTableTouchView(model, active, { startRow: first.row, endRow: last.row,
    startColumn: 0, endColumn: active.columnWidths.length - 1 })
}

export function documentTableTouchSelection(model: DocumentModel, fragments: readonly LayoutTableFragment[],
  key: string, fallback: DocumentSelection): DocumentSelection | undefined {
  const active = documentTableTouchSlice(fragments, key)
  return active && documentTableSliceSelection(model, active, fallback)
}

/** The desktop corner and first mobile tap propose the same source range.
 * Row and column headers use their own whole-axis selection path. */
export function documentTableSliceSelection(model: DocumentModel, active: LayoutTableFragment,
  fallback: DocumentSelection): DocumentSelection | undefined {
  const first = active.rows[0], last = active.rows.at(-1)
  if (!first || !last || !active.columnWidths.length) return
  return documentTableTouchRange(model, active, { startRow: first.row, endRow: last.row,
    startColumn: 0, endColumn: active.columnWidths.length - 1 }, fallback)
}
