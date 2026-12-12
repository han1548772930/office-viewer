import type { DocumentModel } from '../../../domain/model'
import { documentBlockHostId } from '../model/document-block-host'
import { findDocumentBlock, tableForBlock, type DocumentSelection, type DocumentTableViewSelection } from '../model/document-model'
import { documentTableGrid, type DocumentTableCellRange } from '../model/document-table-grid'
import { createDocumentTableViewSelection } from '../model/document-table-selection'
import type { LayoutTableFragment, LayoutTableRowMetric } from './document-layout-types'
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
  return { ...last, rows, y: top.y, height: bottom - top.y, clip: { ...top, height: bottom - top.y } }
}


/** Recover a mobile slice after pagination, zoom or column reflow changed
 * physical coordinates. The published table range stays logical, while this
 * key is rebuilt from the current visible rows. */
export function documentTableTouchKeyForView(fragments: readonly LayoutTableFragment[], view: DocumentTableViewSelection,
  preferred?: string): string | undefined {
  const candidates = [...new Set(fragments.filter(fragment => fragment.tableId === view.tableId
    && (view.pageAffinity === undefined || fragment.page === view.pageAffinity)).map(documentTableTouchKey))]
  if (preferred && candidates.includes(preferred)) {
    const current = documentTableTouchSlice(fragments, preferred)
    if (current?.rows.some(row => row.row === view.range.startRow) && current.rows.some(row => row.row === view.range.endRow)) return preferred
  }
  return candidates.find(key => {
    const active = documentTableTouchSlice(fragments, key)
    return active?.rows.some(row => row.row === view.range.startRow) && active.rows.some(row => row.row === view.range.endRow)
  })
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
export function documentTableTouchRange(model: DocumentModel, fragment: LayoutTableFragment,
  range: DocumentTableCellRange, fallback: DocumentSelection): DocumentSelection | undefined {
  const block = findDocumentBlock(model, fragment.tableId), table = block && tableForBlock(block)
  if (!table) return
  const grid = documentTableGrid(table)
  if (range.endRow >= grid.rowCount || range.endColumn >= grid.columnCount) return
  const selection = createDocumentTableViewSelection(model, fragment.tableId, range, 'range', fragment.page, fallback)
  const view = selection.tableSelection!
  const { startRow, endRow, startColumn, endColumn } = view.range
  const whole = startRow === 0 && endRow === grid.rowCount - 1 && startColumn === 0 && endColumn === grid.columnCount - 1
  const kind = whole ? 'table' : startRow === endRow && startColumn === endColumn ? 'cell' : 'range'
  return { ...selection, tableSelection: { ...view, kind } }
}

export function documentTableTouchSelection(model: DocumentModel, fragments: readonly LayoutTableFragment[],
  key: string, fallback: DocumentSelection): DocumentSelection | undefined {
  const active = documentTableTouchSlice(fragments, key)
  const first = active?.rows[0], last = active?.rows.at(-1)
  if (!active || !first || !last || !active.columnWidths.length) return
  return documentTableTouchRange(model, active, { startRow: first.row, endRow: last.row,
    startColumn: 0, endColumn: active.columnWidths.length - 1 }, fallback)
}
