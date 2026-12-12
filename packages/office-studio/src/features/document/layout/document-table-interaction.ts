import { sameDocumentBlockHost } from '../model/document-block-host'
import type { DocumentModel } from '../../../domain/model'
import { findDocumentBlock, tableForBlock, type DocumentSelection, type DocumentTableViewSelection } from '../model/document-model'
import { documentTableGrid, documentTableWholeRange, type DocumentTableCellRange } from '../model/document-table-grid'
import { createDocumentTableViewSelection } from '../model/document-table-selection'
import type { DocumentLayout, LayoutCell, LayoutRect, LayoutTableFragment, LayoutTableRowMetric } from './document-layout-types'
import { intersectTableRect } from './document-table-measurement'
import { documentPageAtPoint } from './document-viewport'

export interface DocumentTableHit { cell: LayoutCell; fragment: LayoutTableFragment }
export interface DocumentTableDragPointer { clientX: number; clientY: number; pointerId: number; ctrlKey: boolean; metaKey: boolean }
export interface DocumentTableGesturePreview {
  rectangle?: LayoutRect
  guide?: { x1: number; y1: number; x2: number; y2: number }
  available: boolean
}

export const documentTableFragmentKey = (fragment: LayoutTableFragment) => `${fragment.tableId}:${fragment.page}:${fragment.column ?? 0}:${fragment.sourceStart}:${fragment.repeatedHeader ? 1 : 0}:${fragment.y}`
export function documentTableVisibleRect(rectangle: LayoutRect & { clip?: LayoutRect }): LayoutRect {
  return rectangle.clip ? intersectTableRect(rectangle, rectangle.clip) : rectangle
}
const contains = (rectangle: LayoutRect, x: number, y: number) => rectangle.width > 0 && rectangle.height > 0
  && x >= rectangle.x && x < rectangle.x + rectangle.width && y >= rectangle.y && y < rectangle.y + rectangle.height

/** Choose the deepest visible owner, retaining logical coordinates and physical-page affinity. */
/** A projected table may use canvas space on either side of the paper.
 * Pagination, parity pages and ordinary document content retain their bounds. */
export function documentTablePageBounds(page: LayoutRect, item: LayoutRect): LayoutRect {
  const window = (item as LayoutTableFragment).tableViewportBounds
  return window ? { x: window.x, width: window.width, y: page.y, height: page.height } : page
}

export function hitTestDocumentTable(layout: DocumentLayout, x: number, y: number, tableId?: string): DocumentTableHit | undefined {
  const page = documentPageAtPoint(layout.pages, x, y)
  const pageCells = page ? layout.pageContent[page.index]?.cells ?? layout.cells : layout.cells
  // Desktop body hits use reverse skeleton order. Parent tables are published
  // before their nested tables. A smaller unrelated cell has no priority.
  const tables = layout.tableFragments ?? []
  for (let index = tables.length - 1; index >= 0; index--) {
    const fragment = tables[index]!
    if (tableId && tableId !== fragment.tableId || page && page.index !== fragment.page
      || !contains(documentTableVisibleRect(fragment), x, y)) continue
    const cell = pageCells.find(candidate => candidate.tableId === fragment.tableId && candidate.cellId
      && candidate.page === fragment.page && (candidate.depth ?? 0) === fragment.depth
      && !!candidate.repeatedHeader === fragment.repeatedHeader && candidate.column === fragment.column
      && candidate.sectionId === fragment.sectionId && candidate.sectionFragment === fragment.sectionFragment
      && sameDocumentBlockHost(candidate.host, fragment.host) && contains(documentTableVisibleRect(candidate), x, y))
    if (cell) return { cell, fragment }
  }
}

export function documentTableFragmentColumns(fragment: LayoutTableFragment): Array<{ column: number; start: number; end: number; width: number }> {
  let x = fragment.x
  return fragment.columnWidths.map((width, column) => { const start = x; x += width; return { column, start, end: x, width } })
}

export function documentTableFragmentRows(fragment: LayoutTableFragment): Array<LayoutTableRowMetric & { visibleTop: number; visibleBottom: number; ownsBottom: boolean }> {
  const clip = documentTableVisibleRect(fragment)
  return fragment.rows.filter(row => row.y < clip.y + clip.height && row.y + row.height > clip.y).map(row => ({ ...row,
    visibleTop: Math.max(row.y, clip.y), visibleBottom: Math.min(row.y + row.height, clip.y + clip.height),
    ownsBottom: row.y + row.height <= clip.y + clip.height + 1e-6 }))
}

export function documentTableLogicalHit(fragment: LayoutTableFragment, x: number, y: number): { row: number; column: number } | undefined {
  const clip = documentTableVisibleRect(fragment)
  if (!contains(clip, x, y)) return undefined
  const row = documentTableFragmentRows(fragment).find(row => y >= row.visibleTop && y < row.visibleBottom)
  const column = documentTableFragmentColumns(fragment).find(column => x >= column.start && x < column.end)
  return row && column ? { row: row.row, column: column.column } : undefined
}

export function documentTableHeaderHit(fragments: readonly LayoutTableFragment[], axis: 'row' | 'column', x: number, y: number): { index: number; fragment: LayoutTableFragment } | undefined {
  let result: { index: number; fragment: LayoutTableFragment } | undefined, distance = Infinity
  for (const fragment of fragments) {
    const rect = documentTableVisibleRect(fragment)
    if (rect.width <= 0 || rect.height <= 0) continue
    const row = axis === 'row'
    if (row ? y < rect.y || y >= rect.y + rect.height : x < rect.x || x >= rect.x + rect.width) continue
    const edgeDistance = row ? Math.max(rect.x - x, x - rect.x - rect.width, 0) : Math.max(rect.y - y, y - rect.y - rect.height, 0)
    if (edgeDistance >= distance) continue
    const index = row ? documentTableFragmentRows(fragment).find(item => y >= item.visibleTop && y < item.visibleBottom)?.row
      : documentTableFragmentColumns(fragment).find(item => x >= item.start && x < item.end)?.column
    if (index !== undefined) { result = { index, fragment }; distance = edgeDistance }
  }
  return result
}

export function documentTableHeaderCanReorder(view: DocumentTableViewSelection | undefined, tableId: string, axis: 'row' | 'column', index: number): boolean {
  if (view?.tableId !== tableId || view.kind !== axis) return false
  const { range } = view
  return axis === 'row' ? range.startRow === index && range.endRow === index : range.startColumn === index && range.endColumn === index
}

export function documentTableHeaderDragStarted(start: Pick<LayoutRect, 'x' | 'y'>, point: Pick<LayoutRect, 'x' | 'y'>): boolean {
  return Math.hypot(point.x - start.x, point.y - start.y) >= 4
}

export function documentTableFragmentOwnsLastRow(fragment: LayoutTableFragment, row: ReturnType<typeof documentTableFragmentRows>[number], rowCount: number): boolean {
  return !fragment.repeatedHeader && !fragment.continuedAfter && row.ownsBottom && row.row === rowCount - 1
}

/** The toolbar belongs to the visible portion of the structural selection on
 * its physical page. Text input has no structural toolbar anchor. */
export function documentTableFloatingAnchor(fragments: readonly LayoutTableFragment[], view: DocumentTableViewSelection | undefined,
  viewport: LayoutRect): LayoutRect | undefined {
  if (!view) return undefined
  const { range } = view
  for (const fragment of fragments) {
    if (fragment.tableId !== view.tableId || view.pageAffinity !== undefined && fragment.page !== view.pageAffinity) continue
    const table = documentTableVisibleRect(fragment), columns = documentTableFragmentColumns(fragment)
    const left = columns[range.startColumn], right = columns[range.endColumn]
    const rows = documentTableFragmentRows(fragment).filter(row => row.row >= range.startRow && row.row <= range.endRow)
    const first = rows[0], last = rows.at(-1)
    if (!left || !right || !first || !last) continue
    const selection = intersectTableRect({ x: left.start, width: right.end - left.start, y: first.visibleTop, height: last.visibleBottom - first.visibleTop },
      intersectTableRect(table, viewport))
    if (selection.width <= 0 || selection.height <= 0) continue
    return view.kind === 'cell' || view.kind === 'range' ? selection : { ...selection, y: table.y, height: 0 }
  }
}

/** Table anchor shifted by the 20 px table gap and the RectPopup offset. */
export function documentTableFloatingPopupAnchor(anchor: LayoutRect): LayoutRect {
  return { ...anchor, y: anchor.y - 28, height: anchor.height + 16 }
}

/** Push the measured popup inside the 8 px viewport inset. */
export function documentTableFloatingPosition(anchor: LayoutRect, popup: Pick<LayoutRect, 'width' | 'height'>,
  viewport: Pick<LayoutRect, 'width' | 'height'>): { left: number; top: number } {
  return { left: Math.max(8, Math.min(anchor.x + (anchor.width - popup.width) / 2, viewport.width - popup.width - 8)),
    top: Math.max(8, Math.min(documentTableFloatingPopupAnchor(anchor).y - popup.height, viewport.height - popup.height - 8)) }
}

export const DOCUMENT_TABLE_CORNER_OFFSET = 14
export const DOCUMENT_TABLE_CORNER_SIZE = 20
export const DOCUMENT_TABLE_BLOCK_MENU_SIZE = { width: 34, height: 28 }

/** Project the top-right block popup from the physical table corner in CSS pixels. */
export function documentTableBlockMenuPosition(corner: { x: number; y: number }, viewport: Pick<LayoutRect, 'width' | 'height'>, reserveCorner: boolean) {
  const gap = 4, inset = 8
  const { width, height } = DOCUMENT_TABLE_BLOCK_MENU_SIZE
  const maxLeft = viewport.width - width - inset, maxTop = viewport.height - height - inset
  if (maxLeft < inset || maxTop < inset) return undefined
  const left = Math.max(inset, Math.min(corner.x - gap - width, maxLeft))
  const top = Math.max(inset, Math.min(corner.y - gap - height, maxTop))
  const cornerRadius = DOCUMENT_TABLE_CORNER_SIZE / 2
  const cornerLeft = corner.x - DOCUMENT_TABLE_CORNER_OFFSET - cornerRadius
  const cornerTop = corner.y - DOCUMENT_TABLE_CORNER_OFFSET - cornerRadius
  const cornerRight = cornerLeft + DOCUMENT_TABLE_CORNER_SIZE, cornerBottom = cornerTop + DOCUMENT_TABLE_CORNER_SIZE
  if (!reserveCorner || left >= cornerRight || left + width <= cornerLeft || top >= cornerBottom || top + height <= cornerTop) return { left, top }

  // Keep the existing whole-table selection button available near the clipped edge.
  const above = cornerTop - gap - height, before = cornerLeft - gap - width
  const after = cornerRight + gap, below = cornerBottom + gap
  if (above >= inset) return { left, top: above }
  if (before >= inset) return { left: before, top }
  if (after <= maxLeft) return { left: after, top }
  if (below <= maxTop) return { left, top: below }
  return undefined
}

export function documentTableSelectionAtHit(model: DocumentModel, hit: DocumentTableHit, fallback: DocumentSelection): DocumentSelection {
  const row = hit.cell.row!, column = hit.cell.columnIndex!
  return createDocumentTableViewSelection(model, hit.fragment.tableId, { startRow: row, endRow: row + (hit.cell.rowSpan ?? 1) - 1,
    startColumn: column, endColumn: column + (hit.cell.colSpan ?? 1) - 1 }, 'cell', hit.fragment.page, fallback)
}

/** Prefer the actual logical focus cell, then the selected cells on its derived page. */
export function documentTableSelectionFocusCell(layout: DocumentLayout, selection: DocumentSelection,
  focus?: { row: number; column: number }, active?: LayoutTableFragment): LayoutCell | undefined {
  const view = selection.tableSelection
  if (!view) return undefined
  const row = focus?.row ?? view.range.endRow, column = focus?.column ?? view.range.endColumn
  const cells = layout.cells.filter(cell => cell.tableId === view.tableId && cell.row !== undefined && cell.columnIndex !== undefined
    && (!active || cell.page === active.page && cell.column === active.column && cell.sectionId === active.sectionId
      && cell.sectionFragment === active.sectionFragment && (cell.depth ?? 0) === active.depth)
    && cell.row <= view.range.endRow && cell.row + (cell.rowSpan ?? 1) > view.range.startRow
    && cell.columnIndex <= view.range.endColumn && cell.columnIndex + (cell.colSpan ?? 1) > view.range.startColumn
    && documentTableVisibleRect(cell).height > 0 && documentTableVisibleRect(cell).width > 0)
  const focused = cells.filter(cell => cell.row! <= row && cell.row! + (cell.rowSpan ?? 1) > row
    && cell.columnIndex! <= column && cell.columnIndex! + (cell.colSpan ?? 1) > column)
  const candidates = focused.length ? focused : cells
  return candidates.find(cell => cell.page === view.pageAffinity) ?? candidates[0]
}

export function documentTableAxisSelection(model: DocumentModel, tableId: string, kind: DocumentTableViewSelection['kind'],
  index: number | undefined, page: number, fallback: DocumentSelection, extend = false): DocumentSelection {
  const block = findDocumentBlock(model, tableId), table = block && tableForBlock(block)
  if (!table) throw new RangeError('表格已不存在')
  const grid = documentTableGrid(table), range = documentTableWholeRange(grid)
  if (kind === 'row' && index !== undefined) range.startRow = range.endRow = index
  if (kind === 'column' && index !== undefined) range.startColumn = range.endColumn = index
  const previous = fallback.tableSelection
  if (extend && previous?.tableId === tableId && previous.kind === kind) {
    range.startRow = Math.min(range.startRow, previous.range.startRow); range.endRow = Math.max(range.endRow, previous.range.endRow)
    range.startColumn = Math.min(range.startColumn, previous.range.startColumn); range.endColumn = Math.max(range.endColumn, previous.range.endColumn)
  }
  return createDocumentTableViewSelection(model, tableId, range, kind, page, fallback)
}

export function documentTableHeaderContextSelection(model: DocumentModel, tableId: string, axis: 'row' | 'column',
  index: number, page: number, current: DocumentSelection): DocumentSelection {
  const view = current.tableSelection
  if (view?.tableId === tableId && (view.kind === axis || view.kind === 'table')) {
    const { startRow, endRow, startColumn, endColumn } = view.range
    if (axis === 'row' ? index >= startRow && index <= endRow : index >= startColumn && index <= endColumn) return current
  }
  return documentTableAxisSelection(model, tableId, axis, index, page, current)
}

export function documentTableRangeBetweenHits(model: DocumentModel, anchor: DocumentTableHit, focus: DocumentTableHit, fallback: DocumentSelection): DocumentSelection | undefined {
  if (anchor.fragment.tableId !== focus.fragment.tableId) return undefined
  const range: DocumentTableCellRange = { startRow: Math.min(anchor.cell.row!, focus.cell.row!),
    endRow: Math.max(anchor.cell.row! + (anchor.cell.rowSpan ?? 1) - 1, focus.cell.row! + (focus.cell.rowSpan ?? 1) - 1),
    startColumn: Math.min(anchor.cell.columnIndex!, focus.cell.columnIndex!),
    endColumn: Math.max(anchor.cell.columnIndex! + (anchor.cell.colSpan ?? 1) - 1, focus.cell.columnIndex! + (focus.cell.colSpan ?? 1) - 1) }
  return createDocumentTableViewSelection(model, anchor.fragment.tableId, range, 'range', focus.fragment.page, fallback)
}
