import { sameDocumentBlockHost } from '../model/document-block-host'
import type { DocumentModel } from '../../../domain/model'
import { findDocumentBlock, tableForBlock, type DocumentSelection, type DocumentTableViewSelection } from '../model/document-model'
import { documentTableGrid, documentTableWholeRange, type DocumentTableCellRange } from '../model/document-table-grid'
import { createDocumentTableViewSelection, resolveDocumentTableViewSelection } from '../model/document-table-selection'
import type { DocumentLayout, LayoutCell, LayoutRect, LayoutTableFragment, LayoutTableRowMetric } from './document-layout-types'
import { intersectTableRect } from './document-table-measurement'
import { documentPageAtPoint } from './document-viewport'

export interface DocumentTableHit { cell: LayoutCell; fragment: LayoutTableFragment }
export interface DocumentTableDragPointer { clientX: number; clientY: number; pointerId: number; ctrlKey: boolean; metaKey: boolean }
export interface DocumentTableGesturePreview {
  tableMove?: boolean
  axisMove?: boolean
  resize?: 'hover' | 'active'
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
  let x = fragment.x + (fragment.gridInsetLeft ?? 0)
  return fragment.columnWidths.map((width, column) => { const start = x; x += width; return { column, start, end: x, width } })
}

export function documentTableFragmentRows(fragment: LayoutTableFragment): Array<LayoutTableRowMetric & { visibleTop: number; visibleBottom: number; ownsBottom: boolean }> {
  const clip = documentTableVisibleRect(fragment)
  const top = Math.max(clip.y, fragment.y + (fragment.gridInsetTop ?? 0))
  const bottom = Math.min(clip.y + clip.height, fragment.y + fragment.height - (fragment.gridInsetBottom ?? 0))
  return fragment.rows.filter(row => row.y < bottom - 1e-6 && row.y + row.height > top + 1e-6).map(row => ({ ...row,
    visibleTop: Math.max(row.y, top), visibleBottom: Math.min(row.y + row.height, bottom),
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
    if (row ? y < rect.y || y > rect.y + rect.height : x < rect.x || x > rect.x + rect.width) continue
    const edgeDistance = row ? Math.max(rect.x - x, x - rect.x - rect.width, 0) : Math.max(rect.y - y, y - rect.y - rect.height, 0)
    if (edgeDistance >= distance) continue
    const index = row ? documentTableFragmentRows(fragment).find(item => y >= item.visibleTop && y <= item.visibleBottom)?.row
      : documentTableFragmentColumns(fragment).find(item => x >= item.start && x <= item.end)?.column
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
/** Whole-table block actions belong to the active physical fragment even when no
 * single fragment contains every selected row. Keep range toolbar rules separate. */
export function documentTableBlockMenuFragment(fragments: readonly LayoutTableFragment[], view: DocumentTableViewSelection, viewport: LayoutRect) {
  const candidates = fragments.filter(fragment => fragment.tableId === view.tableId
    && (view.pageAffinity === undefined || fragment.page === view.pageAffinity))
  if (view.kind !== 'table') return candidates.find(fragment => !!documentTableFloatingAnchor([fragment], view, viewport))
  let repeated: LayoutTableFragment | undefined
  for (const fragment of candidates) {
    const visible = intersectTableRect(documentTableVisibleRect(fragment), viewport)
    if (visible.width <= 0 || visible.height <= 0) continue
    if (!fragment.repeatedHeader) return fragment
    repeated ??= fragment
  }
  return repeated
}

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
    if (!left || !right || !first || !last || first.row !== range.startRow || last.row !== range.endRow) continue
    const selection = intersectTableRect({ x: left.start, width: right.end - left.start, y: first.visibleTop, height: last.visibleBottom - first.visibleTop },
      intersectTableRect(table, viewport))
    if (selection.width <= 0 || selection.height <= 0) continue
    return view.kind === 'cell' || view.kind === 'range' ? selection : { ...selection, y: table.y, height: table.height }
  }
}

/** Table anchor shifted by the 20 px table gap and the RectPopup offset. */
export function documentTableFloatingPopupAnchor(anchor: LayoutRect): LayoutRect {
  return { ...anchor, y: anchor.y - 28, height: anchor.height + 36 }
}

/** Keep the table-local anchor stable during page scrolling. Canvas visibility
 * is decided after the table gap and popup offsets have been converted to CSS. */
export function documentTableCanvasPopupAnchor(fragments: readonly LayoutTableFragment[], view: DocumentTableViewSelection,
  origin: Pick<LayoutRect, 'x' | 'y'>, viewport: Pick<LayoutRect, 'width' | 'height'>, scale: number) {
  if (!Number.isFinite(scale) || scale <= 0) return
  for (const fragment of fragments) {
    const rect = documentTableFloatingAnchor([fragment], view, documentTableVisibleRect(fragment))
    if (!rect) continue
    const anchor = { x: origin.x + rect.x * scale, y: origin.y + rect.y * scale,
      width: rect.width * scale, height: rect.height * scale }
    const popup = documentTableFloatingPopupAnchor(anchor)
    if (popup.y + popup.height < 0 || popup.y > viewport.height || popup.x + popup.width < 0 || popup.x > viewport.width) continue
    return anchor
  }
}

/** Push the measured popup inside the 8 px viewport inset. */
export function documentTableFloatingPosition(anchor: LayoutRect, popup: Pick<LayoutRect, 'width' | 'height'>,
  viewport: Pick<LayoutRect, 'width' | 'height'>): { left: number; top: number } {
  const bounds = documentTableFloatingPopupAnchor(anchor), bottom = bounds.y + bounds.height
  const above = bounds.y >= viewport.height - bottom
  const top = above ? bounds.y - popup.height : bottom
  return { left: Math.max(8, Math.min(anchor.x + (anchor.width - popup.width) / 2, viewport.width - popup.width - 8)),
    top: Math.max(8, Math.min(top, viewport.height - popup.height - 8)) }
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

export function documentTableViewAtHit(hit: DocumentTableHit): DocumentTableViewSelection {
  const row = hit.cell.row!, column = hit.cell.columnIndex!
  return { tableId: hit.fragment.tableId, kind: 'cell', pageAffinity: hit.fragment.page,
    range: { startRow: row, endRow: row + (hit.cell.rowSpan ?? 1) - 1,
      startColumn: column, endColumn: column + (hit.cell.colSpan ?? 1) - 1 } }
}

export function documentTableSelectionAtHit(model: DocumentModel, hit: DocumentTableHit, fallback: DocumentSelection): DocumentSelection {
  const view = documentTableViewAtHit(hit)
  return createDocumentTableViewSelection(model, view.tableId, view.range, view.kind, view.pageAffinity, fallback)
}

/** A keyboard endpoint must own the requested grid slot. Axis selections
 * without one stay on the chosen slice, even when the range ends elsewhere. */
export function documentTableSelectionFocusCell(layout: DocumentLayout, selection: Pick<DocumentSelection, 'tableSelection'>,
  focus?: { row: number; column: number }, active?: LayoutTableFragment): LayoutCell | undefined {
  const view = selection.tableSelection
  if (!view || active && active.tableId !== view.tableId) return
  const { startRow, endRow, startColumn, endColumn } = view.range
  const row = focus?.row ?? endRow, column = focus?.column ?? endColumn
  let onPage: LayoutCell | undefined, endpoint: LayoutCell | undefined, fallback: LayoutCell | undefined
  for (const cell of layout.cells) {
    if (cell.tableId !== view.tableId || cell.row === undefined || cell.columnIndex === undefined) continue
    if (active && (cell.page !== active.page || cell.column !== active.column || cell.sectionId !== active.sectionId
      || cell.sectionFragment !== active.sectionFragment || (cell.depth ?? 0) !== active.depth
      || !sameDocumentBlockHost(active.host, cell.host))) continue
    const bottom = cell.row + (cell.rowSpan ?? 1), right = cell.columnIndex + (cell.colSpan ?? 1)
    if (cell.row > endRow || bottom <= startRow || cell.columnIndex > endColumn || right <= startColumn) continue
    const ownsEndpoint = cell.row <= row && row < bottom && cell.columnIndex <= column && column < right
    if (focus && !ownsEndpoint) continue
    const rect = documentTableVisibleRect(cell)
    if (rect.height <= 0 || rect.width <= 0) continue
    if (cell.page === view.pageAffinity) {
      if (ownsEndpoint) return cell
      if (!onPage || onPage.repeatedHeader && !cell.repeatedHeader) onPage = cell
    }
    if (ownsEndpoint && (!endpoint || endpoint.repeatedHeader && !cell.repeatedHeader)) endpoint = cell
    fallback ??= cell
  }
  return onPage ?? endpoint ?? fallback
}

/** Prefer the same physical column while moving across the repeated strip.
 * A missing target on that slice resumes the ordinary page-affinity search. */
export function documentTableKeyboardDestination(layout: DocumentLayout, selection: Pick<DocumentSelection, 'tableSelection'>,
  focus: { row: number; column: number }, active?: LayoutTableFragment) {
  const view = selection.tableSelection
  if (!view) return
  const fragments = layout.tableFragments?.filter(item => item.tableId === view.tableId)
  if (!fragments?.length) {
    const cell = active && documentTableSelectionFocusCell(layout, selection, focus, active)
      || documentTableSelectionFocusCell(layout, selection, focus)
    return cell ? { cell, fragment: undefined } : undefined
  }
  // A vertically merged owner can be present on every continuation while the
  // requested logical row is visible in just one of those fragments.
  const candidates = fragments.flatMap(fragment => {
    if (active && active.tableId === view.tableId && !sameDocumentBlockHost(active.host, fragment.host)) return []
    const row = documentTableFragmentRows(fragment).find(item => item.row === focus.row)
    if (!row) return []
    const sameColumn = active && fragment.page === active.page && fragment.column === active.column
      && fragment.sectionId === active.sectionId && fragment.sectionFragment === active.sectionFragment
      && fragment.depth === active.depth
    const rank = fragment === active ? 0 : sameColumn ? 1 : fragment.page === view.pageAffinity ? 2 : fragment.repeatedHeader ? 4 : 3
    return [{ fragment, row, rank }]
  }).sort((left, right) => left.rank - right.rank)
  for (const { fragment, row } of candidates) {
    const visible = documentTableVisibleRect(fragment)
    const cells = layout.pageContent?.[fragment.page]?.cells ?? layout.cells
    for (const cell of cells) {
      if (cell.tableId !== view.tableId || cell.row === undefined || cell.columnIndex === undefined
        || cell.page !== fragment.page || cell.column !== fragment.column || cell.sectionId !== fragment.sectionId
        || cell.sectionFragment !== fragment.sectionFragment || (cell.depth ?? 0) !== fragment.depth
        || !!cell.repeatedHeader !== !!fragment.repeatedHeader || !sameDocumentBlockHost(cell.host, fragment.host)
        || focus.row < cell.row || focus.row >= cell.row + (cell.rowSpan ?? 1)
        || focus.column < cell.columnIndex || focus.column >= cell.columnIndex + (cell.colSpan ?? 1)) continue
      const rect = documentTableVisibleRect(cell)
      if (Math.min(rect.y + rect.height, row.visibleBottom) <= Math.max(rect.y, row.visibleTop)
        || Math.min(visible.x + visible.width, rect.x + rect.width) <= Math.max(visible.x, rect.x)) continue
      return { cell, fragment }
    }
  }
}

export function documentTableAxisSelection(model: DocumentModel, tableId: string, kind: DocumentTableViewSelection['kind'],
  index: number | undefined, page: number, fallback: DocumentSelection, extend = false): DocumentSelection {
  const view = documentTableAxisView(model, tableId, kind, index, page, extend ? fallback.tableSelection : undefined)
  return createDocumentTableViewSelection(model, tableId, view.range, view.kind, page, fallback)
}

/** Structural headers work in image-only notes without creating a text address. */
export function documentTableAxisView(model: DocumentModel, tableId: string, kind: DocumentTableViewSelection['kind'],
  index: number | undefined, page: number, previous?: DocumentTableViewSelection): DocumentTableViewSelection {
  const block = findDocumentBlock(model, tableId), table = block && tableForBlock(block)
  if (!table) throw new RangeError('表格已不存在')
  const grid = documentTableGrid(table), range = documentTableWholeRange(grid)
  if (kind === 'row' && index !== undefined) range.startRow = range.endRow = index
  if (kind === 'column' && index !== undefined) range.startColumn = range.endColumn = index
  if (previous?.tableId === tableId && previous.kind === kind) {
    range.startRow = Math.min(range.startRow, previous.range.startRow); range.endRow = Math.max(range.endRow, previous.range.endRow)
    range.startColumn = Math.min(range.startColumn, previous.range.startColumn); range.endColumn = Math.max(range.endColumn, previous.range.endColumn)
  }
  return resolveDocumentTableViewSelection(model, { tableId, range, kind, pageAffinity: page })
}

/** A context click over a selected cell keeps the structural selection even
 * if the exact pointer position also resolves to text, a formula or a link.
 * A merged hit uses its owner, even when the pointer is over a covered slot. */
export function documentTableContextContains(view: DocumentTableViewSelection | undefined, hit: DocumentTableHit) {
  if (!view || view.tableId !== hit.fragment.tableId) return false
  const { row, columnIndex } = hit.cell, { startRow, endRow, startColumn, endColumn } = view.range
  return row !== undefined && columnIndex !== undefined && row >= startRow && row <= endRow
    && columnIndex >= startColumn && columnIndex <= endColumn
}

export function documentTableHeaderContextContains(view: DocumentTableViewSelection | undefined, tableId: string,
  axis: 'row' | 'column', index: number): boolean {
  if (view?.tableId !== tableId || view.kind !== axis && view.kind !== 'table') return false
  const { startRow, endRow, startColumn, endColumn } = view.range
  return axis === 'row' ? index >= startRow && index <= endRow : index >= startColumn && index <= endColumn
}

export function documentTableHeaderContextSelection(model: DocumentModel, tableId: string, axis: 'row' | 'column',
  index: number, page: number, current: DocumentSelection): DocumentSelection {
  if (documentTableHeaderContextContains(current.tableSelection, tableId, axis, index)) return current
  return documentTableAxisSelection(model, tableId, axis, index, page, current)
}

export function documentTableRangeBetweenHits(model: DocumentModel, anchor: DocumentTableHit, focus: DocumentTableHit, fallback: DocumentSelection): DocumentSelection | undefined {
  const view = documentTableViewBetweenHits(model, anchor, focus)
  return view && createDocumentTableViewSelection(model, view.tableId, view.range, view.kind, view.pageAffinity, fallback)
}

export function documentTableViewBetweenHits(model: DocumentModel, anchor: DocumentTableHit, focus: DocumentTableHit): DocumentTableViewSelection | undefined {
  if (anchor.fragment.tableId !== focus.fragment.tableId || !sameDocumentBlockHost(anchor.fragment.host, focus.fragment.host)) return undefined
  const range: DocumentTableCellRange = { startRow: Math.min(anchor.cell.row!, focus.cell.row!),
    endRow: Math.max(anchor.cell.row! + (anchor.cell.rowSpan ?? 1) - 1, focus.cell.row! + (focus.cell.rowSpan ?? 1) - 1),
    startColumn: Math.min(anchor.cell.columnIndex!, focus.cell.columnIndex!),
    endColumn: Math.max(anchor.cell.columnIndex! + (anchor.cell.colSpan ?? 1) - 1, focus.cell.columnIndex! + (focus.cell.colSpan ?? 1) - 1) }
  return resolveDocumentTableViewSelection(model, { tableId: anchor.fragment.tableId, range, kind: 'range', pageAffinity: focus.fragment.page })
}
