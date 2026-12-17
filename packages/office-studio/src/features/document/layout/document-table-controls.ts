import { DocColumnType } from '../../../domain/document-kinds'
import { documentTableTouchKey } from './document-table-touch-slice'
import type { DocumentTableViewSelection } from '../model/document-model'
import type { DocumentTableGrid } from '../model/document-table-grid'
import { sameDocumentBlockHost } from '../model/document-block-host'
import type { DocumentLayout, LayoutCell, LayoutRect, LayoutTableFragment } from './document-layout-types'
import { documentTableFragmentColumns, documentTableFragmentRows, documentTableVisibleRect } from './document-table-interaction'

export interface DocumentTableControlInterval { start: number; end: number }
type Interval = DocumentTableControlInterval

/** Keep all disconnected runs, even when several merged cells cross a seam. */
export function documentTableControlIntervals(start: number, end: number, blocked: readonly Interval[]) {
  const runs: Interval[] = []
  let cursor = start
  for (const obstacle of [...blocked].sort((a, b) => a.start - b.start)) {
    if (obstacle.end <= cursor || obstacle.start >= end || obstacle.end <= obstacle.start) continue
    if (obstacle.start > cursor) runs.push({ start: cursor, end: obstacle.start })
    cursor = Math.max(cursor, obstacle.end)
    if (cursor >= end) break
  }
  if (cursor < end) runs.push({ start: cursor, end })
  return runs
}

/** Group a repeated header and its continuation for desktop controls only.
 * Preserve the unclipped row metrics for resize and the body's source cursor. */
export function documentTableControlSlices(fragments: readonly LayoutTableFragment[]): LayoutTableFragment[] {
  const result: LayoutTableFragment[] = [], headers = new Map<string, number>()
  for (const strip of fragments) {
    const key = documentTableTouchKey(strip)
    if (strip.repeatedHeader) headers.set(key, result.length)
    else if (headers.has(key)) {
      const slot = headers.get(key)!, header = result[slot]!
      headers.delete(key)
      const top = documentTableVisibleRect(header), body = documentTableVisibleRect(strip)
      if (top.height > 0 && body.height > 0 && body.width > 0 && Math.abs(top.y + top.height - body.y) <= 1e-6
        && Math.abs(top.x - body.x) <= 1e-6 && Math.abs(top.width - body.width) <= 1e-6
        && Math.abs(header.x - strip.x) <= 1e-6 && header.columnWidths.length === strip.columnWidths.length
        && header.columnWidths.every((width, i) => width === strip.columnWidths[i])) {
        const headRows = documentTableFragmentRows(header), bodyRows = documentTableFragmentRows(strip)
        if (headRows.length && bodyRows.length && headRows.at(-1)!.row < bodyRows[0]!.row) {
          const height = body.y + body.height - top.y
          result[slot] = { ...strip, gridInsetTop: header.gridInsetTop, y: top.y, height, clip: { ...top, height }, rows: [...headRows, ...bodyRows] }
          continue
        }
      }
    }
    result.push(strip)
  }
  return result
}

/** Map logical row/column spans onto this physical slice. An interior seam
 * must never accept a resize drag through the visible part of a merged cell. */
export function documentTableResizeSegments(fragment: LayoutTableFragment, grid: DocumentTableGrid) {
  const bounds = documentTableVisibleRect(fragment), columns = documentTableFragmentColumns(fragment)
  const rows = documentTableFragmentRows(fragment), vertical = new Map<number, Interval[]>(), horizontal = new Map<number, Interval[]>()
  const first = rows[0]?.row, last = rows.at(-1)?.row
  function block(map: Map<number, Interval[]>, index: number, start: number, end: number) {
    const intervals = map.get(index) ?? []
    intervals.push({ start, end })
    map.set(index, intervals)
  }
  if (first !== undefined && last !== undefined) {
    for (const anchor of grid.anchors) {
      if (anchor.colSpan === 1 && anchor.rowSpan === 1) continue
      const bottom = anchor.row + anchor.rowSpan - 1, right = anchor.column + anchor.colSpan - 1
      if (bottom < first || anchor.row > last) continue
      const left = columns[anchor.column], end = columns[right]
      if (!left || !end) continue
      for (const row of rows) {
        if (row.row < anchor.row || row.row > bottom) continue
        for (let column = anchor.column; column < right; column++) block(vertical, column, row.visibleTop, row.visibleBottom)
        if (row.row < bottom) block(horizontal, row.row, left.start, end.end)
      }
    }
  }
  return {
    row: (row: number) => documentTableControlIntervals(bounds.x, bounds.x + bounds.width, horizontal.get(row) ?? []),
    column: (column: number) => documentTableControlIntervals(bounds.y, bounds.y + bounds.height, vertical.get(column) ?? []),
  }
}


function overlaps(a: LayoutRect, b: LayoutRect) {
  return a.x < b.x + b.width && b.x < a.x + a.width && a.y < b.y + b.height && b.y < a.y + a.height
}

/** Only occupied paragraph ink blocks a row handle. Column controls may
 * coexist with a paragraph but must leave other tables uncovered. */
export function documentTableControlOcclusions(layout: DocumentLayout, fragment: LayoutTableFragment, scale: number) {
  const rect = documentTableVisibleRect(fragment), margin = 20 / scale
  const area = { x: rect.x - margin, y: rect.y - margin, width: rect.width + margin, height: rect.height + margin }
  const tables: LayoutRect[] = [], paragraphs: LayoutRect[] = []
  if (fragment.depth === 0) {
    for (const other of layout.tableFragments ?? []) {
      if (other.page !== fragment.page || other.tableId === fragment.tableId || !sameDocumentBlockHost(other.host, fragment.host)) continue
      const box = documentTableVisibleRect(other)
      if (box.width > 0 && box.height > 0 && overlaps(area, box)) tables.push(box)
    }
    for (const line of layout.pageContent[fragment.page]?.lines ?? []) {
      if (line.tableCellId || !sameDocumentBlockHost(line.host, fragment.host) || !overlaps(area, line)) continue
      let left = Infinity, right = -Infinity
      for (const glyph of line.glyphs) {
        if (!glyph.text?.trim()) continue
        left = Math.min(left, glyph.x)
        right = Math.max(right, glyph.x + glyph.width)
      }
      if (right > left) {
        const ink = { x: left, y: line.y, width: right - left, height: line.height }
        if (overlaps(area, ink)) paragraphs.push(ink)
      }
    }
  }
  const rows = [...tables, ...paragraphs]
  function header(axis: 'row' | 'column', start: number, end: number) {
    const row = axis === 'row', size = 10 / scale
    const band = row ? { x: rect.x - size, y: start, width: size, height: end - start }
      : { x: start, y: rect.y - size, width: end - start, height: size }
    const blocked = (row ? rows : tables).filter(box => overlaps(band, box))
      .map(box => row ? { start: box.y, end: box.y + box.height } : { start: box.x, end: box.x + box.width })
    return documentTableControlIntervals(start, end, blocked)
  }
  function insertBox(axis: 'row' | 'column', edge: number): LayoutRect | undefined {
    const row = axis === 'row', radius = 3 / scale
    const x = row ? rect.x - 14 / scale : edge, y = row ? edge : rect.y - 17 / scale
    const left = row ? x - radius : Math.max(x - radius, rect.x)
    const right = row ? x + radius : Math.min(x + radius, rect.x + rect.width)
    const dot = { x: left, y: y - radius, width: right - left, height: radius * 2 }
    if (dot.width > 0 && !(row ? rows : tables).some(box => overlaps(dot, box))) return dot
  }
  return { header, insertBox, insert: (axis: 'row' | 'column', edge: number) => !!insertBox(axis, edge) }
}

/** Control margins are screen pixels. They do not grant an editing hit or
 * extend the cell under a pointer while dragging a text selection. */
export function documentTableControlTarget(fragments: readonly LayoutTableFragment[], point: { x: number; y: number },
  scale: number, active?: LayoutTableFragment): LayoutTableFragment | undefined {
  if (!Number.isFinite(scale) || scale <= 0) return
  const { x, y } = point
  let body: LayoutTableFragment | undefined, control: LayoutTableFragment | undefined
  for (let i = fragments.length - 1; i >= 0; i--) {
    const fragment = fragments[i], box = documentTableVisibleRect(fragment)
    if (box.width <= 0 || box.height <= 0 || y < box.y - 22 / scale || y > box.y + box.height
      || x < box.x - 16 / scale || x > box.x + box.width + 6 / scale) continue
    if (x >= box.x && x <= box.x + box.width && y >= box.y) body ??= fragment
    else if (active === fragment) return fragment
    control ??= fragment
  }
  if (!body) return control
  if (control && control.depth > body.depth && control.page === body.page && sameDocumentBlockHost(control.host, body.host)) return control
  // A deeper control can take priority even behind another control in paint order.
  for (let i = fragments.length - 1; i >= 0; i--) {
    const candidate = fragments[i]
    if (candidate.depth <= body.depth || candidate.page !== body.page || !sameDocumentBlockHost(candidate.host, body.host)) continue
    const box = documentTableVisibleRect(candidate)
    if (box.width > 0 && box.height > 0 && x >= box.x - 16 / scale && x <= box.x + box.width + 6 / scale
      && y >= box.y - 22 / scale && y <= box.y + box.height) return candidate
  }
  return body
}

/** A row header's bottom edge inserts below its own source row. */
export function documentTableRowHeaderInsert(segment: Interval, y: number, scale: number) {
  return scale > 0 && y >= Math.max(segment.start, segment.end - 6 / scale) && y <= segment.end
}

/** A drag follows only the pressed segment, including on a scrolled table. */
export function documentTableResizeGuide(fragment: LayoutTableFragment, axis: 'row' | 'column', edge: number, seam?: Interval) {
  const box = documentTableVisibleRect(fragment), row = axis === 'row'
  const low = row ? box.x : box.y, high = low + (row ? box.width : box.height)
  const start = Math.max(low, seam?.start ?? low), end = Math.min(high, seam?.end ?? high)
  if (start >= end) return
  return row ? { x1: start, y1: edge, x2: end, y2: edge } : { x1: edge, y1: start, x2: edge, y2: end }
}

/** Header reordering stays on the active physical table. The orthogonal
 * coordinate can leave the paper. Equal boundaries belong to the first run. */
export function documentTableHeaderDrop(fragment: LayoutTableFragment, axis: 'row' | 'column', point: { x: number; y: number }) {
  const rect = documentTableVisibleRect(fragment)
  if (!(rect.width > 0 && rect.height > 0)) return
  if (axis === 'row') {
    const row = documentTableFragmentRows(fragment).find(item => point.y >= item.visibleTop && point.y <= item.visibleBottom)
    if (!row) return
    const before = point.y < (row.visibleTop + row.visibleBottom) / 2
    return { index: row.row, before, guide: documentTableResizeGuide(fragment, axis, before ? row.visibleTop : row.visibleBottom) }
  }
  if (point.x < rect.x || point.x > rect.x + rect.width) return
  const column = documentTableFragmentColumns(fragment).find(item => point.x >= item.start && point.x <= item.end)
  if (!column) return
  const before = point.x < (column.start + column.end) / 2
  return { index: column.column, before, guide: documentTableResizeGuide(fragment, axis, before ? column.start : column.end) }
}


/** Extended range handles can cross pages. Resolve the nearest physical
 * window on the perpendicular axis, keeping the source on exact ties. */
export function documentTableRangeDrop(fragments: readonly LayoutTableFragment[], source: LayoutTableFragment,
  axis: 'row' | 'column', point: { x: number; y: number }) {
  let result: ReturnType<typeof documentTableHeaderDrop>, best = Infinity
  const original = documentTableTouchKey(source)
  for (const candidate of fragments) {
    if (candidate.tableId !== source.tableId || candidate.depth !== source.depth || !sameDocumentBlockHost(candidate.host, source.host)) continue
    const rect = documentTableVisibleRect(candidate)
    const distance = axis === 'row' ? Math.max(0, rect.x - point.x, point.x - rect.x - rect.width)
      : Math.max(0, rect.y - point.y, point.y - rect.y - rect.height)
    if (distance > best || distance === best && documentTableTouchKey(candidate) !== original) continue
    const drop = documentTableHeaderDrop(candidate, axis, point)
    if (!drop) continue
    result = drop
    best = distance
  }
  return result
}

/** A destination seam within the source range or at either outer edge
 * leaves the same sequence after removing and reinserting the range. */
export function documentTableDropChangesOrder(start: number, end: number, drop: { index: number; before: boolean }) {
  const seam = drop.index + (drop.before ? 0 : 1)
  return seam < start || seam > end + 1
}


/** A repeat strip and body form one desktop perimeter. A selection anchored
 * on that physical page should not also paint the original repeated row.
 * Genuinely multi-page API and axis ranges retain their visible continuations. */
export function documentTableDesktopSelectionSlices(fragments: readonly LayoutTableFragment[], view: DocumentTableViewSelection, activeKey?: string) {
  const slices = documentTableControlSlices(fragments.filter(fragment => fragment.tableId === view.tableId))
  if (view.pageAffinity === undefined || view.kind === 'column') return slices
  const { startRow, endRow } = view.range
  const local = slices.filter(fragment => fragment.page === view.pageAffinity && fragment.rows.some(row => row.row === startRow)
    && fragment.rows.some(row => row.row === endRow))
  const active = activeKey && local.find(item => documentTableTouchKey(item) === activeKey)
  return active ? [active] : local.length ? local : slices
}


/** Retain the pressed segment through horizontal projection. Reflow may
 * replace the grid, in which case the captured initial size no longer applies. */
export function documentTableLiveResize(source: LayoutTableFragment, current: LayoutTableFragment,
  axis: 'row' | 'column', index: number, seam?: DocumentTableControlInterval) {
  if (documentTableTouchKey(source) !== documentTableTouchKey(current)
    || source.gridInsetLeft !== current.gridInsetLeft || source.columnWidths.length !== current.columnWidths.length
    || source.columnWidths.some((width, column) => width !== current.columnWidths[column])) return
  const bounds = documentTableVisibleRect(current)
  if (bounds.width <= 0 || bounds.height <= 0) return
  const delta = axis === 'column' ? current.y - source.y : current.x - source.x
  const segment = seam && { start: seam.start + delta, end: seam.end + delta }
  const previousRow = axis === 'row' && source.rows.find(item => item.row === index)
  const row = axis === 'row' && current.rows.find(item => item.row === index)
  if (axis === 'row' && (!previousRow || !row || previousRow.id !== row.id
    || previousRow.height !== row.height || previousRow.contentHeight !== row.contentHeight || previousRow.resizeInset !== row.resizeInset)) return
  const edge = row ? row.y + row.height : documentTableFragmentColumns(current)[index]?.end
  if (edge === undefined || !documentTableResizeGuide(current, axis, edge, segment)) return
  return { edge, segment }
}


/** Controls use the projected cell coordinates. Do not translate by scrollLeft
 * again or move an action from a hidden column into an adjacent visible one. */
export function documentTableTypedControlRect(cell: LayoutCell, margin: { top: number; right: number; bottom: number; left: number },
  type: 'checkbox' | 'dropdown', scale: number, viewport: LayoutRect, fragments: readonly LayoutTableFragment[]): LayoutRect | undefined {
  if (!Number.isFinite(scale) || scale <= 0 || cell.host || cell.repeatedHeader) return
  const width = (type === DocColumnType.Checkbox ? 18 : 26) / scale
  const height = Math.min(26 / scale, cell.height - margin.top - margin.bottom)
  if (width > cell.width - margin.left - margin.right || height < 18 / scale) return
  const rect = { x: cell.x + cell.width - margin.right - width, y: cell.y + margin.top, width, height }
  const inside = (box: LayoutRect) => box.x <= rect.x && box.y <= rect.y
    && box.x + box.width >= rect.x + width && box.y + box.height >= rect.y + height
  if (!inside(viewport) || !inside(documentTableVisibleRect(cell))) return
  if (!fragments.some(fragment => fragment.tableId === cell.tableId && fragment.page === cell.page
    && !fragment.repeatedHeader && sameDocumentBlockHost(fragment.host, cell.host) && inside(documentTableVisibleRect(fragment)))) return
  return rect
}
