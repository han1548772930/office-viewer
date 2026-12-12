import type { DocumentTableGrid } from '../model/document-table-grid'
import { sameDocumentBlockHost } from '../model/document-block-host'
import type { DocumentLayout, LayoutRect, LayoutTableFragment } from './document-layout-types'
import { documentTableFragmentColumns, documentTableFragmentRows, documentTableVisibleRect } from './document-table-interaction'

interface Interval { start: number; end: number }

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
    const byRow = new Map(rows.map(row => [row.row, row]))
    for (const anchor of grid.anchors) {
      if (anchor.colSpan === 1 && anchor.rowSpan === 1) continue
      const bottom = anchor.row + anchor.rowSpan - 1, right = anchor.column + anchor.colSpan - 1
      if (bottom < first || anchor.row > last) continue
      const from = byRow.get(Math.max(first, anchor.row)), to = byRow.get(Math.min(last, bottom))
      const left = columns[anchor.column], end = columns[right]
      if (!from || !to || !left || !end) continue
      for (let column = anchor.column; column < right; column++) block(vertical, column, from.visibleTop, to.visibleBottom)
      for (let row = from.row; row <= last && row < bottom; row++) block(horizontal, row, left.start, end.end)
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
  const rect = documentTableVisibleRect(fragment), margin = 16 / scale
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
  function insert(axis: 'row' | 'column', edge: number) {
    const row = axis === 'row', radius = 3 / scale
    const x = row ? rect.x - 14 / scale : edge, y = row ? edge : rect.y - 17 / scale
    const dot = { x: x - radius, y: y - radius, width: radius * 2, height: radius * 2 }
    return !(row ? rows : tables).some(box => overlaps(dot, box))
  }
  return { header, insert }
}
