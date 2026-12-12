import type { RenderRect } from '../contracts.ts'
import { cellAddress, parseAddress, type GridRange, type GridViewport, type SpreadsheetGeometry } from './layout.ts'
import { hitsSheetCellTextHyperlink, type SheetCellTextHyperlinkHit } from './cell-text.ts'
import type { SheetRichTextEditorScene } from './rich-text-editor.ts'
import { sheetCellTextRotation } from '../../features/sheet-workbench/sheet-cell-layout.ts'
import { sheetRichTextHyperlinks, type SheetHyperlinkSpan } from '../../features/sheet-workbench/sheet-cell-rich-text-hyperlinks.ts'
import type { SheetHyperlinkHit } from '../../features/sheet-workbench/sheet-hyperlink.ts'

export type LinkFragment = SheetCellTextHyperlinkHit & { key: string }
export interface SheetLinkAnchor {
  key: string
  span?: SheetHyperlinkSpan
  /** Text selection retained from the in-cell editor, relative to its source cell at zoom 1. */
  selection?: RenderRect
}
function intersect(a: RenderRect, b: RenderRect): RenderRect | undefined {
  const x = Math.max(a.x, b.x), y = Math.max(a.y, b.y)
  const width = Math.min(a.x + a.width, b.x + b.width) - x, height = Math.min(a.y + a.height, b.y + b.height) - y
  return width > 0 && height > 0 ? { x, y, width, height } : undefined
}

/** Canvas coordinates already include zoom and the scroll of each non-frozen axis. */
function sourceCell(geometry: SpreadsheetGeometry, viewport: GridViewport, key: string) {
  const point = parseAddress(key)
  if (!point || point.row >= geometry.rows.count || point.column >= geometry.columns.count) return
  const merge = geometry.mergeAt(point.row, point.column)
  const row = merge?.startRow ?? point.row, column = merge?.startColumn ?? point.column
  if (row < geometry.frozenFirstRow || column < geometry.frozenFirstColumn) return
  const left = geometry.headerWidth, top = geometry.headerHeight
  const splitX = Math.min(viewport.width, left + geometry.frozenWidth * viewport.zoom)
  const splitY = Math.min(viewport.height, top + geometry.frozenHeight * viewport.zoom)
  const pinnedX = column < geometry.frozenColumns, pinnedY = row < geometry.frozenRows
  const x = pinnedX ? left : splitX, y = pinnedY ? top : splitY
  const pane = { x, y, width: (pinnedX ? splitX : viewport.width) - x, height: (pinnedY ? splitY : viewport.height) - y }
  const rect = geometry.cellRect(row, column, viewport)
  if (pane.width <= 0 || pane.height <= 0 || rect.width <= 0 || rect.height <= 0) return
  return { key: cellAddress(row, column), rect, pane }
}

export function sheetLinkSelectionAnchor(scene: SheetRichTextEditorScene, start: number, end: number,
  cell: RenderRect, zoom: number): RenderRect | undefined {
  if (start >= end || zoom <= 0) return
  for (let i = scene.lines.length - 1; i >= 0; i--) {
    const line = scene.lines[i]!, from = Math.max(start, line.start), to = Math.min(end, line.end)
    if (from >= to) continue
    const first = line.xAt(from), last = line.xAt(to)
    const visible = intersect({ x: Math.min(first, last), y: line.top, width: Math.abs(last - first), height: line.height }, scene.clip)
    if (visible) return { x: (visible.x - cell.x) / zoom, y: (visible.y - cell.y) / zoom,
      width: visible.width / zoom, height: visible.height / zoom }
  }
}

/** The last visible line of a link is its edit anchor. Styles can split a line into several runs. */
export function sheetHyperlinkAnchor(geometry: SpreadsheetGeometry, viewport: GridViewport,
  fragments: readonly LinkFragment[], anchor: SheetLinkAnchor): RenderRect | undefined {
  const source = sourceCell(geometry, viewport, anchor.key)
  if (!source) return
  const { rect, pane, key } = source, { span, selection } = anchor
  const cell = geometry.sheet.cells[key]
  const visibleCell = intersect(rect, pane)
  if (sheetCellTextRotation(cell)) return visibleCell
  if (span && (!selection || span.linkId !== undefined)) {
    let last: RenderRect | undefined
    for (const fragment of fragments) {
      if (fragment.key !== key || fragment.offset < span.start || fragment.offset >= span.end) continue
      const clip = intersect(fragment.clip, pane)
      if (!clip) continue
      const part = intersect({ x: fragment.x, y: fragment.y - fragment.height / 2, width: fragment.width, height: fragment.height }, clip)
      if (!part) continue
      if (last && last.y < part.y + part.height && part.y < last.y + last.height) {
        const x = Math.min(last.x, part.x), y = Math.min(last.y, part.y)
        last = { x, y, width: Math.max(last.x + last.width, part.x + part.width) - x,
          height: Math.max(last.y + last.height, part.y + part.height) - y }
      } else last = part
    }
    if (last) return last
  }
  if (selection && visibleCell) {
    const z = viewport.zoom
    return intersect({ x: rect.x + selection.x * z, y: rect.y + selection.y * z,
      width: selection.width * z, height: selection.height * z }, pane) ?? visibleCell
  }
  return visibleCell
}

export function sheetRichLinkHits(geometry: SpreadsheetGeometry, viewport: GridViewport, fragments: readonly LinkFragment[],
  key: string, point: { x: number; y: number }, readable: (position: { row: number; column: number }) => boolean,
  direct = false): SheetHyperlinkHit[] {
  const linksFor = (owner: string) => {
    const cell = geometry.sheet.cells[owner]
    return sheetRichTextHyperlinks(cell?.richText, String(cell?.rawValue ?? cell?.value ?? ''))
      .map(link => ({ key: owner, offset: link.start, end: link.end, linkId: link.id, tooltip: link.tooltip, target: link.target, display: link.display }))
  }
  const owner = sourceCell(geometry, viewport, key)
  const angle = owner && sheetCellTextRotation(geometry.sheet.cells[owner.key])
  if (!direct && owner && typeof angle === 'number' && angle !== 0 && readable(parseAddress(owner.key)!)) {
    const visible = intersect(owner.rect, owner.pane)
    if (visible && point.x >= visible.x && point.x < visible.x + visible.width && point.y >= visible.y && point.y < visible.y + visible.height) {
      const links = linksFor(owner.key)
      if (links.length) return links
    }
  }
  for (let index = fragments.length - 1; index >= 0; index--) {
    const fragment = fragments[index]!
    if (!hitsSheetCellTextHyperlink(fragment, point.x, point.y)) continue
    const source = sourceCell(geometry, viewport, fragment.key)
    if (!source || !hitsSheetCellTextHyperlink({ ...fragment, clip: source.pane }, point.x, point.y)) continue
    if (!readable(parseAddress(source.key)!)) return []
    const link = linksFor(source.key).find(item => item.offset <= fragment.offset && fragment.offset < item.end)
    return link ? [link] : []
  }
  return []
}

/** Model ranges use startCol, while the selection renderer uses startColumn. */
export function sheetLinkDestination(geometry: SpreadsheetGeometry, range: { startRow: number; endRow: number; startCol: number; endCol: number }) {
  const selection = geometry.expandMergedRange({ startRow: range.startRow, endRow: range.endRow,
    startColumn: range.startCol, endColumn: range.endCol })
  return { selection, key: cellAddress(selection.startRow, selection.startColumn),
    permissionRange: { startRow: selection.startRow, endRow: selection.endRow, startCol: selection.startColumn, endCol: selection.endColumn } }
}

/** ScrollToRange chooses each edge independently against the scrollable pane. */
export function sheetLinkRevealAddress(geometry: SpreadsheetGeometry, viewport: GridViewport, range: GridRange): string {
  const main = geometry.panes(viewport)[0]
  const row = main?.rows[0], col = main?.columns[0]
  return cellAddress(row === undefined || row > range.endRow ? range.startRow : range.endRow,
    col === undefined || col > range.endColumn ? range.startColumn : range.endColumn)
}
