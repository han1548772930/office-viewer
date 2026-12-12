import { normalizeDefaultNoteSize, type SheetNoteSize as NoteSize } from '../../features/sheet-workbench/sheet-note-options.ts'
import type { SheetCellNote } from '../../domain/sheet-cell-notes.ts'
import type { GridRange, GridViewport, SpreadsheetGeometry } from './layout.ts'
import { cellAddress, parseAddress } from './layout.ts'
import { sheetValidationCellVisibleRect } from './validation-cell-layout.ts'

/** Only a single normal cell or the exact merge may persist a selection preview. */
export function sheetNoteSelectionKey(geometry: SpreadsheetGeometry, key: string, selection?: GridRange): string | undefined {
  const cell = parseAddress(key)
  if (!cell || (selection?.rangeType ?? 0) !== 0) return
  const merge = geometry.mergeAt(cell.row, cell.column)
  if (selection) {
    if (cell.row < selection.startRow || cell.row > selection.endRow || cell.column < selection.startColumn || cell.column > selection.endColumn) return
    if (selection.startRow !== selection.endRow || selection.startColumn !== selection.endColumn) {
      if (!merge || selection.startRow !== merge.startRow || selection.startColumn !== merge.startColumn
        || selection.endRow !== merge.endRow || selection.endColumn !== merge.endColumn) return
    }
  }
  return cellAddress(merge?.startRow ?? cell.row, merge?.startColumn ?? cell.column)
}

type NoteAnchor = NonNullable<SheetCellNote['anchor']>
const defaultSize = normalizeDefaultNoteSize()

/** VML x:Anchor uses whole pixel offsets into the unzoomed sparse axes. */
export function sheetNativeNoteRect(geometry: Pick<SpreadsheetGeometry, 'rows' | 'columns'>, anchor?: NoteAnchor) {
  if (!anchor) return
  const { columns, rows } = geometry
  const x = columns.offset(anchor[0]) + anchor[1], y = rows.offset(anchor[2]) + anchor[3]
  const width = Math.round(columns.offset(anchor[4]) + anchor[5] - x)
  const height = Math.round(rows.offset(anchor[6]) + anchor[7] - y)
  if (width > 0 && height > 0) return { x, y, width, height }
}

export function sheetNoteSize(geometry: Pick<SpreadsheetGeometry, 'rows' | 'columns'>, anchor?: NoteAnchor,
  fallback: NoteSize = defaultSize): NoteSize {
  const rect = sheetNativeNoteRect(geometry, anchor)
  return rect ? { width: rect.width, height: rect.height } : { ...fallback }
}

function noteEdge(axis: SpreadsheetGeometry['columns'], cell: number, delta: number, size: number, limit: number): [number, number] | undefined {
  const coordinate = axis.offset(cell) + delta + size
  if (!Number.isFinite(coordinate) || coordinate < 0) return
  // The note can extend past the authored data. The index continues at its
  // default size there, up to the last representable XLSX cell.
  let low = cell, high = limit
  while (low < high) {
    const middle = (low + high) >>> 1
    if (axis.offset(middle + 1) <= coordinate) low = middle + 1
    else high = middle
  }
  const offset = Math.round(coordinate - axis.offset(low))
  if (offset < 0 || offset > 0xffff_ffff || low === cell && offset <= delta) return
  return [low, offset]
}

/** Keep an imported top-left corner intact. New notes start just after the merged cell. */
export function sheetNoteResizeAnchor(geometry: SpreadsheetGeometry, key: string, size: NoteSize, prior?: NoteAnchor, displayed?: NoteSize): NoteAnchor | undefined {
  const cell = parseAddress(key)
  if (!cell || !Number.isSafeInteger(size.width) || !Number.isSafeInteger(size.height) || size.width <= 0 || size.height <= 0) return
  const merge = geometry.mergeAt(cell.row, cell.column)
  const left = prior?.[0] ?? Math.min(16_383, (merge?.endColumn ?? cell.column) + 1), dx = prior?.[1] ?? 0
  const top = prior?.[2] ?? merge?.startRow ?? cell.row, dy = prior?.[3] ?? 0
  // Preserve native marker coordinates on untouched axes, including offsets
  // extending across hidden cells and dimensions clipped to the host.
  const keep = prior && displayed && sheetNativeNoteRect(geometry, prior)
  const right: [number, number] | undefined = keep && prior && size.width === displayed?.width
    ? [prior[4], prior[5]] : noteEdge(geometry.columns, left, dx, size.width, 16_383)
  const bottom: [number, number] | undefined = keep && prior && size.height === displayed?.height
    ? [prior[6], prior[7]] : noteEdge(geometry.rows, top, dy, size.height, 1_048_575)
  if (right && bottom) return [left, dx, top, dy, right[0], right[1], bottom[0], bottom[1]]
}

/** The popup uses CSS pixels. Only its anchor follows sheet zoom and frozen pane clipping. */
export function sheetNotePreviewRect(geometry: SpreadsheetGeometry, viewport: GridViewport, key: string, size = defaultSize, native?: NoteAnchor, pinned = false) {
  const gap = 8
  // Limit only the displayed box. An imported anchor still owns its full
  // extent for hit visibility and keeps its original size until an explicit resize.
  const authored = native && sheetNativeNoteRect(geometry, native)
  const width = authored ? Math.min(size.width, Math.floor(viewport.width - 2 * gap)) : size.width
  const height = authored ? Math.min(size.height, Math.floor(viewport.height - 2 * gap)) : size.height
  if (width <= 0 || height <= 0 || viewport.width < width + 2 * gap || viewport.height < height + 2 * gap) return
  if (!Number.isFinite(viewport.zoom) || viewport.zoom <= 0) return
  const anchor = pinned && native ? undefined : sheetValidationCellVisibleRect(geometry, viewport, key)
  if (!anchor && !(pinned && native)) return
  if (native && authored) {
    // A VML note may start in a different pane from its author cell.
    const start = geometry.cellRect(native[2], native[0], viewport, false)
    const x = start.x + native[1] * viewport.zoom, y = start.y + native[3] * viewport.zoom
    const left = geometry.headerWidth + (native[0] < geometry.frozenColumns ? 0 : geometry.frozenWidth * viewport.zoom)
    const top = geometry.headerHeight + (native[2] < geometry.frozenRows ? 0 : geometry.frozenHeight * viewport.zoom)
    if (left < viewport.width && top < viewport.height && x + size.width > left && y + size.height > top && x < viewport.width && y < viewport.height) {
      if (pinned) {
        const author = parseAddress(key)
        if (!author) return
        const merge = geometry.mergeAt(author.row, author.column)
        if (geometry.columns.offset((merge?.endColumn ?? author.column) + 1) <= geometry.columns.offset(merge?.startColumn ?? author.column)
          || geometry.rows.offset((merge?.endRow ?? author.row) + 1) <= geometry.rows.offset(merge?.startRow ?? author.row)) return
      }
      return { x: Math.max(gap, Math.min(x, viewport.width - width - gap)),
        y: Math.max(gap, Math.min(y, viewport.height - height - gap)), width, height }
    }
    if (pinned) return
  }
  const visible = anchor ?? sheetValidationCellVisibleRect(geometry, viewport, key)
  if (!visible) return
  const y = visible.y + height > viewport.height ? visible.y + visible.height - height : visible.y
  return { x: Math.max(gap, Math.min(visible.x + visible.width, viewport.width - width - gap)),
    y: Math.max(gap, Math.min(y, viewport.height - height - gap)), width, height }
}
