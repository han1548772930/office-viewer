import { canonicalSheetAxisSpans, effectiveSheetRowSizes } from '../../domain/sheet-axis.ts'
import { SheetAxes, type SheetAxis, mergeSheetAxisIntervals } from '../../domain/sheet-axis-structure.ts'
import type { CellRange } from '../../domain/model.ts'
import type { RenderRect } from '../contracts.ts'
import { intersectRect } from '../geometry.ts'
import type { SpreadsheetGeometry, GridViewport } from './layout.ts'

export interface SheetHiddenHeaderControl extends RenderRect { axis: SheetAxis; start: number; end: number; range: CellRange; clipPath: string }
/** Fixed header-unhide controls expose manual hiding and zero sizes; filtering and collapsed outlines keep their own controls. */
export function sheetHiddenHeaderControls(geometry: SpreadsheetGeometry, viewport: GridViewport): SheetHiddenHeaderControl[] {
  if (geometry.page || !Number.isFinite(viewport.zoom) || viewport.zoom <= 0) return []
  const result: SheetHiddenHeaderControl[] = [], sheet = geometry.sheet
  for (const axis of ['row', 'column'] as const) {
    const index = axis === SheetAxes.Row ? geometry.rows : geometry.columns, count = index.count,
      sizes = axis === SheetAxes.Row ? effectiveSheetRowSizes(sheet) : { sizes: sheet.columnWidths ?? {}, spans: sheet.columnWidthSpans ?? [] },
      hidden = axis === SheetAxes.Row ? sheet.hiddenRows : sheet.hiddenColumns,
      spans = axis === SheetAxes.Row ? sheet.rowHiddenSpans : sheet.columnHiddenSpans
    const zero = canonicalSheetAxisSpans([...sizes.spans, ...Object.entries(sizes.sizes).map(([key, value]) => ({ start: Number(key), end: Number(key), value }))])
    const ranges = mergeSheetAxisIntervals([
      ...(hidden ?? []).map(value => ({ start: value, end: value })),
      ...canonicalSheetAxisSpans(spans ?? []).filter(span => span.value).map(span => ({ start: span.start, end: span.end })),
      ...zero.filter(span => span.value === 0).map(span => ({ start: span.start, end: span.end })),
    ])
    const header = axis === SheetAxes.Row ? geometry.headerHeight : geometry.headerWidth,
      extent = axis === SheetAxes.Row ? viewport.height : viewport.width,
      frozen = axis === SheetAxes.Row ? geometry.frozenRows : geometry.frozenColumns,
      first = axis === SheetAxes.Row ? geometry.frozenFirstRow : geometry.frozenFirstColumn,
      origin = axis === SheetAxes.Row ? geometry.sheetOriginY : geometry.sheetOriginX,
      scroll = axis === SheetAxes.Row ? viewport.scrollTop : viewport.scrollLeft
    const frozenBoundary = Math.max(header, Math.min(extent, header + (index.offset(frozen) - origin) * viewport.zoom))
    for (const interval of ranges) {
      if (interval.end < first || interval.start >= count) continue
      const start = Math.max(first, interval.start), end = Math.min(count - 1, interval.end)
      const boundary = header + (index.offset(start) - origin) * viewport.zoom - (start < frozen ? 0 : scroll)
      const crossesPane = start < frozen && end >= frozen,
        fixed = start < frozen && frozenBoundary > header,
        low = fixed ? header : frozenBoundary,
        high = crossesPane || !fixed ? extent : frozenBoundary
      if (boundary < low || boundary > high) continue
      const hasPrevious = start > 0, hasNext = end < count - 1,
        position = boundary - (hasPrevious ? 12 : 0), length = hasPrevious && hasNext ? 24 : 12
      const range: CellRange = axis === SheetAxes.Row ? { startRow: start, endRow: end, startCol: 0, endCol: sheet.columnCount - 1 }
        : { startRow: 0, endRow: sheet.rowCount - 1, startCol: start, endCol: end }
      const rect = { x: axis === SheetAxes.Row ? geometry.headerWidth - 12 : position,
        y: axis === SheetAxes.Row ? position : geometry.headerHeight - 12, width: axis === SheetAxes.Row ? 12 : length, height: axis === SheetAxes.Row ? length : 12 },
        clip = intersectRect(rect, axis === SheetAxes.Row ? { x: 0, y: low, width: geometry.headerWidth, height: high - low }
          : { x: low, y: 0, width: high - low, height: geometry.headerHeight })
      if (clip.width <= 0 || clip.height <= 0) continue
      result.push({ axis, start, end, range, ...rect,
        clipPath: `inset(${Math.max(0, clip.y - rect.y)}px ${Math.max(0, rect.x + rect.width - clip.x - clip.width)}px ${Math.max(0, rect.y + rect.height - clip.y - clip.height)}px ${Math.max(0, clip.x - rect.x)}px)` })
    }
  }
  return result
}
