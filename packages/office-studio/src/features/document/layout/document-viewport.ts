import type { DocumentLayout, LayoutRect } from './document-layout'
import type { DocumentViewport } from '../rendering/document-scene'
import { documentHorizontalSceneExtent, documentHorizontalSceneOrigin } from './document-view-scale'

export interface DocumentViewportLocation {
  reason?: 'scroll' | 'layout' | 'resize' | 'zoom' | 'selection'
  /** Canvas scrollbar gestures publish their final position even without a delta. */
  scrollbar?: 'dragging' | 'end'
  pageIndex: number | undefined
  firstVisibleBlockId?: string
  /** Present when the visible paragraph is nested inside a table cell. */
  firstVisibleParagraphId?: string
  top: number
  bottom: number
  left: number
  right: number
}

export interface DocumentScrollOffset { left: number; top: number }

type ViewportLayout = Pick<DocumentLayout, 'width' | 'height' | 'pages' | 'lines'>
  & Partial<Pick<DocumentLayout, 'pageContent' | 'pageLayoutType'>>

export function documentPageFlowAxis(pages: ViewportLayout['pages']): 'x' | 'y' {
  const first = pages[0], second = pages[1]
  return first && second && second.x > first.x && second.y === first.y ? 'x' : 'y'
}

/** Physical pages retain source order along the selected presentation axis. */
export function documentPageStartAt(pages: ViewportLayout['pages'], position: number, axis: 'x' | 'y' = 'y'): number {
  let first = 0, last = pages.length
  while (first < last) {
    const middle = (first + last) >>> 1, page = pages[middle]!
    const end = axis === 'x' ? page.x + page.width : page.y + page.height
    if (end < position) first = middle + 1
    else last = middle
  }
  return first
}

export function documentPageAtPoint(pages: ViewportLayout['pages'], x: number, y: number): ViewportLayout['pages'][number] | undefined {
  const axis = documentPageFlowAxis(pages), page = pages[documentPageStartAt(pages, axis === 'x' ? x : y, axis)]
  return page && y >= page.y && y <= page.y + page.height && x >= page.x && x <= page.x + page.width ? page : undefined
}

/** Two-dimensional page bounds with the same fit/center origin as Canvas.
 * Keep the raster owners' existing 64 CSS-pixel prefetch margin; it is an
 * implementation cache margin, not an added Univer interaction default.
 */
export function documentVisiblePageIndices(layout: ViewportLayout, viewport: DocumentViewport, overscan = 64): Set<number> {
  const result = new Set<number>(), ratio = viewport.zoom / 100
  if (!Number.isFinite(ratio) || ratio <= 0 || viewport.width <= 0 || viewport.height <= 0) return result
  const left = (viewport.scrollLeft - documentHorizontalSceneOrigin(layout, viewport) - overscan) / ratio
  const right = left + (viewport.width + overscan * 2) / ratio
  const top = (viewport.scrollTop - overscan) / ratio, bottom = top + (viewport.height + overscan * 2) / ratio
  const axis = layout.pageLayoutType === 'horizontal' ? 'x' : documentPageFlowAxis(layout.pages)
  for (let index = documentPageStartAt(layout.pages, axis === 'x' ? left : top, axis); index < layout.pages.length; index++) {
    const page = layout.pages[index]!
    if (axis === 'x' ? page.x > right : page.y > bottom) break
    if (page.x + page.width >= left && page.x <= right && page.y + page.height >= top && page.y <= bottom) result.add(page.index)
  }
  return result
}

function scale(zoom: number): number {
  return Number.isFinite(zoom) && zoom > 0 ? zoom / 100 : 1
}

function clampScroll(layout: ViewportLayout, viewport: DocumentViewport, offset: DocumentScrollOffset): DocumentScrollOffset {
  const ratio = scale(viewport.zoom)
  return {
    left: Math.max(0, Math.min(offset.left, Math.max(0, documentHorizontalSceneExtent(layout, viewport) - viewport.width))),
    top: Math.max(0, Math.min(offset.top, Math.max(0, layout.height * ratio - viewport.height))),
  }
}

function firstVisibleLine(layout: ViewportLayout, top: number, bottom: number, left: number, right: number, axis: 'x' | 'y') {
  const visible = (line: ViewportLayout['lines'][number]) => line.y < bottom && line.y + line.height > top
    && (axis === 'y' || line.x < right && line.x + line.width > left)
  // Page buckets preserve paragraph/table/column order;
  // neither rebuild an index nor scan all preceding pages on every scroll.
  if (layout.pageContent && layout.pageContent.length === layout.pages.length) {
    for (let index = documentPageStartAt(layout.pages, axis === 'x' ? left : top, axis); index < layout.pages.length; index++) {
      const page = layout.pages[index]!
      if (axis === 'x' ? page.x >= right : page.y >= bottom) break
      if (page.y + page.height <= top || page.y >= bottom || axis === 'x' && page.x + page.width <= left) continue
      const line = layout.pageContent[page.index]?.lines.find(visible)
      if (line) return line
    }
    return undefined
  }
  // Partial layout callers can omit the prepared page buckets.
  return layout.lines.find(visible)
}

/** Layout coordinates, shared by the outline and page controls; scroll never changes selection. */
export function documentViewportLocation(layout: ViewportLayout, viewport: DocumentViewport): DocumentViewportLocation {
  const ratio = scale(viewport.zoom)
  const top = viewport.scrollTop / ratio
  const bottom = (viewport.scrollTop + viewport.height) / ratio
  const left = (viewport.scrollLeft - documentHorizontalSceneOrigin(layout, viewport)) / ratio
  const right = left + viewport.width / ratio
  const axis = layout.pageLayoutType === 'horizontal' ? 'x' : documentPageFlowAxis(layout.pages)
  const center = axis === 'x' ? (left + right) / 2 : (top + bottom) / 2
  // Fixed Univer 1.6.3 DocPageStatus resolves the physical page at viewport
  // center; a center beyond the materialized pages has no accurate page yet.
  const visible = viewport.width > 0 && viewport.height > 0 && viewport.zoom > 0
  const page = visible
    ? layout.pages[documentPageStartAt(layout.pages, center, axis)]
    : undefined
  const line = visible
    ? firstVisibleLine(layout, top, bottom, left, right, axis)
    : undefined
  return { pageIndex: page?.index, firstVisibleBlockId: line?.target.blockId,
    ...(line?.target.cellBlockId ? { firstVisibleParagraphId: line.target.cellBlockId } : {}), top, bottom, left, right }
}

/** Keep the reading position under the same CSS-pixel anchor when the editor zoom changes. */
export function zoomedDocumentScrollOffset(layout: ViewportLayout, viewport: DocumentViewport, zoom: number, anchor?: { x: number; y: number }, width = viewport.width): DocumentScrollOffset {
  const previous = scale(viewport.zoom)
  const next = scale(zoom)
  const x = anchor?.x ?? viewport.width / 2, y = anchor?.y ?? viewport.height / 2
  const logicalX = (viewport.scrollLeft + x - documentHorizontalSceneOrigin(layout, viewport)) / previous
  const logicalY = (viewport.scrollTop + y) / previous
  const target = { ...viewport, width, zoom }
  return clampScroll(layout, target, {
    left: documentHorizontalSceneOrigin(layout, target) + logicalX * next - (anchor?.x ?? width / 2),
    top: logicalY * next - y,
  })
}

/** Minimal scrolling for a caret or object, including centered pages and document edges. */
export function documentRectScrollOffset(layout: ViewportLayout, viewport: DocumentViewport, rect: LayoutRect, padding = 28): DocumentScrollOffset {
  const ratio = scale(viewport.zoom)
  const insetX = Math.min(Math.max(0, padding), Math.max(0, (viewport.width - rect.width * ratio) / 2))
  const insetY = Math.min(Math.max(0, padding), Math.max(0, (viewport.height - rect.height * ratio) / 2))
  const x = documentHorizontalSceneOrigin(layout, viewport) + rect.x * ratio
  const y = rect.y * ratio
  let left = viewport.scrollLeft
  let top = viewport.scrollTop
  if (x < left + insetX) left = x - insetX
  else if (x + rect.width * ratio > left + viewport.width - insetX) left = x + rect.width * ratio - viewport.width + insetX
  if (y < top + insetY) top = y - insetY
  else if (y + rect.height * ratio > top + viewport.height - insetY) top = y + rect.height * ratio - viewport.height + insetY
  return clampScroll(layout, viewport, { left, top })
}
