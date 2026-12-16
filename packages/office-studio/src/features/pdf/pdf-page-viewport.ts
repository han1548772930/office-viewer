import type { PdfPage } from './pdf-page-plan.ts'
import type { PdfZoom } from './pdf-workbench-actions.ts'
import { PDF_MIN_VIEW_PERCENT } from './pdf-view-input.ts'

export const PDF_PAGE_PADDING = 24
interface PdfPageViewport {
  readonly padding: number
  readonly gap: number
  readonly maxFitWidthPercent: number
}
export const PDF_EDITOR_PAGE_VIEWPORT: PdfPageViewport = Object.freeze({ padding: PDF_PAGE_PADDING, gap: 24, maxFitWidthPercent: 400 })
export const PDF_READER_PAGE_VIEWPORT: PdfPageViewport = Object.freeze({ padding: 12, gap: 24, maxFitWidthPercent: 100 })

interface ViewportSize { width: number; height: number }
export interface PdfPageSize extends ViewportSize { percentage: number }
export interface PositionedPdfPage extends PdfPageSize { id: string; top: number; index: number }
export interface PdfVisiblePageRegion { x: number; y: number; width: number; height: number }

export interface PdfThumbnailRect extends ViewportSize { left: number; top: number }

export function validPdfThumbnailRect(rect: PdfThumbnailRect): boolean {
  return [rect.left, rect.top, rect.width, rect.height].every(Number.isFinite) && rect.width > 0 && rect.height > 0
}

export function validPdfVisiblePageRegion(region: PdfVisiblePageRegion): boolean {
  return [region.x, region.y, region.width, region.height].every(Number.isFinite)
    && region.x >= 0 && region.y >= 0 && region.width > 0 && region.width <= 1 && region.height > 0 && region.height <= 1
    && region.x + region.width <= 1 + 4 * Number.EPSILON && region.y + region.height <= 1 + 4 * Number.EPSILON
}

/** Fixed Jd pan geometry, in the thumbnail's rotated display frame. */
export function pdfThumbnailPanDrag(region: PdfVisiblePageRegion, rect: PdfThumbnailRect,
  grab: { x: number; y: number }, clientX: number, clientY: number): { x: number; y: number } | undefined {
  if (!validPdfVisiblePageRegion(region) || !validPdfThumbnailRect(rect)
    || ![grab.x, grab.y, clientX, clientY].every(Number.isFinite) || grab.x < 0 || grab.y < 0) return
  const basisX = Math.max(1, rect.width), basisY = Math.max(1, rect.height)
  const width = region.width * rect.width / basisX, height = region.height * rect.height / basisY
  if (grab.x > width + 4 * Number.EPSILON || grab.y > height + 4 * Number.EPSILON) return
  const x = (clientX - rect.left) / basisX - grab.x
  const y = (clientY - rect.top) / basisY - grab.y
  if (!Number.isFinite(x) || !Number.isFinite(y)) return
  return { x: Math.max(0, Math.min(1 - width, x)), y: Math.max(0, Math.min(1 - height, y)) }
}

/** pdfs-ui 1.6.3 thumbnail viewport geometry. Sizes are displayed CSS pixels;
 * zoom is a percentage in the workbench (a ratio in the reference). */
export interface PdfThumbnailZoomGeometry {
  page: ViewportSize
  viewport: ViewportSize
  start: number
}

export function pdfThumbnailFitPercent(pageAt100: ViewportSize, viewport: ViewportSize) {
  return Math.min(400, Math.max(PDF_MIN_VIEW_PERCENT, 100 * Math.min(Math.max(0, viewport.width - 48) / Math.max(1, pageAt100.width),
    Math.max(0, viewport.height - 48) / Math.max(1, pageAt100.height))))
}

export function pdfThumbnailZoomDrag(geometry: PdfThumbnailZoomGeometry, region: PdfVisiblePageRegion,
  selection: ViewportSize, dx: number, dy: number) {
  const { page, viewport, start } = geometry
  if (!validPdfVisiblePageRegion(region)
    || ![page.width, page.height, viewport.width, viewport.height, start, selection.width, selection.height, dx, dy].every(Number.isFinite)
    || page.width <= 0 || page.height <= 0 || viewport.width <= 0 || viewport.height <= 0 || start <= 0
    || selection.width <= 0 || selection.height <= 0) return
  const x = (selection.width + dx) / Math.max(1, selection.width)
  const y = (selection.height + dy) / Math.max(1, selection.height)
  if (!Number.isFinite(x) || !Number.isFinite(y)) return
  const ratio = Math.max(.05, Math.abs(x - 1) >= Math.abs(y - 1) ? x : y)
  const basis = Math.max(PDF_MIN_VIEW_PERCENT, start)
  const min = pdfThumbnailFitPercent({ width: page.width * 100 / basis, height: page.height * 100 / basis }, viewport)
  const zoom = Math.min(400, Math.max(min, start / ratio))
  const scale = zoom / start
  const width = Math.min(1, viewport.width / Math.max(1, page.width * scale))
  const height = Math.min(1, viewport.height / Math.max(1, page.height * scale))
  if (![zoom, width, height].every(Number.isFinite) || width <= 0 || height <= 0) return
  return { zoom, region: { x: Math.min(Math.max(0, region.x), 1 - width),
    y: Math.min(Math.max(0, region.y), 1 - height), width, height } }
}

/** Page fractions use the already rotated display frame, as do the thumbnails.
 * Neighbors mounted for prefetch must not acquire a visible-region outline. */
export function pdfVisiblePageRegions(frames: readonly PositionedPdfPage[], viewport: ViewportSize & { left: number; top: number },
  contentWidth: number): ReadonlyMap<string, PdfVisiblePageRegion> {
  const regions = new Map<string, PdfVisiblePageRegion>()
  if (![viewport.left, viewport.top, viewport.width, viewport.height, contentWidth].every(Number.isFinite)
    || viewport.width <= 0 || viewport.height <= 0 || contentWidth < 0) return regions
  const stripWidth = Math.max(contentWidth, viewport.width)
  for (const frame of frames) {
    if (![frame.top, frame.width, frame.height].every(Number.isFinite) || frame.width <= 0 || frame.height <= 0) continue
    const pageLeft = (stripWidth - frame.width) / 2
    const left = Math.max(0, viewport.left - pageLeft), top = Math.max(0, viewport.top - frame.top)
    const right = Math.min(frame.width, viewport.left + viewport.width - pageLeft)
    const bottom = Math.min(frame.height, viewport.top + viewport.height - frame.top)
    if (right > left && bottom > top) regions.set(frame.id, {
      x: left / frame.width, y: top / frame.height, width: (right - left) / frame.width, height: (bottom - top) / frame.height,
    })
  }
  return regions
}

function rotatedSize(page: PdfPage): ViewportSize {
  return page.rotation % 180 === 0 ? { width: page.width, height: page.height } : { width: page.height, height: page.width }
}

function pdfScale({ width, height }: ViewportSize, viewport: ViewportSize, zoom: PdfZoom, options: PdfPageViewport): number {
  const availableWidth = Math.max(1, viewport.width - 2 * options.padding)
  const availableHeight = Math.max(1, viewport.height - 2 * options.padding)
  const fitWidth = availableWidth / width
  const requested = zoom === 'fit-page' ? Math.min(fitWidth, availableHeight / height)
    : zoom === 'fit-width' ? Math.min(fitWidth, options.maxFitWidthPercent / 75) : zoom / 75
  return Math.min(requested, 400 / 75, 16_384 / Math.max(width, height))
}

function scaleSize({ width, height }: ViewportSize, scale: number): PdfPageSize {
  return { width: Math.max(1, width * scale), height: Math.max(1, height * scale), percentage: Math.max(1, Math.round(scale * 75)) }
}

export function pdfPageSize(page: PdfPage, viewport: ViewportSize, zoom: PdfZoom, options = PDF_EDITOR_PAGE_VIEWPORT): PdfPageSize {
  const size = rotatedSize(page)
  return scaleSize(size, pdfScale(size, viewport, zoom, options))
}

export function positionPdfPages(pages: readonly PdfPage[], viewport: ViewportSize, zoom: PdfZoom, options = PDF_EDITOR_PAGE_VIEWPORT) {
  if (!pages.length) return { frames: [], contentWidth: 0, contentHeight: 0 }
  const sizes = pages.map(rotatedSize)
  const widest = Math.max(...sizes.map(size => size.width))
  const tallest = Math.max(...sizes.map(size => size.height))
  const scale = pdfScale({ width: widest, height: tallest }, viewport, zoom, options)
  let top = options.padding, contentWidth = 0
  const frames = pages.map((page, index): PositionedPdfPage => {
    const size = scaleSize(sizes[index]!, scale)
    const frame = { ...size, top, index, id: page.id }
    top += size.height + options.gap
    contentWidth = Math.max(contentWidth, size.width)
    return frame
  })
  return { frames, contentWidth: contentWidth + 2 * options.padding, contentHeight: top - options.gap + options.padding }
}

function firstPageMatching(frames: readonly PositionedPdfPage[], predicate: (page: PositionedPdfPage, index: number) => boolean): number {
  let low = 0, high = frames.length
  while (low < high) {
    const middle = (low + high) >>> 1
    const frame = frames[middle]!
    if (predicate(frame, middle)) high = middle
    else low = middle + 1
  }
  return low
}

/** pdfs-ui 1.6.3 Id. Frames already include the strip's vertical padding.
 * The first and last page win at their respective edges. Interior pages must
 * gain strictly more than five percent of the usable viewport to take focus. */
export function pdfActivePageIndex(frames: readonly PositionedPdfPage[], top: number, viewport: ViewportSize,
  current: number, padding = PDF_EDITOR_PAGE_VIEWPORT.padding): number {
  if (!frames.length) return -1
  const last = frames.length - 1, end = top + Math.max(0, viewport.height)
  const valid = Number.isInteger(current) && current >= 0 && current <= last
  // Zooming out can clamp scrollTop to zero while every page is in view.
  if (valid && top <= frames[0]!.top && end >= frames[last]!.top + frames[last]!.height) return current
  if (top <= frames[0]!.top) return 0
  if (end >= frames[last]!.top + frames[last]!.height) return last
  const width = Math.max(0, viewport.width - 2 * padding)
  const overlap = (page: PositionedPdfPage) => Math.min(page.width, width)
    * Math.max(0, Math.min(end, page.top + page.height) - Math.max(top, page.top))
  let best = valid ? current : 0
  const previous = overlap(frames[best]!)
  let largest = previous
  const first = firstPageMatching(frames, page => page.top + page.height > top)
  for (let index = first; index < frames.length && frames[index]!.top < end; index++) {
    const area = overlap(frames[index]!)
    if (area > largest) { best = index; largest = area }
  }
  return valid && largest - previous <= width * Math.max(0, viewport.height) * .05 ? current : best
}

export function pdfPageIndexAt(frames: readonly PositionedPdfPage[], position: number): number {
  return Math.min(firstPageMatching(frames, (frame, index) => {
    const bottom = frame.top + frame.height
    const nextTop = frames[index + 1]?.top ?? bottom
    return position < (bottom + nextTop) / 2
  }), frames.length - 1)
}

function pageStartingAt(frames: readonly PositionedPdfPage[], position: number): number {
  return Math.max(0, firstPageMatching(frames, frame => frame.top > position) - 1)
}

/** pdfs-ui Nd/Fd includes the page preceding a gap and two neighbors per side. */
export function visiblePdfPages(frames: readonly PositionedPdfPage[], top: number, height: number): readonly PositionedPdfPage[] {
  if (!frames.length) return []
  const start = Math.max(frames[0]!.top, top)
  const first = pageStartingAt(frames, start)
  const last = pageStartingAt(frames, start + Math.max(1, height))
  return frames.slice(Math.max(0, first - 2), last + 3)
}

export function pdfPageIntersectsViewport(frame: PositionedPdfPage, top: number, height: number): boolean {
  return height > 0 && frame.top < top + height && frame.top + frame.height > top
}

/** Non-pointer zoom follows the active page in the editor, or the page under
 * the top edge in read-only mode. Frame tops include the strip's outer gutter. */
export function restorePdfZoom(previous: readonly PositionedPdfPage[], next: readonly PositionedPdfPage[],
  currentId: string, top: number, left: number, editor: boolean): { top: number; left: number } | undefined {
  if (!previous.length || !next.length) return
  const from = editor ? previous.find(page => page.id === currentId) : previous[pageStartingAt(previous, top)]
  const to = from && next.find(page => page.id === from.id)
  if (!from || !to || from.height <= 0 || from.width <= 0) return
  if (!editor) return { top: top === 0 ? 0 : Math.max(0, to.top + (top - from.top) * to.height / from.height), left }
  const origin = from.top - previous[0]!.top
  return { top: to.top - next[0]!.top + Math.max(0, top - origin) * to.height / from.height,
    left: left * to.width / from.width }
}

export function pdfReadingPosition(top: number, viewportHeight: number): number { return top + Math.min(64, viewportHeight / 3) }

export function restorePdfScroll(previous: readonly PositionedPdfPage[], next: readonly PositionedPdfPage[], top: number,
  previousHeight: number, nextHeight: number): number | undefined {
  const readingPosition = pdfReadingPosition(top, previousHeight)
  const from = previous[pdfPageIndexAt(previous, readingPosition)]
  const to = from && next.find(frame => frame.id === from.id)
  if (!from || !to) return undefined
  const ratio = Math.max(0, Math.min(1, (readingPosition - from.top) / from.height))
  return Math.max(0, to.top + ratio * to.height - pdfReadingPosition(0, nextHeight))
}

/** Preserve the page-relative horizontal reading point at the viewport center.
 * Each page is centered in the strip, including mixed portrait/landscape pages. */
export function restorePdfScrollLeft(from: PositionedPdfPage, to: PositionedPdfPage, left: number,
  previousContent: number, nextContent: number, previousWidth: number, nextWidth: number): number {
  const before = Math.max(previousContent, previousWidth), after = Math.max(nextContent, nextWidth)
  const offset = left + (previousWidth - before) / 2
  return Math.max(0, Math.min(after - nextWidth, (after - nextWidth) / 2 + offset * to.width / from.width))
}
