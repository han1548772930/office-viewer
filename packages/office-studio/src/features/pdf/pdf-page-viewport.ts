import type { PdfPage } from './pdf-page-plan.ts'
import type { PdfZoom } from './pdf-workbench-actions.ts'

export const PDF_PAGE_PADDING = 20
const PAGE_GAP = 16

interface ViewportSize { width: number; height: number }
export interface PdfPageSize extends ViewportSize { percentage: number }
export interface PositionedPdfPage extends PdfPageSize { id: string; top: number; index: number }

function rotatedSize(page: PdfPage): ViewportSize {
  return page.rotation % 180 === 0 ? { width: page.width, height: page.height } : { width: page.height, height: page.width }
}

function pdfScale({ width, height }: ViewportSize, viewport: ViewportSize, zoom: PdfZoom): number {
  const availableWidth = Math.max(1, viewport.width - 2 * PDF_PAGE_PADDING)
  const availableHeight = Math.max(1, viewport.height - 2 * PDF_PAGE_PADDING)
  const fitWidth = availableWidth / width
  const requested = zoom === 'fit-page' ? Math.min(fitWidth, availableHeight / height) : zoom === 'fit-width' ? fitWidth : zoom / 75
  return Math.min(requested, 400 / 75, 16_384 / Math.max(width, height))
}

function scaleSize({ width, height }: ViewportSize, scale: number): PdfPageSize {
  return { width: Math.max(1, width * scale), height: Math.max(1, height * scale), percentage: Math.max(1, Math.round(scale * 75)) }
}

export function pdfPageSize(page: PdfPage, viewport: ViewportSize, zoom: PdfZoom): PdfPageSize {
  const size = rotatedSize(page)
  return scaleSize(size, pdfScale(size, viewport, zoom))
}

export function positionPdfPages(pages: readonly PdfPage[], viewport: ViewportSize, zoom: PdfZoom) {
  if (!pages.length) return { frames: [], contentWidth: 0, contentHeight: 0 }
  const sizes = pages.map(rotatedSize)
  const widest = Math.max(...sizes.map(size => size.width))
  const tallest = Math.max(...sizes.map(size => size.height))
  const scale = pdfScale({ width: widest, height: tallest }, viewport, zoom)
  let top = PDF_PAGE_PADDING, contentWidth = 0
  const frames = pages.map((page, index): PositionedPdfPage => {
    const size = scaleSize(sizes[index]!, scale)
    const frame = { ...size, top, index, id: page.id }
    top += size.height + PAGE_GAP
    contentWidth = Math.max(contentWidth, size.width)
    return frame
  })
  return { frames, contentWidth: contentWidth + 2 * PDF_PAGE_PADDING, contentHeight: top - PAGE_GAP + PDF_PAGE_PADDING }
}

function firstPageMatching(frames: readonly PositionedPdfPage[], predicate: (page: PositionedPdfPage) => boolean): number {
  let low = 0, high = frames.length
  while (low < high) {
    const middle = (low + high) >>> 1
    const frame = frames[middle]!
    if (predicate(frame)) high = middle
    else low = middle + 1
  }
  return low
}

export function pdfPageIndexAt(frames: readonly PositionedPdfPage[], position: number): number {
  return Math.min(firstPageMatching(frames, frame => position < frame.top + frame.height + PAGE_GAP / 2), frames.length - 1)
}

export function visiblePdfPages(frames: readonly PositionedPdfPage[], top: number, height: number): readonly PositionedPdfPage[] {
  if (!frames.length) return []
  const first = firstPageMatching(frames, frame => frame.top + frame.height > top)
  const end = firstPageMatching(frames, frame => frame.top >= top + height)
  return frames.slice(Math.max(0, first - 1), Math.min(frames.length, Math.max(first, end) + 1))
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
