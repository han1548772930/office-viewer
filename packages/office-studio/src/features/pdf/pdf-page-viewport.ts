import type { PdfPage } from './pdf-page-plan.ts'
import type { PdfZoom } from './pdf-workbench-actions.ts'

export const PDF_PAGE_PADDING = 20
const PAGE_GAP = 16
const MAX_MOUNTED_PAGES = 5

interface ViewportSize { width: number; height: number }
export interface PdfPageSize extends ViewportSize { percentage: number }
export interface PositionedPdfPage extends PdfPageSize { id: string; top: number; index: number }

export function pdfPageSize(page: PdfPage, viewport: ViewportSize, zoom: PdfZoom): PdfPageSize {
  const quarterTurn = page.rotation % 180 !== 0
  const width = quarterTurn ? page.height : page.width
  const height = quarterTurn ? page.width : page.height
  const availableWidth = Math.max(1, viewport.width - 2 * PDF_PAGE_PADDING)
  const availableHeight = Math.max(1, viewport.height - 2 * PDF_PAGE_PADDING)
  const fitWidth = availableWidth / width
  const requested = zoom === 'fit-page' ? Math.min(fitWidth, availableHeight / height) : zoom === 'fit-width' ? fitWidth : zoom / 75
  const scale = Math.min(requested, 400 / 75, 16_384 / Math.max(width, height))
  return { width: Math.max(1, width * scale), height: Math.max(1, height * scale), percentage: Math.max(1, Math.round(scale * 75)) }
}

export function positionPdfPages(pages: readonly PdfPage[], viewport: ViewportSize, zoom: PdfZoom) {
  let top = PDF_PAGE_PADDING, contentWidth = 0
  const frames = pages.map((page, index): PositionedPdfPage => {
    const size = pdfPageSize(page, viewport, zoom)
    const frame = { ...size, top, index, id: page.id }
    top += size.height + PAGE_GAP
    contentWidth = Math.max(contentWidth, size.width)
    return frame
  })
  return { frames, contentWidth: contentWidth + 2 * PDF_PAGE_PADDING, contentHeight: top - PAGE_GAP + PDF_PAGE_PADDING }
}

export function pdfPageIndexAt(frames: readonly PositionedPdfPage[], position: number): number {
  let low = 0, high = frames.length
  while (low < high) {
    const middle = (low + high) >>> 1
    const frame = frames[middle]!
    if (position >= frame.top + frame.height + PAGE_GAP / 2) low = middle + 1
    else high = middle
  }
  return Math.min(low, frames.length - 1)
}

export function visiblePdfPages(frames: readonly PositionedPdfPage[], top: number, height: number, selected?: number): readonly PositionedPdfPage[] {
  if (!frames.length) return []
  const first = Math.max(0, pdfPageIndexAt(frames, top) - 1)
  const last = Math.min(frames.length - 1, pdfPageIndexAt(frames, top + height) + 1)
  if (last - first < MAX_MOUNTED_PAGES) return frames.slice(first, last + 1)
  const middle = selected !== undefined && selected >= first && selected <= last ? selected : pdfPageIndexAt(frames, top + height / 3)
  const start = Math.min(Math.max(first, middle - 1), last - MAX_MOUNTED_PAGES + 1)
  return frames.slice(start, start + MAX_MOUNTED_PAGES)
}
