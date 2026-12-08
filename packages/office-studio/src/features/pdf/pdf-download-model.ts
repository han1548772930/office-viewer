import type { PdfPage } from './pdf-page-plan.ts'

export type PdfDownloadFormat = 'txt' | 'rtf' | 'docx' | 'pdfa' | 'jpg' | 'png'

export function pdfDownloadRequiresCopy(format: PdfDownloadFormat): boolean {
  return format === 'txt' || format === 'rtf' || format === 'docx' || format === 'pdfa'
}
export interface PdfDownloadSettings {
  readonly pageIds?: readonly string[]
  readonly dpi?: number
  readonly quality?: number
  readonly includeAnnotations?: boolean
}

export interface NativePdfDownload {
  readonly format: PdfDownloadFormat
  readonly pages: readonly { sourceIndex: number; pageNumber: number; width: number; height: number; rotation: PdfPage['rotation'] }[]
  readonly dpi: number
  readonly quality?: number
  readonly includeAnnotations: boolean
  readonly title?: string
}

export function nativePdfDownload(format: PdfDownloadFormat, pages: readonly PdfPage[], settings: PdfDownloadSettings): NativePdfDownload {
  const { pageIds, dpi = 150, quality, includeAnnotations = true } = settings
  if (!['txt', 'rtf', 'docx', 'pdfa', 'jpg', 'png'].includes(format) || !Number.isSafeInteger(dpi) || dpi < 1 || dpi > 600
    || quality !== undefined && (!Number.isSafeInteger(quality) || quality < 1 || quality > 100)
    || typeof includeAnnotations !== 'boolean') throw new TypeError('Invalid PDF download settings.')
  const inventory = pages.map(({ width, height, rotation }, sourceIndex) => ({
    sourceIndex, pageNumber: sourceIndex + 1, width, height, rotation,
  }))
  if (pageIds === undefined) return { format, pages: inventory, dpi, includeAnnotations, ...(quality === undefined ? {} : { quality }) }
  if (!Array.isArray(pageIds) || !pageIds.length || pageIds.length > pages.length || new Set(pageIds).size !== pageIds.length) {
    throw new TypeError('Invalid PDF download page selection.')
  }
  const byId = new Map(pages.map((page, index) => [page.id, inventory[index]!]))
  const selected = pageIds.map(id => {
    const page = byId.get(id)
    if (!page) throw new RangeError('PDF download page not found.')
    return page
  })
  return { format, pages: selected, dpi, includeAnnotations, ...(quality === undefined ? {} : { quality }) }
}

export function pdfDownloadFileType(format: PdfDownloadFormat, pageCount: number): { suffix: string; mimeType: string } {
  if (format === 'txt') return { suffix: 'txt', mimeType: 'text/plain;charset=utf-8' }
  if (format === 'rtf') return { suffix: 'rtf', mimeType: 'application/rtf' }
  if (format === 'docx') return { suffix: 'docx', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }
  if (format === 'pdfa') return { suffix: 'pdf', mimeType: 'application/pdf' }
  if (pageCount > 1) return { suffix: 'zip', mimeType: 'application/zip' }
  return format === 'jpg' ? { suffix: 'jpg', mimeType: 'image/jpeg' } : { suffix: 'png', mimeType: 'image/png' }
}
