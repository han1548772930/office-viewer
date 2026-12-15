import { pdfSelectedPageIndices } from './pdf-page-selection.ts'
import type { PdfPage } from './pdf-page-plan.ts'

export type PdfDownloadFormat = 'txt' | 'rtf' | 'docx' | 'pdfa' | 'jpg' | 'png'

export function pdfDownloadRequiresCopy(format: PdfDownloadFormat): boolean {
  return format === 'txt' || format === 'rtf' || format === 'docx' || format === 'pdfa'
}
/** One description per selected page. Page IDs are resolved in the exported order. */
export interface PdfArchiveTags {
  readonly language: string
  readonly pages: readonly { readonly pageId: string; readonly altText: string; readonly actualText?: string; readonly language?: string
    /** Begin a section lasting until the next title in exported page order. */
    readonly sectionTitle?: string }[]
}
export interface PdfDownloadSettings {
  readonly archiveTags?: PdfArchiveTags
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
  readonly archiveTags?: { readonly language: string; readonly descriptions: readonly string[]; readonly actualTexts?: readonly (string | null)[]
    readonly pageLanguages?: readonly (string | null)[]; readonly sectionTitles?: readonly (string | null)[] }
}

export function nativePdfDownload(format: PdfDownloadFormat, pages: readonly PdfPage[], settings: PdfDownloadSettings): NativePdfDownload {
  const { pageIds, dpi = 150, quality, includeAnnotations = true } = settings
  if (!['txt', 'rtf', 'docx', 'pdfa', 'jpg', 'png'].includes(format) || !Number.isSafeInteger(dpi) || dpi < 1 || dpi > 600
    || quality !== undefined && (!Number.isSafeInteger(quality) || quality < 1 || quality > 100)
    || typeof includeAnnotations !== 'boolean') throw new TypeError('Invalid PDF download settings.')
  const inventory = pages.map(({ width, height, rotation }, sourceIndex) => ({
    sourceIndex, pageNumber: sourceIndex + 1, width, height, rotation,
  }))
  const selected = pageIds === undefined ? inventory : pdfSelectedPageIndices(pages, pageIds).map(index => inventory[index]!)
  const output = { format, pages: selected, dpi, includeAnnotations, ...(quality === undefined ? {} : { quality }) }
  const tags = settings.archiveTags
  if (tags === undefined) return output
  const languageValid = (lang: unknown) => typeof lang === 'string' && lang.length <= 63 && /^[a-z]{2,3}(?:-[a-z0-9]{2,8})*$/i.test(lang)
  if (format !== 'pdfa' || !tags || !languageValid(tags.language) || !Array.isArray(tags.pages)
    || !selected.length || tags.pages.length !== selected.length || tags.pages.length > 4000) throw new TypeError('请填写有效的归档语言和每页替代文本。')
  const descriptions = new Map<string, string>()
  const actual = new Map<string, string>()
  const languages = new Map<string, string>()
  const titles = new Map<string, string>()
  let total = 0
  for (const entry of tags.pages) {
    if (!entry || typeof entry.pageId !== 'string' || descriptions.has(entry.pageId) || typeof entry.altText !== 'string'
      || entry.altText.length > 8192 || !/[^\s\u0085]/u.test(entry.altText)
      || /[\x00-\x08\x0b\x0c\x0e-\x1f\x7f\ud800-\udfff]/u.test(entry.altText)) {
      throw new TypeError('请为每个归档页提供唯一、有效的替代文本。')
    }
    total += new TextEncoder().encode(entry.altText).byteLength
    if (entry.language !== undefined) {
      if (!languageValid(entry.language)) throw new TypeError('归档页语言无效。')
      total += entry.language.length
      languages.set(entry.pageId, entry.language)
    }
    if (entry.sectionTitle !== undefined) {
      const title = entry.sectionTitle
      if (typeof title !== 'string' || !/[^\s\u0085]/u.test(title) || title.length > 8192
        || /[\x00-\x08\x0b\x0c\x0e-\x1f\x7f\ud800-\udfff]/u.test(title)) throw new TypeError('归档章节标题无效。')
      total += new TextEncoder().encode(title).byteLength
      titles.set(entry.pageId, title)
    }
    if (entry.actualText !== undefined) {
      const text = entry.actualText
      if (typeof text !== 'string' || !text.trim() || text.length > 8192 || /[\x00-\x08\x0b\x0c\x0e-\x1f\x7f\ud800-\udfff]/u.test(text)) {
        throw new TypeError('归档页正文无效。')
      }
      total += new TextEncoder().encode(text).byteLength
      actual.set(entry.pageId, text)
    }
    if (total > 1024 * 1024) throw new RangeError('归档替代文本总量超过 1 MiB。')
    descriptions.set(entry.pageId, entry.altText)
  }
  const actualTexts = selected.map(({ sourceIndex }) => actual.get(pages[sourceIndex]!.id) ?? null)
  const pageLanguages = selected.map(({ sourceIndex }) => languages.get(pages[sourceIndex]!.id) ?? null)
  return { ...output, archiveTags: { language: tags.language, ...(actual.size && { actualTexts }),
    ...(titles.size && { sectionTitles: selected.map(({ sourceIndex }) => titles.get(pages[sourceIndex]!.id) ?? null) }),
    ...(languages.size && { pageLanguages }), descriptions: selected.map(({ sourceIndex }) => {
    const description = descriptions.get(pages[sourceIndex]!.id)
    if (!description) throw new TypeError(`请填写第 ${sourceIndex + 1} 页的替代文本。`)
    return description
  }) } }
}

export function pdfDownloadFileType(format: PdfDownloadFormat, pageCount: number): { suffix: string; mimeType: string } {
  if (format === 'txt') return { suffix: 'txt', mimeType: 'text/plain;charset=utf-8' }
  if (format === 'rtf') return { suffix: 'rtf', mimeType: 'application/rtf' }
  if (format === 'docx') return { suffix: 'docx', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }
  if (format === 'pdfa') return { suffix: 'pdf', mimeType: 'application/pdf' }
  if (pageCount > 1) return { suffix: 'zip', mimeType: 'application/zip' }
  return format === 'jpg' ? { suffix: 'jpg', mimeType: 'image/jpeg' } : { suffix: 'png', mimeType: 'image/png' }
}
