import type { PdfAuthoredLink } from './pdf-link-model.ts'
import type { PdfAuthoredAnnotation } from './pdf-annotation-model.ts'
import type { PdfFormValueSpec } from './pdf-form-model.ts'
import type { PdfContentObject } from './pdf-content-object-model.ts'

const MAX_PDF_PAGES = 4000
const PAGE_ROTATIONS = [0, 90, 180, 270] as const

export interface PdfPage {
  readonly id: string
  /** Zero-based page index in the source file, or null for an inserted blank page. */
  readonly sourceIndex: number | null
  /** Unrotated page width in PDF points. */
  readonly width: number
  /** Unrotated page height in PDF points. */
  readonly height: number
  readonly rotation: typeof PAGE_ROTATIONS[number]
  readonly links?: readonly PdfAuthoredLink[]
  readonly removedLinks?: readonly string[]
  readonly annotations?: readonly PdfAuthoredAnnotation[]
  readonly removedAnnotations?: readonly string[]
  readonly textEdits?: readonly PdfTextEdit[]
  readonly formValues?: readonly PdfFormValueSpec[]
  /** When present, the whole authored content-object layer, in back-to-front order. */
  readonly contentObjects?: readonly PdfContentObject[]
}

export interface PdfTextEdit {
  readonly query: string
  readonly replacement: string
  readonly matchCase: boolean
  readonly wholeWord: boolean
  readonly occurrence?: number
  readonly expectedCount?: number
}

export function normalizePdfTextEdit(input: PdfTextEdit): PdfTextEdit {
  if (!input || typeof input.query !== 'string' || !input.query.length || typeof input.replacement !== 'string'
    || input.query.length > 1024 || input.replacement.length > 65536 || /[\r\n\x00]/.test(input.replacement)
    || typeof input.matchCase !== 'boolean' || typeof input.wholeWord !== 'boolean'
    || input.occurrence !== undefined && (!Number.isSafeInteger(input.occurrence) || input.occurrence < 0 || input.occurrence >= 16_000)
    || input.expectedCount !== undefined && (!Number.isSafeInteger(input.expectedCount) || input.expectedCount < 1 || input.expectedCount > 16_000)) {
    throw new TypeError('Invalid native PDF text replacement.')
  }
  const encoder = new TextEncoder()
  if (encoder.encode(input.query).length > 1024 || encoder.encode(input.replacement).length > 65536) {
    throw new RangeError('PDF text replacement is too long.')
  }
  const { query, replacement, matchCase, wholeWord, occurrence, expectedCount } = input
  return Object.freeze({ query, replacement, matchCase, wholeWord, ...(occurrence === undefined ? {} : { occurrence }), ...(expectedCount === undefined ? {} : { expectedCount }) })
}

export function validatePdfTextEdits(pages: readonly PdfPage[]): void {
  const encoder = new TextEncoder()
  let total = 0
  for (const page of pages) {
    if (!page.textEdits?.length) continue
    if (page.sourceIndex === null || page.textEdits.length > 128) throw new RangeError('Invalid PDF page replacement list.')
    let bytes = 0
    for (const edit of page.textEdits) bytes += encoder.encode(edit.query).length + encoder.encode(edit.replacement).length
    total += bytes
    if (bytes > 65_536 || total > 2 * 1024 * 1024) throw new RangeError('PDF text replacement budget exceeded.')
  }
}

export type PdfPageChange =
  | { type: 'insert'; index: number; id: string; width?: number; height?: number }
  | { type: 'delete'; pageId: string }
  | { type: 'move'; pageId: string; index: number }
  | { type: 'rotate'; pageId: string; degrees: 90 | -90 | 180 }

function assertPageId(id: string): void {
  if (typeof id !== 'string' || !id.trim()) throw new TypeError('Invalid PDF page ID')
}

function assertPageIndex(index: number, lastIndex: number): void {
  if (!Number.isSafeInteger(index) || index < 0 || index > lastIndex) {
    throw new RangeError('PDF page index is out of range')
  }
}

function assertPageSize(width: number, height: number): void {
  if (!Number.isFinite(width) || !Number.isFinite(height) || width <= 0 || height <= 0) {
    throw new RangeError('Invalid PDF page dimensions')
  }
}

/**
 * Apply one edit to a populated page plan. A move index is the page's final position.
 * Based on ONLYOFFICE x2t 17bd0351dd86be42e98382086938e18969a4e7ab,
 * core/PdfFile/PdfEditor.cpp:3307 and core/PdfFile/SrcWriter/Document.cpp:1837.
 */
export function changePdfPages(pages: readonly PdfPage[], change: PdfPageChange): readonly PdfPage[] {
  const firstPage = pages[0]
  if (!firstPage || pages.length > MAX_PDF_PAGES) {
    throw new RangeError('A PDF page plan must contain 1 to 4000 pages')
  }

  const ids = new Set<string>()
  for (const page of pages) {
    if (!page) throw new TypeError('Missing PDF page')
    assertPageId(page.id)
    if (ids.has(page.id)) throw new TypeError('Duplicate PDF page ID')
    ids.add(page.id)
    if (page.sourceIndex !== null && (!Number.isSafeInteger(page.sourceIndex) || page.sourceIndex < 0)) {
      throw new RangeError('Invalid PDF source page index')
    }
    assertPageSize(page.width, page.height)
    if (!PAGE_ROTATIONS.includes(page.rotation)) throw new RangeError('Invalid PDF page rotation')
  }

  if (change.type === 'insert') {
    if (pages.length === MAX_PDF_PAGES) throw new RangeError('PDF page limit reached')
    assertPageIndex(change.index, pages.length)
    assertPageId(change.id)
    if (ids.has(change.id)) throw new TypeError('Duplicate PDF page ID')
    const { width = firstPage.width, height = firstPage.height } = change
    assertPageSize(width, height)
    const next = pages.slice()
    next.splice(change.index, 0, { id: change.id, sourceIndex: null, width, height, rotation: 0 })
    return next
  }

  assertPageId(change.pageId)
  const index = pages.findIndex(page => page.id === change.pageId)
  const page = pages[index]
  if (!page) throw new RangeError('PDF page does not exist')

  switch (change.type) {
    case 'delete': {
      if (pages.length === 1) throw new RangeError('Cannot delete the last PDF page')
      const next = pages.slice()
      next.splice(index, 1)
      return next
    }
    case 'move': {
      assertPageIndex(change.index, pages.length - 1)
      if (index === change.index) return pages
      const next = pages.slice()
      next.splice(index, 1)
      next.splice(change.index, 0, page)
      return next
    }
    case 'rotate': {
      if (change.degrees !== 90 && change.degrees !== -90 && change.degrees !== 180) {
        throw new RangeError('Invalid PDF page rotation step')
      }
      const rotation = ((page.rotation + change.degrees + 360) % 360) as PdfPage['rotation']
      const next = pages.slice()
      next[index] = { ...page, rotation }
      return next
    }
    default:
      throw new TypeError('Unknown PDF page change')
  }
}
