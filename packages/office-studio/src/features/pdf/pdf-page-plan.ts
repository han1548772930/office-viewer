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
  /** Original PDF page whose physical boxes should be inherited by a blank page. */
  readonly blankFrameSourceIndex?: number
  /** Unrotated page width in PDF points. */
  readonly width: number
  /** Unrotated page height in PDF points. */
  readonly height: number
  readonly rotation: typeof PAGE_ROTATIONS[number]
  readonly links?: readonly PdfAuthoredLink[]
  readonly removedLinks?: readonly string[]
  readonly annotations?: readonly PdfAuthoredAnnotation[]
  readonly removedAnnotations?: readonly string[]
  readonly annotationOrder?: readonly string[]
  readonly elementStack?: string
  readonly textEdits?: readonly PdfTextEdit[]
  /** Prefix replayed against the source before a full object plan. */
  readonly textEditsBeforeObjects?: number
  readonly formValues?: readonly PdfFormValueSpec[]
  /** When present, the whole authored content-object layer, in back-to-front order. */
  readonly contentObjects?: readonly PdfContentObject[]
  /** Import-time source targets managed by this layer; absence is a legacy author-only plan. */
  readonly sourceContentObjectIds?: readonly string[]
}

export interface PdfTextEdit {
  readonly query: string
  readonly replacement: string
  readonly matchCase: boolean
  readonly wholeWord: boolean
  readonly occurrence?: number
  readonly expectedCount?: number
  readonly unmanagedSourceOnly?: true
  readonly joinAdjacentShows?: true
  readonly joinFontChanges?: true
  readonly joinTextStyles?: true
  readonly joinFormPaints?: true
}

export function normalizePdfTextEdit(input: PdfTextEdit): PdfTextEdit {
  if (!input || typeof input.query !== 'string' || !input.query.length || typeof input.replacement !== 'string'
    || input.query.length > 1024 || input.replacement.length > 65536 || /[\r\n\x00]/.test(input.replacement)
    || typeof input.matchCase !== 'boolean' || typeof input.wholeWord !== 'boolean'
    || input.occurrence !== undefined && (!Number.isSafeInteger(input.occurrence) || input.occurrence < 0 || input.occurrence >= 16_000)
    || input.expectedCount !== undefined && (!Number.isSafeInteger(input.expectedCount) || input.expectedCount < 1 || input.expectedCount > 16_000)
    || input.joinAdjacentShows !== undefined && (input.joinAdjacentShows !== true || input.unmanagedSourceOnly !== true && input.occurrence === undefined)
    || input.joinFontChanges !== undefined && (input.joinFontChanges !== true || !input.joinAdjacentShows)
    || input.joinTextStyles !== undefined && (input.joinTextStyles !== true || !input.joinFontChanges)
    || input.joinFormPaints !== undefined && (input.joinFormPaints !== true || !input.joinTextStyles || input.occurrence === undefined)
    || input.unmanagedSourceOnly !== undefined && (input.unmanagedSourceOnly !== true || input.occurrence !== undefined)) {
    throw new TypeError('Invalid native PDF text replacement.')
  }
  const encoder = new TextEncoder()
  if (encoder.encode(input.query).length > 1024 || encoder.encode(input.replacement).length > 65536) {
    throw new RangeError('PDF text replacement is too long.')
  }
  const { query, replacement, matchCase, wholeWord, occurrence, expectedCount, unmanagedSourceOnly, joinAdjacentShows } = input
  return Object.freeze({ query, replacement, matchCase, wholeWord, ...(occurrence === undefined ? {} : { occurrence }),
    ...(expectedCount === undefined ? {} : { expectedCount }), ...(unmanagedSourceOnly ? { unmanagedSourceOnly } : {}),
    ...(joinAdjacentShows ? { joinAdjacentShows } : {}), ...(input.joinFontChanges ? { joinFontChanges: true as const } : {}),
    ...(input.joinTextStyles ? { joinTextStyles: true as const } : {}), ...(input.joinFormPaints ? { joinFormPaints: true as const } : {}) })
}

export function validatePdfTextEdits(pages: readonly PdfPage[]): void {
  const encoder = new TextEncoder()
  let total = 0
  for (const page of pages) {
    const before = page.textEditsBeforeObjects
    if (before !== undefined && (!Number.isSafeInteger(before) || before < 1 || before > (page.textEdits?.length ?? 0)
      || page.sourceContentObjectIds === undefined)) throw new TypeError('Invalid PDF source text edit prefix.')
    if (!page.textEdits?.length) continue
    if (page.sourceIndex === null || page.textEdits.length > 128) throw new RangeError('Invalid PDF page replacement list.')
    const prefix = pdfTextEditsBeforeObjects(page)
    let bytes = 0
    for (const [index, input] of page.textEdits.entries()) {
      const edit = normalizePdfTextEdit(input)
      if (index < prefix && edit.unmanagedSourceOnly) throw new TypeError('Invalid PDF source text edit prefix.')
      bytes += encoder.encode(edit.query).length + encoder.encode(edit.replacement).length
    }
    total += bytes
    if (bytes > 65_536 || total > 2 * 1024 * 1024) throw new RangeError('PDF text replacement budget exceeded.')
  }
}

export function pdfTextEditsBeforeObjects(page: PdfPage): number {
  return page.textEditsBeforeObjects ?? (page.sourceContentObjectIds === undefined ? page.textEdits?.length ?? 0 : 0)
}

export type PdfPageChange =
  | { type: 'insert'; index: number; id: string; width?: number; height?: number; inheritFromPageId?: string }
  | { type: 'delete'; pageId: string }
  | { type: 'delete-many'; pageIds: readonly string[] }
  | { type: 'move'; pageId: string; index: number }
  | { type: 'reorder'; pageIds: readonly string[] }
  | { type: 'rotate'; pageId: string; degrees: 90 | -90 | 180 }
  | { type: 'rotate-many'; pageIds: readonly string[]; degrees: 90 | -90 | 180 }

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

function assertRotationStep(degrees: number): void {
  if (degrees !== 90 && degrees !== -90 && degrees !== 180) throw new RangeError('Invalid PDF page rotation step')
}

function rotatedPage(page: PdfPage, degrees: number): PdfPage {
  return { ...page, rotation: ((page.rotation + degrees + 360) % 360) as PdfPage['rotation'] }
}

/**
 * Apply an atomic page organization operation. The move index and the order
 * passed to reorder describe the final page positions.
 */
export function changePdfPages(pages: readonly PdfPage[], change: PdfPageChange): readonly PdfPage[] {
  const firstPage = pages[0]
  if (!firstPage || pages.length > MAX_PDF_PAGES) {
    throw new RangeError('A PDF page plan must contain 1 to 4000 pages')
  }

  const byId = new Map<string, PdfPage>()
  for (const page of pages) {
    if (!page) throw new TypeError('Missing PDF page')
    assertPageId(page.id)
    if (byId.has(page.id)) throw new TypeError('Duplicate PDF page ID')
    byId.set(page.id, page)
    if (page.sourceIndex !== null && (!Number.isSafeInteger(page.sourceIndex) || page.sourceIndex < 0)) {
      throw new RangeError('Invalid PDF source page index')
    }
    if (page.blankFrameSourceIndex !== undefined && (page.sourceIndex !== null || !Number.isSafeInteger(page.blankFrameSourceIndex)
      || page.blankFrameSourceIndex < 0)) throw new RangeError('Invalid blank PDF frame source')
    assertPageSize(page.width, page.height)
    if (!PAGE_ROTATIONS.includes(page.rotation)) throw new RangeError('Invalid PDF page rotation')
  }

  if (change.type === 'insert') {
    if (pages.length === MAX_PDF_PAGES) throw new RangeError('PDF page limit reached')
    assertPageIndex(change.index, pages.length)
    assertPageId(change.id)
    if (byId.has(change.id)) throw new TypeError('Duplicate PDF page ID')
    const before = pages[change.index - 1]
    const after = pages[change.index]
    if (change.inheritFromPageId !== undefined && change.inheritFromPageId !== before?.id && change.inheritFromPageId !== after?.id) {
      throw new RangeError('PDF frame must come from an adjacent page')
    }
    // Univer FPdf.insertPage inherits the adjacent page. A caller naming a
    // reference page can choose either neighbor at the insertion boundary.
    const adjacent = before && change.inheritFromPageId === before.id ? before : after ?? before ?? firstPage
    const custom = change.width !== undefined || change.height !== undefined
    const basis = custom ? firstPage : adjacent
    const { width = basis.width, height = basis.height } = change
    assertPageSize(width, height)
    const blankFrameSourceIndex = custom ? undefined : adjacent.sourceIndex ?? adjacent.blankFrameSourceIndex
    const next = pages.slice()
    next.splice(change.index, 0, { id: change.id, sourceIndex: null, width, height, rotation: custom ? 0 : adjacent.rotation,
      ...(blankFrameSourceIndex === undefined ? {} : { blankFrameSourceIndex }) })
    return next
  }

  if (change.type === 'delete-many' || change.type === 'rotate-many' || change.type === 'reorder') {
    if (!Array.isArray(change.pageIds) || !change.pageIds.length || change.pageIds.length > pages.length) {
      throw new RangeError('Invalid PDF page selection')
    }
    const selection = new Set(change.pageIds)
    if (selection.size !== change.pageIds.length) throw new TypeError('Duplicate PDF page ID')
    for (const id of selection) {
      assertPageId(id)
      if (!byId.has(id)) throw new RangeError('PDF page does not exist')
    }
    if (change.type === 'delete-many') {
      if (selection.size === pages.length) throw new RangeError('Cannot delete the last PDF page')
      return pages.filter(page => !selection.has(page.id))
    }
    if (change.type === 'rotate-many') {
      assertRotationStep(change.degrees)
      return pages.map(page => selection.has(page.id) ? rotatedPage(page, change.degrees) : page)
    }
    if (selection.size !== pages.length) throw new RangeError('PDF page order must include every page')
    if (pages.every((page, index) => page.id === change.pageIds[index])) return pages
    return change.pageIds.map(id => byId.get(id)!)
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
      assertRotationStep(change.degrees)
      const next = pages.slice()
      next[index] = rotatedPage(page, change.degrees)
      return next
    }
    default:
      throw new TypeError('Unknown PDF page change')
  }
}
