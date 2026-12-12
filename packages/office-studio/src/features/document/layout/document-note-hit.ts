import type { DocumentPoint } from '../model/document-model'
import type { DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { hitTestDocument } from './document-layout'
import { intersectTableRect } from './document-table-measurement'
import { documentPageAtPoint } from './document-viewport'
import type { DocumentLayout, LayoutNoteGlyphAddress, LayoutRect } from './document-layout-types'

export interface DocumentNoteGlyphHit extends LayoutNoteGlyphAddress { page: number; rect: LayoutRect }
export interface DocumentNoteRegionHit { host: Extract<DocumentAuxiliaryBlockHost, { kind: 'note' }>; page: number; point?: DocumentPoint }

const contains = (rect: LayoutRect, x: number, y: number) => rect.width > 0 && rect.height > 0
  && x >= rect.x && x <= rect.x + rect.width && y >= rect.y && y <= rect.y + rect.height

/** Only actual visible glyphs are navigation targets; decoration stories are excluded. */
export function hitTestDocumentNoteGlyph(layout: DocumentLayout, x: number, y: number): DocumentNoteGlyphHit | undefined {
  const page = documentPageAtPoint(layout.pages, x, y)
  if (!page || page.isParityBlank) return undefined
  const lines = [...(layout.pageContent[page.index]?.lines ?? []),
    ...(layout.auxiliaryContent ?? []).filter(content => content.page === page.index).flatMap(content => content.lines),
    ...(layout.pageHeaderFooters[page.index]?.headerLayoutLines ?? []), ...(layout.pageHeaderFooters[page.index]?.footerLayoutLines ?? [])]
  for (const line of lines) for (const glyph of line.glyphs) {
    if (!glyph.note) continue
    const clip = line.clip ? intersectTableRect(line.clip, page) : page
    const rect = intersectTableRect(glyph, clip)
    if (contains(rect, x, y)) return { ...glyph.note, page: page.index, rect }
  }
  return undefined
}

/** Route a real note column before ordinary body hit-testing can choose a nearby line. */
export function hitTestDocumentNoteRegion(layout: DocumentLayout, x: number, y: number): DocumentNoteRegionHit | undefined {
  const page = documentPageAtPoint(layout.pages, x, y)
  if (!page || page.isParityBlank || !contains(page.content, x, y)) return undefined
  for (const content of layout.auxiliaryContent ?? []) {
    if (content.host.kind !== 'note' || content.page !== page.index || !contains(content, x, y)) continue
    const column = content.columns?.find(column => contains(column, x, y))
    if (content.columns?.length && !column) continue
    // A separator, image or an empty continuation may have no editable line.
    // Never borrow the nearest caret from another fragment of the same note.
    const inColumn = <T extends { column?: number }>(items: T[]) => !column || (content.columns?.length ?? 0) <= 1
      ? items : items.filter(item => (item.column ?? 0) === column.index)
    const lines = inColumn(content.lines), cells = inColumn(content.cells)
    const pageContent: DocumentLayout['pageContent'] = []
    pageContent[page.index] = { lines, cells, images: content.images, dividers: content.dividers, columnSeparators: [] }
    const fragment: DocumentLayout = { ...layout, ...pageContent[page.index]!, lines, cells, pageContent,
      auxiliaryContent: [content], noteDecorations: [], tableFragments: inColumn(content.tableFragments),
      sourceBreaks: content.sourceBreaks, structureFragments: content.structureFragments, containers: content.containers }
    return { host: { ...content.host }, page: content.page,
      point: lines.length ? hitTestDocument(fragment, x, y) : undefined }
  }
  return undefined
}

export function hitTestDocumentNoteDecoration(layout: DocumentLayout, x: number, y: number): boolean {
  return (layout.noteDecorations ?? []).some(content => {
    const page = layout.pages[content.page]
    return !!page && !page.isParityBlank && contains(intersectTableRect(content, page.content), x, y)
  })
}
