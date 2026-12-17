import { DocHostKind, DocWrapStyle } from '../../../domain/document-kinds'
import { targetKey, type DocumentPoint } from '../model/document-model'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { hitDocumentListMarker } from './document-list-marker-hit'
import { hitTestDocumentTableTouch } from './document-table-touch-hit'
import { hitTestDocumentTable } from './document-table-interaction'
import { hitTestDocument } from './document-layout'
import { intersectTableRect } from './document-table-measurement'
import { documentNoteBlockLabels, documentNoteLabelClip, documentNoteLabelImageId } from './document-note-image-label'
import { documentPageAtPoint } from './document-viewport'
import { documentImageContainsPoint } from './document-image-layout'
import type { DocumentLayout, LayoutImage, LayoutNoteGlyphAddress, LayoutRect } from './document-layout-types'

export interface DocumentNoteGlyphHit extends LayoutNoteGlyphAddress { page: number; rect: LayoutRect }
export interface DocumentNoteRegionHit { host: Extract<DocumentAuxiliaryBlockHost, { kind: 'note' }>; page: number; point?: DocumentPoint }

const contains = (rect: LayoutRect, x: number, y: number) => rect.width > 0 && rect.height > 0
  && x >= rect.x && x <= rect.x + rect.width && y >= rect.y && y <= rect.y + rect.height

/** Only actual visible glyphs are navigation targets; decoration stories are excluded. */
export function hitTestDocumentNoteGlyph(layout: DocumentLayout, x: number, y: number,
  visibleImage?: (id: string) => boolean): DocumentNoteGlyphHit | undefined {
  const page = documentPageAtPoint(layout.pages, x, y)
  if (!page || page.isParityBlank) return undefined
  // document-scene paints foreground images after the body and all note
  // markers. Non-selectable images still obscure text underneath them.
  const covers = (image: LayoutImage) => image.page === page.index && image.wrappingStyle === DocWrapStyle.InFrontOfText
    && visibleImage?.(image.blockId) !== false && documentImageContainsPoint(image, x, y)
  if (layout.pageContent[page.index]?.images?.some(covers)
    || layout.auxiliaryContent?.some(content => content.page === page.index && content.images?.some(covers))) return
  const lines = [...(layout.pageContent[page.index]?.lines ?? []),
    ...(layout.auxiliaryContent ?? []).filter(content => content.page === page.index).flatMap(content => content.lines),
    ...(layout.pageHeaderFooters[page.index]?.headerLayoutLines ?? []), ...(layout.pageHeaderFooters[page.index]?.footerLayoutLines ?? [])]
  for (const line of lines) for (const glyph of line.glyphs) {
    if (!glyph.note) continue
    const clip = line.clip ? intersectTableRect(line.clip, page) : page
    const rect = intersectTableRect(glyph, clip)
    if (contains(rect, x, y)) return { ...glyph.note, page: page.index, rect }
  }
  for (const content of layout.auxiliaryContent ?? []) {
    if (content.page !== page.index || content.host.kind !== DocHostKind.Note) continue
    for (const item of [...content.images, ...content.dividers, ...(content.sourceBreaks ?? [])]) {
      if (!item.noteBodyLabel) continue
      const imageId = documentNoteLabelImageId(item)
      if (imageId && visibleImage && !visibleImage(imageId)) continue
      const clip = documentNoteLabelClip(item, item.clip ? intersectTableRect(item.clip, page) : page)
      for (const { glyph } of documentNoteBlockLabels(item)) {
        if (!glyph.note || glyph.note.noteId !== content.host.noteId || glyph.note.noteKind !== content.host.noteKind) continue
        const rect = intersectTableRect(glyph, clip)
        if (contains(rect, x, y)) return { ...glyph.note, page: page.index, rect }
      }
    }
  }
  return undefined
}

/** Route a real note column before ordinary body hit-testing can choose a nearby line. */
export function documentNoteFragmentAtPoint(layout: DocumentLayout, x: number, y: number):
  { region: DocumentNoteRegionHit; fragment: DocumentLayout } | undefined {
  const page = documentPageAtPoint(layout.pages, x, y)
  if (!page || page.isParityBlank || !contains(page.content, x, y)) return undefined
  for (const content of layout.auxiliaryContent ?? []) {
    if (content.host.kind !== DocHostKind.Note || content.page !== page.index || !contains(content, x, y)) continue
    const column = content.columns?.find(column => contains(column, x, y))
    if (content.columns?.length && !column) continue
    // A separator, image or an empty continuation may have no editable line.
    // Never borrow the nearest caret from another fragment of the same note.
    const inColumn = <T extends { column?: number }>(items: T[]) => !column || (content.columns?.length ?? 0) <= 1
      ? items : items.filter(item => (item.column ?? 0) === column.index)
    const local = { lines: inColumn(content.lines), cells: inColumn(content.cells), images: inColumn(content.images),
      dividers: inColumn(content.dividers), columnSeparators: [] }
    const structures = { tableFragments: inColumn(content.tableFragments),
      sourceBreaks: content.sourceBreaks && inColumn(content.sourceBreaks),
      structureFragments: content.structureFragments && inColumn(content.structureFragments),
      containers: content.containers && inColumn(content.containers) }
    const bounds = column ? intersectTableRect(content, column) : content
    const scoped = { ...content, ...bounds, ...local, ...structures, columns: column ? [column] : content.columns }
    const pageContent: DocumentLayout['pageContent'] = []
    pageContent[page.index] = local
    const fragment: DocumentLayout = { ...layout, ...local, ...structures, pageContent, headings: [], pageHeaderFooters: [],
      auxiliaryContent: [scoped], noteDecorations: [] }
    return { fragment, region: { host: { ...content.host }, page: content.page,
      point: local.lines.length ? hitTestDocument(fragment, x, y) : undefined } }
  }
  return undefined
}

export function hitTestDocumentNoteRegion(layout: DocumentLayout, x: number, y: number): DocumentNoteRegionHit | undefined {
  return documentNoteFragmentAtPoint(layout, x, y)?.region
}

/** Dragging outside the active note retains the last endpoint, even when another
 * fragment has a nearby line. Table selection still sees local empty cells. */
export function activeDocumentNoteFragment(layout: DocumentLayout, host: DocumentAuxiliaryBlockHost, x: number, y: number) {
  const hit = documentNoteFragmentAtPoint(layout, x, y)
  return hit && sameDocumentBlockHost(host, hit.region.host) ? hit : undefined
}

export function hitTestDocumentNoteDecoration(layout: DocumentLayout, x: number, y: number): boolean {
  return (layout.noteDecorations ?? []).some(content => {
    const page = layout.pages[content.page]
    return !!page && !page.isParityBlank && contains(intersectTableRect(content, page.content), x, y)
  })
}

/** Resolve only the pointed note slice. Text in ordinary table cells keeps
 * its normal caret navigation. Empty slices and repeat headers select cells. */
export function documentNoteControlAtPoint(layout: DocumentLayout, x: number, y: number,
  mode: 'context' | 'desktop' | 'touch' = 'context') {
  const hit = documentNoteFragmentAtPoint(layout, x, y)
  if (!hit) return
  const { fragment, region } = hit
  const cellHit = mode === 'touch' ? hitTestDocumentTableTouch(fragment, { x, y }) : hitTestDocumentTable(fragment, x, y)
  const ownsLine = (line: DocumentLayout['lines'][number]) => !line.repeatedHeader && (!cellHit
    ? line.tableCellId === undefined
    : !cellHit.fragment.repeatedHeader && !cellHit.cell.repeatedHeader && line.tableCellId === cellHit.cell.cellId
      && line.page === cellHit.cell.page && line.column === cellHit.cell.column && line.sectionId === cellHit.cell.sectionId
      && line.sectionFragment === cellHit.cell.sectionFragment && sameDocumentBlockHost(line.host, cellHit.cell.host))
  const marker = mode !== 'touch' && hitDocumentListMarker({ lines: fragment.lines.filter(ownsLine) }, x, y)
  if (marker) {
    const key = JSON.stringify(['marker', marker.page, marker.sectionId, marker.sectionFragment, marker.column,
      marker.tableCellId, marker.fragmentIndex, targetKey(marker.target), marker.start])
    return { kind: 'marker' as const, key, host: region.host,
      point: { ...marker.target, offset: marker.start, pageAffinity: marker.page } }
  }
  if (!cellHit || mode === 'context' && region.point) return
  const { cell, fragment: table } = cellHit
  const point = !table.repeatedHeader && !cell.repeatedHeader && region.point && fragment.lines.some(line =>
    ownsLine(line) && targetKey(line.target) === targetKey(region.point!))
    ? region.point : undefined
  const key = JSON.stringify(['table', mode, table.page, table.sectionId, table.sectionFragment, table.column,
    table.tableId, table.depth, table.sourceStart, table.sourceEnd, table.repeatedHeader, cell.cellId, cell.row, cell.columnIndex,
    cell.x, cell.y, cell.width, cell.height, point && targetKey(point), point?.offset])
  return { kind: 'table' as const, key, host: region.host, cellHit, point }
}
