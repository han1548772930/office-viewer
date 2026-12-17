import { DocBlockType, DocHostKind, DocNoteKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { documentModelForBlockHost } from '../services/document-block-host'
import { appendDocumentBlocks } from './document-block-layout'
import { advanceToDocumentFootnoteReference, documentFootnoteFrameColumns, type DocumentFootnoteReferenceFrame } from './document-footnote-frame'
import type { DocumentLayout, DocumentTextLayoutDisplay, LayoutAuxiliaryContent, LayoutMeasurer, LayoutNoteDecoration, LayoutPage } from './document-layout-types'
import { createDocumentFlowResult, documentNoteBodyDisplay, documentNoteContentFragments, positionDocumentNoteDecoration,
  translateDocumentNoteContent, type DocumentNoteDecorationLayout } from './document-note-layout-common'
import { DocumentSectionFlow, type DocumentFlowPageFrame } from './document-section-flow'
import { documentSectionColumns } from '../model/document-section-columns'

interface FootnoteSection { id: string; references: DocumentFootnoteReferenceFrame[] }
interface ContinuousFootnotePage {
  page: LayoutPage; sections: FootnoteSection[]; boundaries: ReadonlySet<string>; noteCount: number; referenceBottom: number
  position: 'pageBottom' | 'beneathText'
}
interface FootnoteBand {
  sectionId: string; firstNoteId: string; content: LayoutAuxiliaryContent[]; sourceY: number; height: number; separator?: LayoutNoteDecoration
  columns?: Array<{ index: number; x: number; width: number; sourceY: number; height: number; separator?: LayoutNoteDecoration; notice?: LayoutNoteDecoration; sourceNoteId: string; trailingNoteId: string }>
}
export interface ContinuousFootnoteLayout { plan: ContinuousFootnotePage; bands: FootnoteBand[]; height: number }
const EPSILON = 1e-6
const NO_ROOM = Symbol('continuous footnote page has no more frames')

/** Use physical references and rendered continuous breaks, including references
 * inside a body table or a block sibling. Repeated headers do not own a band. */
export function documentContinuousFootnotePages(model: DocumentModel, body: DocumentLayout,
  ordered: readonly DocumentFootnoteReferenceFrame[]): Map<number, ContinuousFootnotePage> {
  const continuous = new Set(model.blocks.filter(block => block.type === DocBlockType.SectionBreak && block.sectionBreak?.type === 'continuous').map(block => block.id))
  const starts = new Map<number, Set<string>>()
  for (const cut of body.sourceBreaks ?? []) if (cut.side === 'after' && cut.transition !== 'page' && continuous.has(cut.blockId)) {
    const ids = starts.get(cut.page) ?? new Set<string>(); ids.add(cut.blockId); starts.set(cut.page, ids)
  }
  const result = new Map<number, ContinuousFootnotePage>()
  if (!starts.size) return result
  const referencesByPage = new Map<number, DocumentFootnoteReferenceFrame[]>(), referenceBottoms = new Map<number, Map<string, number>>()
  for (const reference of ordered) if (starts.has(reference.page)) {
    const references = referencesByPage.get(reference.page) ?? []
    references.push(reference); referencesByPage.set(reference.page, references)
  }
  for (const line of body.lines) if (!line.repeatedHeader && referencesByPage.has(line.page)) {
    for (const { note } of line.glyphs) if (note?.role === 'reference' && note.noteKind === DocNoteKind.Footnote) {
      const bottoms = referenceBottoms.get(line.page) ?? new Map<string, number>()
      bottoms.set(note.noteId, Math.max(bottoms.get(note.noteId) ?? 0, line.y + line.height)); referenceBottoms.set(line.page, bottoms)
    }
  }
  for (const page of body.pages) {
    const references = referencesByPage.get(page.index), bottoms = referenceBottoms.get(page.index)
    if (!references || references.length < 2 || !bottoms) continue
    const position = references[0]!.label.settings.position
    if (position !== 'pageBottom' && position !== 'beneathText') continue
    const bySection = new Map<string, DocumentFootnoteReferenceFrame[]>()
    let referenceBottom = page.content.y, eligible = true
    for (const reference of references) {
      const { label } = reference
      const bottom = bottoms.get(label.reference.note.id)
      if (label.reference.host || bottom === undefined || label.settings.position !== position) { eligible = false; break }
      const id = label.reference.sectionId, members = bySection.get(id) ?? []
      members.push(reference); bySection.set(id, members); referenceBottom = Math.max(referenceBottom, bottom)
    }
    if (!eligible || bySection.size < 2) continue
    const order = [...new Set(page.sections.map(section => section.sectionId))], sectionOrder = order.filter(id => bySection.has(id))
    if (sectionOrder.length !== bySection.size) continue
    const boundaries = order.slice(order.indexOf(sectionOrder[0]!) + 1, order.indexOf(sectionOrder.at(-1)!) + 1)
    if (!boundaries.every(id => starts.get(page.index)?.has(id))) continue
    result.set(page.index, { page, sections: sectionOrder.map(id => ({ id, references: bySection.get(id)! })), boundaries: new Set(boundaries),
      noteCount: references.length, referenceBottom, position })
  }
  return result
}

/** SDK 9.4.0 (web-comp 99dbe255893b82fba46b82b337c571eb7d41f668),
 * sdkjs/word/sdk-all.js:10156,10546-10547,12700-12702: capacity belongs to
 * the column that lays out the note; failure rolls back the source line.
 * The SDK takes a new page at 10564 when footnotes are present. Our ordinary
 * continuous bands may share the page when all source fits; a failed trial
 * keeps that page-break fallback without changing the authored section type. */
export function layoutContinuousFootnotePage(model: DocumentModel, plan: ContinuousFootnotePage, measurer: LayoutMeasurer,
  display: DocumentTextLayoutDisplay, decorations: DocumentNoteDecorationLayout, bodyCapacity: number
): { layout: ContinuousFootnoteLayout } | { splitAt: string } | undefined {
  const { page, sections } = plan, bands: FootnoteBand[] = []
  const limit = page.content.y + page.content.height - plan.referenceBottom
  const split = (index: number) => ({ splitAt: sections[Math.max(1, index)]!.id })
  if (sections.some(({ references }) => references.some(({ label }) => label.settings.columnCount !== references[0]!.label.settings.columnCount))) return undefined
  const scoped: DocumentModel = { ...model, blocks: [], sectionHeaderFooters: undefined, footnotes: undefined, endnotes: undefined }
  let height = 0
  for (const [index, { id, references }] of sections.entries()) {
    const first = references[0]!.label, frameColumns = documentFootnoteFrameColumns(model, first, page, page.index)
    const geometry = documentSectionColumns(frameColumns, page.content.width), columnMode = geometry.length > 1
    const separator = columnMode ? undefined : decorations.measure('footnote', 'separator', page.content.width, id), prefix = separator?.height ?? 0
    let prefixes = columnMode ? geometry.map(column => decorations.measure('footnote', 'separator', column.width, id)?.height ?? 0) : undefined
    let suffixes = geometry.map(() => 0)
    const room = limit - height - prefix, seen = new Set<string>()
    if (room <= EPSILON) return split(index)
    let accepted = false
    // Actual first/last fragments determine each column's decoration. Reflow
    // the same source band before publication; a cycle falls back to the real
    // section boundary without changing or clipping authored note content.
    for (let attempt = 0; attempt < 128 && !accepted; attempt++) {
      if (prefixes?.some((value, index) => room - value - suffixes[index]! <= EPSILON)) return split(index)
      const signature = JSON.stringify([prefixes, suffixes])
      if (seen.has(signature)) return split(index)
      seen.add(signature)
      const content = { ...page.content, y: page.content.y + prefix, height: room }
      const frame: DocumentFlowPageFrame = { ...page, content, maximumContentHeight: page.content.height - prefix,
        ...frameColumns, ...(prefixes ? { columnTopOffsets: prefixes, columnHeights: prefixes.map((value, index) => room - value - suffixes[index]!),
          maximumColumnContentHeights: prefixes.map((value, index) => page.content.height - value - suffixes[index]!) } : {}) }
      const flow = new DocumentSectionFlow(scoped, { paragraphSpacingHost: 'auxiliary', pageFrame: local => {
        if (local) throw NO_ROOM
        return frame
      } })
      const fragments: LayoutAuxiliaryContent[] = []
      try {
        for (const reference of references) {
          const { label } = reference
          advanceToDocumentFootnoteReference(flow, reference)
          const blocks = documentModelForBlockHost(model, { kind: 'note', noteKind: 'footnote', noteId: label.reference.note.id }).blocks
          const note = createDocumentFlowResult(flow)
          appendDocumentBlocks(blocks, flow, note, measurer, { textDisplay: documentNoteBodyDisplay(model, label, display) })
          fragments.push(...documentNoteContentFragments(note, flow, label))
        }
      } catch (error) { if (error === NO_ROOM) return split(index); throw error }
      if (!fragments.length) return undefined
      let columns: FootnoteBand['columns']
      if (columnMode) {
        const nextPrefixes = geometry.map(() => 0), nextSuffixes = geometry.map(() => 0)
        columns = flow.section.columns.filter(column => fragments.some(fragment => fragment.columns?.[0]?.index === column.index)).map(column => {
          const members = fragments.filter(fragment => fragment.columns?.[0]?.index === column.index)
          const firstContent = members[0]!, lastContent = members.at(-1)!
          const actualSeparator = decorations.measure('footnote', firstContent.continuedBefore ? 'continuationSeparator' : 'separator', column.width, id)
          const notice = lastContent.continuedAfter ? decorations.measure('footnote', 'continuationNotice', column.width, id) : undefined
          nextPrefixes[column.index] = actualSeparator?.height ?? 0; nextSuffixes[column.index] = notice?.height ?? 0
          return { index: column.index, x: column.x, width: column.width, sourceY: column.y,
            height: column.usedHeight + nextPrefixes[column.index]! + nextSuffixes[column.index]!, separator: actualSeparator, notice,
            sourceNoteId: firstContent.host.kind === DocHostKind.Note ? firstContent.host.noteId : first.reference.note.id,
            trailingNoteId: lastContent.host.kind === DocHostKind.Note ? lastContent.host.noteId : first.reference.note.id }
        })
        if (nextPrefixes.some((value, index) => Math.abs(value - prefixes![index]!) > EPSILON)
          || nextSuffixes.some((value, index) => Math.abs(value - suffixes[index]!) > EPSILON)) {
          prefixes = nextPrefixes; suffixes = nextSuffixes; continue
        }
      }
      const used = columns ? Math.max(0, ...columns.map(column => column.height))
        : Math.max(0, ...flow.page.sections.map(section => section.y - content.y + section.usedHeight),
          ...fragments.map(fragment => fragment.y - content.y + fragment.height))
      if (used > room + EPSILON) return split(index)
      bands.push({ sectionId: id, firstNoteId: first.reference.note.id, content: fragments, sourceY: content.y, height: used, separator, columns })
      height += prefix + used; accepted = true
    }
    if (!accepted) return split(index)
  }
  const bodyBottom = Math.max(page.content.y, ...page.sections.map(section => section.y + section.usedHeight))
  // Trailing body rows may move after the first reservation. If the reservation
  // was already applied and they still overrun it, this page cannot be shared.
  if (height <= page.content.height - bodyCapacity + EPSILON
    && bodyBottom > page.content.y + page.content.height - height + EPSILON) return split(1)
  return { layout: { plan, bands, height } }
}

/** Publish only after all bands fit: no note is clipped to make room for another. */
export function publishContinuousFootnotePage(layout: ContinuousFootnoteLayout, result: DocumentLayout): void {
  const { plan: { page, position }, bands, height } = layout
  const bottomTop = page.content.y + page.content.height - height
  const bodyBottom = Math.max(page.content.y, ...page.sections.map(section => section.y + section.usedHeight))
  let top = position === 'beneathText' ? Math.min(bodyBottom, bottomTop) : bottomTop
  for (const { sectionId, firstNoteId, content, sourceY, height, separator, columns } of bands) {
    if (columns) {
      for (const column of columns) {
        const base = position === 'pageBottom' ? top + height - column.height : top
        const prefix = column.separator?.height ?? 0, y = base + prefix
        if (column.separator) result.noteDecorations!.push(positionDocumentNoteDecoration({ ...column.separator, sourceNoteId: column.sourceNoteId },
          { ...page, sectionId }, column.x, base))
        const bounds = { x: column.x, y, width: column.width, height: Math.max(0, column.height - prefix - (column.notice?.height ?? 0)) }
        if (column.notice) result.noteDecorations!.push(positionDocumentNoteDecoration({ ...column.notice, sourceNoteId: column.trailingNoteId },
          { ...page, sectionId }, column.x, y + bounds.height))
        for (const fragment of content.filter(fragment => fragment.columns?.[0]?.index === column.index)) {
          const positioned = translateDocumentNoteContent(fragment, y - column.sourceY, bounds)
          positioned.columns = positioned.columns?.map(value => ({ ...value, height: Math.min(value.height, bounds.height) }))
          result.auxiliaryContent!.push(positioned)
        }
      }
      top += height
      continue
    }
    if (separator) {
      result.noteDecorations!.push(positionDocumentNoteDecoration({ ...separator, sourceNoteId: firstNoteId }, { ...page, sectionId }, page.content.x, top))
      top += separator.height
    }
    const bounds = { x: page.content.x, y: top, width: page.content.width, height }
    for (const fragment of content) {
      const positioned = translateDocumentNoteContent(fragment, top - sourceY, bounds)
      positioned.columns = positioned.columns?.map(column => ({ ...column, height: Math.min(column.height, top + height - column.y) }))
      result.auxiliaryContent!.push(positioned)
    }
    top += height
  }
}
