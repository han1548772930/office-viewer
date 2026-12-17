import { DocHostKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { documentModelForBlockHost } from '../services/document-block-host'
import { documentEffectiveSectionSetup } from '../services/document-settings'
import type { DocumentNoteLabel } from '../notes/document-note-numbering'
import type { DocumentNoteDecorationKind } from '../notes/document-note-decorations'
import { appendDocumentBlocks } from './document-block-layout'
import { DocumentSectionFlow, type DocumentFlowPageFrame, type DocumentSectionFlowOptions } from './document-section-flow'
import { DocumentNoteStoryPagination } from './document-note-story-pagination'
import { advanceToDocumentFootnoteReference, documentFootnoteFrameColumns, type DocumentFootnoteReferenceFrame } from './document-footnote-frame'
import { DocumentNoteFrameProvider } from './document-note-frame-provider'
import { createDocumentFlowResult, documentNoteBodyDisplay, documentNoteContentFragments, translateDocumentNoteContent,
  translateDocumentNoteDecoration, type DocumentNoteDecorationLayout } from './document-note-layout-common'
import type { DocumentFootnoteLayoutResult } from './document-footnote-layout'
import type { DocumentLayout, DocumentTextLayoutDisplay, LayoutAuxiliaryContent, LayoutMeasurer, LayoutPage } from './document-layout-types'
import { DocumentLayoutReplayJournal } from './document-layout-replay-journal'
import { publishDocumentFootnoteStoryColumns } from './document-footnote-column-publication'

export interface FootnoteStoryFrame { physical: LayoutPage; frame: DocumentFlowPageFrame; minimumBody: number }
export interface FootnoteStoryPublication {
  flow: DocumentSectionFlow; frames: ReadonlyMap<number, FootnoteStoryFrame>; first: DocumentNoteLabel
  content: readonly LayoutAuxiliaryContent[]; decorations: DocumentLayout; pagination: DocumentNoteStoryPagination
}
interface FootnoteStoryStream extends FootnoteStoryPublication {
  content: LayoutAuxiliaryContent[]; rawNotes: DocumentLayout[]
  sourceNote: { id: string }
  journal: DocumentLayoutReplayJournal
}

export function appendFootnoteStoryDecoration(decorations: DocumentNoteDecorationLayout, flow: DocumentSectionFlow,
  result: DocumentLayout, key: DocumentNoteDecorationKind, sourceNoteId: string) {
  return decorations.append(flow, result, 'footnote', key, flow.page.sectionId, sourceNoteId)
}

/** Oversized separator/notice stories consume the actual shared block flow; no measured tail is discarded. */
export function layoutDocumentPaginatedFootnotes(model: DocumentModel, bodyFlow: DocumentSectionFlow, result: DocumentLayout,
  measurer: LayoutMeasurer, labels: ReadonlyMap<string, DocumentNoteLabel>, display: DocumentTextLayoutDisplay,
  ordered: readonly DocumentFootnoteReferenceFrame[], minimumBody: ReadonlyMap<number, number>,
  decorations: DocumentNoteDecorationLayout): DocumentFootnoteLayoutResult {
  const output: DocumentFootnoteLayoutResult = { reservations: new Map(), noticePages: new Set(), separatorKinds: new Map() }
  const streams: FootnoteStoryStream[] = []
  let current: FootnoteStoryStream | undefined
  for (const reference of ordered) {
    const { label, page: referencePage } = reference
    if (!current || referencePage > current.flow.page.index) {
      const section = documentEffectiveSectionSetup(model, label.reference.sectionId)
      const provider = new DocumentNoteFrameProvider<FootnoteStoryFrame>(bodyFlow, referencePage, page => {
        const body = Math.min(Math.max(0, page.content.height - 1), minimumBody.get(page.index) ?? 0)
        const prepared: DocumentFlowPageFrame = { ...page, content: { ...page.content, height: Math.max(0, page.content.height - body) },
          ...documentFootnoteFrameColumns(model, label, page, referencePage), maximumContentHeight: page.content.height }
        return { physical: page, frame: prepared, minimumBody: body }
      })
      const rawNotes: DocumentLayout[] = []
      const scoped: DocumentModel = { ...model, blocks: [], sectionSetup: { columnCount: section.columnCount, columnGap: section.columnGap, columnProperties: section.columns },
        sectionHeaderFooters: undefined, footnotes: undefined, endnotes: undefined }
      let pagination: DocumentNoteStoryPagination | undefined
      const sourceNote = { id: label.reference.note.id }
      const options: DocumentSectionFlowOptions = { pageFrame: local => provider.read(local), previewPageFrame: local => provider.preview(local), paragraphSpacingHost: 'auxiliary',
        previewPageFrameSequence: () => { const sequence = provider.previewSequence(); return local => sequence(local)?.frame },
        beforePageOverflow: target => pagination?.beforePageOverflow(target), onPageStart: target => pagination?.onPageStart(target),
        beforeColumnOverflow: target => pagination?.beforePageOverflow(target), onColumnStart: target => pagination?.onPageStart(target),
        previewNextFrame: (target, request) => pagination?.previewNextFrame(target, request, (branch, key) =>
          appendFootnoteStoryDecoration(decorations, branch, createDocumentFlowResult(branch), key, sourceNote.id)),
      }
      const flow = new DocumentSectionFlow(scoped, options)
      const decorationResults = createDocumentFlowResult(flow)
      pagination = new DocumentNoteStoryPagination(rawNotes, (target, key) =>
        appendFootnoteStoryDecoration(decorations, target, decorationResults, key, sourceNote.id), true)
      options.checkpoint = () => pagination?.checkpoint(decorationResults)
      const content: LayoutAuxiliaryContent[] = [], journal = new DocumentLayoutReplayJournal(flow, [decorationResults], () => {
        const source = sourceNote.id
        return () => { rawNotes.length = 0; content.length = 0; sourceNote.id = source }
      })
      current = { flow, frames: provider.frames, first: label, rawNotes, content, decorations: decorationResults, pagination, sourceNote, journal }
      streams.push(current)
      journal.append(() => { advanceToDocumentFootnoteReference(flow, reference); pagination!.appendInitialSeparator(flow) })
    }
    const scoped = documentModelForBlockHost(model, { kind: 'note', noteKind: 'footnote', noteId: label.reference.note.id })
    const stream = current
    stream.journal.append(() => {
      stream.sourceNote.id = label.reference.note.id
      stream.pagination.advanceToNextNote(stream.flow, () => advanceToDocumentFootnoteReference(stream.flow, reference))
      const note = createDocumentFlowResult(stream.flow)
      // Register before append so a notice sees this source's real progress.
      stream.rawNotes.push(note)
      appendDocumentBlocks(scoped.blocks, stream.flow, note, measurer, { textDisplay: documentNoteBodyDisplay(model, label, display) })
      stream.content.push(...documentNoteContentFragments(note, stream.flow, label))
    })
  }
  for (const stream of streams) publishDocumentFootnoteStoryPages(stream, result, labels, output)
  result.diagnostics ??= []
  result.diagnostics.push({ code: 'DOCUMENT_NOTE_DECORATION_PAGINATED', noteKind: 'footnote',
    message: '超页脚注分隔故事按真实块流跨页显示；最终 Office 续页位置尚待文件样本验收。' })
  return output
}

/** Shared publication for a full story stream or the committed suffix of a
 * bounded stream. Geometry, bottom placement and ownership use one formula. */
export function publishDocumentFootnoteStoryPages(stream: FootnoteStoryPublication, result: DocumentLayout,
  labels: ReadonlyMap<string, DocumentNoteLabel>, output: DocumentFootnoteLayoutResult, firstPage = 0): void {
  const decorationContent = stream.decorations.noteDecorations ?? []
  const pages = [...new Set([...stream.content.map(content => content.page), ...decorationContent.map(content => content.page)])]
    .filter(page => page >= firstPage).sort((a, b) => a - b)
  for (const pageIndex of pages) {
    const prepared = stream.frames.get(pageIndex)!, page = prepared.physical
    const content = stream.content.filter(content => content.page === pageIndex), decorationFragments = decorationContent.filter(content => content.page === pageIndex)
    const local = stream.flow.pages.find(page => page.index === pageIndex)!
    if (publishDocumentFootnoteStoryColumns(page, local, content, decorationFragments, prepared.minimumBody,
      stream.first, labels, result, output)) continue
    const used = Math.max(0, ...local.sections.map(section => section.y + section.usedHeight - prepared.frame.content.y))
    const reservation = Math.max(0, Math.min(page.content.height - prepared.minimumBody, used))
    output.reservations.set(pageIndex, reservation)
    const first = content[0], position = first?.host.kind === DocHostKind.Note
      ? labels.get(`footnote:${first.host.noteId}`)?.settings.position ?? stream.first.settings.position : stream.first.settings.position
    const bodyBottom = Math.max(page.content.y, ...page.sections.map(section => section.y + section.usedHeight))
    const bottomTop = page.content.y + page.content.height - reservation
    const top = position === 'beneathText' ? Math.min(bodyBottom, bottomTop) : bottomTop
    const dy = top - prepared.frame.content.y, bounds = { x: page.content.x, y: top, width: page.content.width, height: reservation }
    result.auxiliaryContent!.push(...content.map(content => translateDocumentNoteContent(content, dy, bounds)))
    result.noteDecorations!.push(...decorationFragments.map(content => translateDocumentNoteDecoration(content, dy, bounds)))
    if (used > reservation + 1e-6 && [...content, ...decorationFragments].some(content => content.lines.some(line =>
      line.y + line.height > prepared.frame.content.y + prepared.frame.content.height + 1e-6))) {
      result.diagnostics ??= []
      result.diagnostics.push({ code: 'DOCUMENT_NOTE_OVERSIZE', message: '注释故事中有单个不可拆内容超过物理页可用高度；源数据和完整排版对象已保留。', noteKind: 'footnote',
        noteId: first?.host.kind === DocHostKind.Note ? first.host.noteId : undefined })
    }
  }
  for (const page of stream.pagination.noticePages) output.noticePages.add(page)
  for (const [page, kind] of stream.pagination.separatorKinds) output.separatorKinds.set(page, kind)
}
