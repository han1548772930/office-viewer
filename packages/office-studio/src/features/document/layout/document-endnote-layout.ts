import { DocHostKind, DocNoteKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { documentModelForBlockHost } from '../services/document-block-host'
import { documentSectionIds } from '../services/section-header-footer'
import { documentSectionSuppressesEndnotes } from '../notes/document-note-settings'
import type { DocumentNoteLabel } from '../notes/document-note-numbering'
import { appendDocumentBlocks } from './document-block-layout'
import { DocumentNoteStoryPagination } from './document-note-story-pagination'
import { createDocumentFlowResult, documentNoteBodyDisplay, documentNoteContentFragments, documentNoteFirstHeight,
  positionDocumentNoteDecoration, type DocumentNoteDecorationLayout } from './document-note-layout-common'
import type { DocumentSectionFlow, DocumentAuxiliaryFlowSegment } from './document-section-flow'
import type { DocumentLayout, DocumentTextLayoutDisplay, LayoutMeasurer, LayoutPage } from './document-layout-types'
import { DocumentLayoutReplayJournal } from './document-layout-replay-journal'

/** Endnote stories occupy the same physical flow that later sections and body text use. */
export class DocumentEndnoteLayout {
  readonly noticePages = new Set<number>()
  private readonly placed = new Set<string>()
  private readonly sections: string[]
  private readonly model: DocumentModel;
  private readonly measurer: LayoutMeasurer;
  private readonly labels: ReadonlyMap<string, DocumentNoteLabel>;
  private readonly display: DocumentTextLayoutDisplay;
  private readonly decorations: DocumentNoteDecorationLayout;
  private readonly reservedNoticePages: ReadonlySet<number>;
  private readonly referencePages: ReadonlyMap<string, number>;
  constructor(model: DocumentModel, measurer: LayoutMeasurer,
    labels: ReadonlyMap<string, DocumentNoteLabel>, display: DocumentTextLayoutDisplay,
    decorations: DocumentNoteDecorationLayout, reservedNoticePages: ReadonlySet<number>,
    referencePages: ReadonlyMap<string, number> = new Map()) {
    this.model = model; this.measurer = measurer; this.labels = labels; this.display = display; this.decorations = decorations; this.reservedNoticePages = reservedNoticePages; this.referencePages = referencePages;

    this.sections = documentSectionIds(model)
  }

  /** Section publication belongs to the same derived transaction as body
   * pagination and column balancing. Source note models are never copied. */
  checkpoint(): () => void {
    const placed = [...this.placed], noticePages = [...this.noticePages]
    return () => {
      this.placed.clear(); for (const id of placed) this.placed.add(id)
      this.noticePages.clear(); for (const page of noticePages) this.noticePages.add(page)
    }
  }

  finishSection(flow: DocumentSectionFlow, result: DocumentLayout, sectionId: string, final: boolean): void {
    const sectionIndex = this.sections.indexOf(sectionId)
    const references = [...this.labels.values()].filter(label => label.reference.kind === DocNoteKind.Endnote && !this.placed.has(label.reference.note.id)
      && (!label.reference.host || this.referencePages.has(`endnote:${label.reference.note.id}`))
      && (final || label.settings.position === 'sectEnd' && !documentSectionSuppressesEndnotes(this.model, sectionId)
        && this.sections.indexOf(label.reference.sectionId) <= sectionIndex))
    if (!references.length) return
    // ONLYOFFICE sdkjs 9d213886, word/Editor/Document.js:3664 passes the actual
    // section column bounds to the endnotes controller, including continuation.
    const columns = flow.section.columns.length > 1
    const needsDecorationPagination = this.decorations.requiresPagination('endnote', columns ? flow.column.width : flow.page.content.width,
      sectionId, flow.fullPageContentHeight)
    if (columns || needsDecorationPagination) {
      this.finishPaginatedSection(flow, result, sectionId, references, columns)
      if (needsDecorationPagination) {
        result.diagnostics ??= []
        result.diagnostics.push({ code: 'DOCUMENT_NOTE_DECORATION_PAGINATED', noteKind: 'endnote',
          message: '超页尾注分隔故事按真实块流跨页显示；最终 Office 续页位置尚待文件样本验收。' })
      }
      return
    }
    const separatorPages = new Set<number>(), groupPages = new Set<number>(), prefix = new Map<number, number>(), rawNotes: DocumentLayout[] = []
    let firstPage: number | undefined, storyStartPage: number | undefined, sourceNoteId = references[0]!.reference.note.id
    const measure = (page: LayoutPage, key: 'separator' | 'continuationSeparator' | 'continuationNotice') =>
      this.decorations.measure('endnote', key, page.content.width, sectionId)
    const requiresStory = (page: LayoutPage) => this.decorations.requiresPagination('endnote', page.content.width, sectionId, flow.pageContentCapacity(page))
    const pagination = new DocumentNoteStoryPagination(rawNotes, (target, key) =>
      this.decorations.append(target, result, 'endnote', key, sectionId, sourceNoteId))
    const segment: DocumentAuxiliaryFlowSegment = {
      reservedBottom: page => storyStartPage === undefined && !requiresStory(page) && this.reservedNoticePages.has(page.index)
        ? measure(page, 'continuationNotice')?.height ?? 0 : 0,
      prefixHeight: page => prefix.get(page.index) ?? 0,
    }
    flow.beginAuxiliarySegment(segment)
    const firstDisplay = documentNoteBodyDisplay(this.model, references[0]!, this.display)
    const measureOpening = () => {
      const frame = flow.currentParagraphFrame()
      // An oversized decoration has its own source cursor and pagination.
      if (requiresStory(frame.page)) return 1
      const prefixHeight = measure(frame.page, 'separator')?.height ?? 0
      const maximum = Math.max(1, frame.fullContentHeight - prefixHeight)
      return prefixHeight + documentNoteFirstHeight(this.model, references[0]!, frame.column.width, maximum,
        this.measurer, firstDisplay, { ...frame, fullContentHeight: maximum, cursor: frame.cursor + prefixHeight }, flow)
    }
    flow.ensureRoom(measureOpening(), measureOpening)
    firstPage = flow.page.index
    const appendSeparator = (target: DocumentSectionFlow) => {
      if (storyStartPage !== undefined) { pagination.onPageStart(target); return }
      if (separatorPages.has(target.page.index)) return
      if (requiresStory(target.page)) {
        storyStartPage = target.page.index
        // Switch before publishing this page's separator. Existing note rows
        // remain committed; the active append loop retains its source cursor.
        target.beginAuxiliarySegment(segment)
        if (target.page.index === firstPage) pagination.appendInitialSeparator(target)
        else pagination.appendContinuationSeparator(target)
        return
      }
      const key = target.page.index === firstPage ? 'separator' : 'continuationSeparator', decoration = measure(target.page, key)
      separatorPages.add(target.page.index)
      prefix.set(target.page.index, decoration?.height ?? 0)
      if (decoration) {
        result.noteDecorations!.push(positionDocumentNoteDecoration(decoration, target.page, target.column.x, target.cursor))
        target.consume(decoration.height)
      }
    }
    segment.beforePageOverflow = target => { if (storyStartPage !== undefined) pagination.beforePageOverflow(target) }
    segment.onPageStart = appendSeparator
    segment.previewNextFrame = (target, request) => pagination.previewNextFrame(target, request, (branch, key) =>
      this.decorations.append(branch, createDocumentFlowResult(branch), 'endnote', key, sectionId, sourceNoteId), {
      active: storyStartPage !== undefined, startsAuxiliarySection: true,
      activate: branch => requiresStory(branch.page) ? branch.page.index === firstPage ? 'separator' : 'continuationSeparator' : undefined,
      boundedPageStart: branch => {
        const decoration = measure(branch.page, branch.page.index === firstPage ? 'separator' : 'continuationSeparator')
        if (decoration) branch.consume(decoration.height)
      },
      auxiliary: active => ({
        reservedBottom: page => !active() && !requiresStory(page) && this.reservedNoticePages.has(page.index)
          ? measure(page, 'continuationNotice')?.height ?? 0 : 0,
        prefixHeight: page => active() || requiresStory(page) ? 0
          : prefix.get(page.index) ?? measure(page, page.index === firstPage ? 'separator' : 'continuationSeparator')?.height ?? 0,
      }),
    })
    segment.checkpoint = () => {
      const restore = pagination.checkpoint(result), initialStory = storyStartPage, initialPrefix = [...prefix], initialSeparators = [...separatorPages]
      return () => {
        restore(); storyStartPage = initialStory
        prefix.clear(); for (const [page, height] of initialPrefix) prefix.set(page, height)
        separatorPages.clear(); for (const page of initialSeparators) separatorPages.add(page)
      }
    }
    const journal = new DocumentLayoutReplayJournal(flow, [result], () => {
      const restore = this.checkpoint(), source = sourceNoteId
      return () => { restore(); rawNotes.length = 0; groupPages.clear(); sourceNoteId = source }
    })
    journal.append(() => appendSeparator(flow))
    for (const label of references) {
      const scoped = documentModelForBlockHost(this.model, { kind: 'note', noteKind: 'endnote', noteId: label.reference.note.id })
      journal.append(() => {
        sourceNoteId = label.reference.note.id
        const body = createDocumentFlowResult(flow)
        rawNotes.push(body)
        appendDocumentBlocks(scoped.blocks, flow, body, this.measurer, { textDisplay: documentNoteBodyDisplay(this.model, label, this.display) })
        const fragments = documentNoteContentFragments(body, flow, label, sectionId)
        result.auxiliaryContent!.push(...fragments)
        for (const content of fragments) groupPages.add(content.page)
        this.placed.add(label.reference.note.id)
      })
    }
    const last = Math.max(...groupPages)
    for (const pageIndex of groupPages) {
      if (pageIndex >= last || storyStartPage !== undefined && pageIndex >= storyStartPage) continue
      this.noticePages.add(pageIndex)
      const page = flow.pages[pageIndex]!, notice = measure(page, 'continuationNotice')
      if (!notice) continue
      const contents = result.auxiliaryContent!.filter(content => content.page === pageIndex && content.host.kind === DocHostKind.Note && content.host.noteKind === DocNoteKind.Endnote)
      const bottom = Math.max(page.content.y, ...contents.map(content => content.y + content.height))
      result.noteDecorations!.push(positionDocumentNoteDecoration(notice, page, page.content.x, bottom))
    }
    for (const page of pagination.noticePages) this.noticePages.add(page)
    flow.endAuxiliarySegment()
    if (storyStartPage !== undefined) {
      result.diagnostics ??= []
      result.diagnostics.push({ code: 'DOCUMENT_NOTE_DECORATION_PAGINATED', noteKind: 'endnote',
        message: '尾注目的页的装饰已超出有界高度，按实际故事流继续分页；最终 Office 位置尚待文件样本验收。' })
    }
  }

  private finishPaginatedSection(flow: DocumentSectionFlow, result: DocumentLayout, sectionId: string,
    references: readonly DocumentNoteLabel[], columns: boolean): void {
    const rawNotes: DocumentLayout[] = [], segment: DocumentAuxiliaryFlowSegment = { useSectionColumns: columns }
    let sourceNoteId = references[0]!.reference.note.id
    const pagination = new DocumentNoteStoryPagination(rawNotes,
      (target, key) => this.decorations.append(target, result, 'endnote', key, sectionId, sourceNoteId), columns)
    segment.beforePageOverflow = target => pagination.beforePageOverflow(target)
    segment.onPageStart = target => pagination.onPageStart(target)
    if (columns) {
      segment.beforeColumnOverflow = segment.beforePageOverflow
      segment.onColumnStart = segment.onPageStart
    }
    segment.previewNextFrame = (target, request) => pagination.previewNextFrame(target, request, (branch, key) =>
      this.decorations.append(branch, createDocumentFlowResult(branch), 'endnote', key, sectionId, sourceNoteId))
    segment.checkpoint = () => pagination.checkpoint(result)
    flow.beginAuxiliarySegment(segment)
    try {
      const journal = new DocumentLayoutReplayJournal(flow, [result], () => {
        const restore = this.checkpoint(), source = sourceNoteId
        return () => { restore(); rawNotes.length = 0; sourceNoteId = source }
      })
      journal.append(() => pagination.appendInitialSeparator(flow))
      for (const label of references) {
        const scoped = documentModelForBlockHost(this.model, { kind: 'note', noteKind: 'endnote', noteId: label.reference.note.id })
        journal.append(() => {
          sourceNoteId = label.reference.note.id
          const body = createDocumentFlowResult(flow)
          rawNotes.push(body)
          appendDocumentBlocks(scoped.blocks, flow, body, this.measurer, { textDisplay: documentNoteBodyDisplay(this.model, label, this.display) })
          result.auxiliaryContent!.push(...documentNoteContentFragments(body, flow, label, sectionId))
          this.placed.add(label.reference.note.id)
        })
      }
      for (const page of pagination.noticePages) this.noticePages.add(page)
    } finally { flow.endAuxiliarySegment() }
  }
}
