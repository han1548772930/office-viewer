import type { DocumentNoteDecorationKind } from '../notes/document-note-decorations'
import { documentNoteFlowHasContentOnPage } from './document-note-layout-common'
import type { DocumentLayout, LayoutNoteDecoration } from './document-layout-types'
import { DocumentFlowPreviewUnavailable, type DocumentFlowTransitionRequest, type DocumentParagraphDestinationFrame, type DocumentSectionFlow } from './document-section-flow'

/** Repeat page decorations only after actual note geometry made progress, never during a decoration's own overflow. */
export class DocumentNoteStoryPagination {
  readonly noticePages = new Set<number>()
  readonly separatorKinds = new Map<number, 'separator' | 'continuationSeparator'>()
  private renderingDecoration = false
  private pendingContentPage?: number
  private assumedContentPage?: number

  private readonly notes: readonly DocumentLayout[];
  private readonly appendDecoration: (flow: DocumentSectionFlow, key: DocumentNoteDecorationKind) => readonly LayoutNoteDecoration[];
  constructor(notes: readonly DocumentLayout[], appendDecoration:
    (flow: DocumentSectionFlow, key: DocumentNoteDecorationKind) => readonly LayoutNoteDecoration[]) {
    this.notes = notes; this.appendDecoration = appendDecoration;
    }

  appendInitialSeparator(flow: DocumentSectionFlow): void { this.append(flow, 'separator') }

  /** A bounded story can enter this state machine at an actual continuation boundary. */
  appendContinuationSeparator(flow: DocumentSectionFlow): void { this.append(flow, 'continuationSeparator') }

  /** Replay only decoration effects into an isolated flow. A candidate cut
   * may imply real note progress that has not yet been published. */
  previewNextFrame(flow: DocumentSectionFlow, request: DocumentFlowTransitionRequest,
    appendDecoration: (flow: DocumentSectionFlow, key: DocumentNoteDecorationKind) => readonly LayoutNoteDecoration[]): DocumentParagraphDestinationFrame | undefined {
    if (this.renderingDecoration) return undefined
    const replay = new DocumentNoteStoryPagination(this.notes, appendDecoration)
    if (request.afterContent) replay.assumedContentPage = flow.page.index
    try {
      const branch = flow.createPreviewBranch(request.cursor ?? flow.cursor, {
        beforePageOverflow: target => replay.beforePageOverflow(target), onPageStart: target => replay.onPageStart(target),
      })
      branch.nextColumn()
      return branch.currentParagraphFrame()
    } catch (error) {
      if (error instanceof DocumentFlowPreviewUnavailable) return undefined
      throw error
    }
  }

  private hasContent(page: number): boolean { return this.assumedContentPage === page || documentNoteFlowHasContentOnPage(this.notes, page) }

  beforePageOverflow(flow: DocumentSectionFlow): void {
    if (this.renderingDecoration || !this.hasContent(flow.page.index)) return
    const previous = flow.page.index
    this.pendingContentPage = previous
    this.append(flow, 'continuationNotice')
    if (flow.page.index !== previous) {
      this.pendingContentPage = undefined
      this.append(flow, 'continuationSeparator')
    }
  }

  onPageStart(flow: DocumentSectionFlow): void {
    if (this.renderingDecoration) return
    const previous = this.pendingContentPage
    this.pendingContentPage = undefined
    if (previous !== undefined && this.hasContent(previous)) this.append(flow, 'continuationSeparator')
  }

  private append(flow: DocumentSectionFlow, key: DocumentNoteDecorationKind): void {
    this.renderingDecoration = true
    try {
      for (const content of this.appendDecoration(flow, key)) {
        if (key === 'continuationNotice') this.noticePages.add(content.page)
        else if (!this.separatorKinds.has(content.page)) this.separatorKinds.set(content.page, key)
      }
    } finally { this.renderingDecoration = false }
  }
}
