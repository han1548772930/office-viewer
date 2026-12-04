import type { DocumentNoteDecorationKind } from '../notes/document-note-decorations'
import { documentNoteFlowHasContentOnPage } from './document-note-layout-common'
import type { DocumentLayout, LayoutNoteDecoration } from './document-layout-types'
import type { DocumentAuxiliaryFlowSegment, DocumentFlowTransitionRequest, DocumentParagraphDestinationFrame, DocumentSectionFlow } from './document-section-flow'
import { documentLayoutAppendCheckpoint } from './document-layout-checkpoint'

export interface DocumentNoteStoryPreviewMode {
  active: boolean
  activate: (flow: DocumentSectionFlow) => 'separator' | 'continuationSeparator' | undefined
  boundedPageStart?: (flow: DocumentSectionFlow) => void
  /** Endnote mode activation creates the same full-width section as real placement. */
  startsAuxiliarySection?: boolean
  auxiliary?: (active: () => boolean) => Pick<DocumentAuxiliaryFlowSegment, 'prefixHeight' | 'reservedBottom'>
}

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

  /** Paragraph rollback restores managed decoration publication and state;
   * author note contents and externally allocated frames remain untouched. */
  checkpoint(output: DocumentLayout): () => void {
    const restoreOutput = documentLayoutAppendCheckpoint(output), noticePages = [...this.noticePages], separatorKinds = [...this.separatorKinds],
      renderingDecoration = this.renderingDecoration, pendingContentPage = this.pendingContentPage, assumedContentPage = this.assumedContentPage
    return () => {
      restoreOutput(); this.noticePages.clear(); for (const page of noticePages) this.noticePages.add(page)
      this.separatorKinds.clear(); for (const [page, kind] of separatorKinds) this.separatorKinds.set(page, kind)
      this.renderingDecoration = renderingDecoration; this.pendingContentPage = pendingContentPage; this.assumedContentPage = assumedContentPage
    }
  }

  /** Replay only decoration effects into an isolated flow. A candidate cut
   * may imply real note progress that has not yet been published. */
  previewNextFrame(flow: DocumentSectionFlow, request: DocumentFlowTransitionRequest,
    appendDecoration: (flow: DocumentSectionFlow, key: DocumentNoteDecorationKind) => readonly LayoutNoteDecoration[],
    mode?: DocumentNoteStoryPreviewMode): DocumentParagraphDestinationFrame | undefined {
    if (this.renderingDecoration) return undefined
    return flow.previewParagraphTransitions(request, () => {
      const replay = new DocumentNoteStoryPagination(this.notes, appendDecoration)
      let active = mode?.active ?? true
      const auxiliary = mode?.auxiliary?.(() => active)
      return { auxiliary, beforePageOverflow: target => { if (active) replay.beforePageOverflow(target) }, onPageStart: target => {
        if (active) { replay.onPageStart(target); return }
        const key = mode!.activate(target)
        if (!key) { mode?.boundedPageStart?.(target); return }
        active = true
        if (mode?.startsAuxiliarySection) target.beginAuxiliarySegment(auxiliary ?? {})
        if (key === 'separator') replay.appendInitialSeparator(target)
        else replay.appendContinuationSeparator(target)
      },
        markContent: page => { replay.assumedContentPage = page } }
    })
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
