import type { DocumentNoteDecorationKind } from '../notes/document-note-decorations'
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
  columns?: boolean
}

/** Repeat frame decorations only after actual note geometry made progress, never during a decoration's own overflow. */
export class DocumentNoteStoryPagination {
  readonly noticePages = new Set<number>()
  readonly separatorKinds = new Map<number, 'separator' | 'continuationSeparator'>()
  private renderingDecoration = false
  private pendingContentFrame?: { page: number; column?: number }
  private assumedContentFrame?: { page: number; column: number }

  private readonly notes: readonly DocumentLayout[];
  private readonly appendDecoration: (flow: DocumentSectionFlow, key: DocumentNoteDecorationKind) => readonly LayoutNoteDecoration[];
  private readonly columns: boolean
  constructor(notes: readonly DocumentLayout[], appendDecoration:
    (flow: DocumentSectionFlow, key: DocumentNoteDecorationKind) => readonly LayoutNoteDecoration[], columns = false) {
    this.columns = columns

    this.notes = notes; this.appendDecoration = appendDecoration;
  }

  appendInitialSeparator(flow: DocumentSectionFlow): void { this.append(flow, 'separator') }

  /** A bounded story can enter this state machine at an actual continuation boundary. */
  appendContinuationSeparator(flow: DocumentSectionFlow): void { this.append(flow, 'continuationSeparator') }

  /** A new source tied to a later body column starts a fresh note band. The
   * completed preceding note must not manufacture a continuation notice. */
  advanceToNextNote(flow: DocumentSectionFlow, advance: () => void): void {
    const page = flow.page.index, column = flow.column.index
    this.renderingDecoration = true
    try { advance() } finally { this.renderingDecoration = false }
    if (flow.page.index !== page || flow.column.index !== column) this.appendInitialSeparator(flow)
  }

  /** Paragraph rollback restores managed decoration publication and state;
   * author note contents and externally allocated frames remain untouched. */
  checkpoint(output: DocumentLayout): () => void {
    const restoreOutput = documentLayoutAppendCheckpoint(output), noticePages = [...this.noticePages], separatorKinds = [...this.separatorKinds],
      renderingDecoration = this.renderingDecoration, pendingContentFrame = this.pendingContentFrame, assumedContentFrame = this.assumedContentFrame
    return () => {
      restoreOutput(); this.noticePages.clear(); for (const page of noticePages) this.noticePages.add(page)
      this.separatorKinds.clear(); for (const [page, kind] of separatorKinds) this.separatorKinds.set(page, kind)
      this.renderingDecoration = renderingDecoration; this.pendingContentFrame = pendingContentFrame; this.assumedContentFrame = assumedContentFrame
    }
  }

  /** Replay only decoration effects into an isolated flow. A candidate cut
   * may imply real note progress that has not yet been published. */
  previewNextFrame(flow: DocumentSectionFlow, request: DocumentFlowTransitionRequest,
    appendDecoration: (flow: DocumentSectionFlow, key: DocumentNoteDecorationKind) => readonly LayoutNoteDecoration[],
    mode?: DocumentNoteStoryPreviewMode): DocumentParagraphDestinationFrame | undefined {
    if (this.renderingDecoration) return undefined
    return flow.previewParagraphTransitions(request, () => {
      const replay = new DocumentNoteStoryPagination(this.notes, appendDecoration, mode?.columns ?? this.columns)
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
        beforeColumnOverflow: target => { if (active && replay.columns) replay.beforePageOverflow(target) },
        onColumnStart: target => { if (active && replay.columns) replay.onPageStart(target) },
        markContent: (page, column) => { replay.assumedContentFrame = { page, column } } }
    })
  }

  private hasContent(frame: { page: number; column?: number }): boolean {
    if (this.assumedContentFrame?.page === frame.page && (frame.column === undefined || this.assumedContentFrame.column === frame.column)) return true
    return this.notes.some(result => [...result.lines, ...result.cells, ...result.images, ...result.dividers,
      ...(result.tableFragments ?? []), ...(result.containers ?? []), ...(result.sourceBreaks ?? []), ...(result.structureFragments ?? [])]
      .some(item => item.page === frame.page && (frame.column === undefined || (item.column ?? 0) === frame.column)))
  }

  beforePageOverflow(flow: DocumentSectionFlow): void {
    const previous = { page: flow.page.index, column: this.columns ? flow.column.index : undefined }
    if (this.renderingDecoration || !this.hasContent(previous)) return
    this.pendingContentFrame = previous
    this.append(flow, 'continuationNotice')
    if (flow.page.index !== previous.page || previous.column !== undefined && flow.column.index !== previous.column) {
      this.pendingContentFrame = undefined
      this.append(flow, 'continuationSeparator')
    }
  }

  onPageStart(flow: DocumentSectionFlow): void {
    if (this.renderingDecoration) return
    const previous = this.pendingContentFrame
    this.pendingContentFrame = undefined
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
