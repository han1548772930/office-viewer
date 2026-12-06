import type { DocumentModel } from '../../../domain/model'
import { resolveDocumentNoteLabels, type DocumentNoteLabel } from '../notes/document-note-numbering'
import { appendDocumentBlockSteps } from './document-block-layout'
import { DocumentSectionFlow } from './document-section-flow'
import { DocumentEndnoteLayout } from './document-endnote-layout'
import { layoutDocumentFootnotes } from './document-footnote-layout'
import { arrangeDocumentPages } from './document-page-arrangement'
import { layoutDocumentPageStories } from './document-page-stories'
import { createDocumentFlowResult, documentLayoutReferencePages, DocumentNoteDecorationLayout, documentNoteReferenceDisplay } from './document-note-layout-common'
import type { DocumentLayout, DocumentPaginationProgress, DocumentTextLayoutDisplay, LayoutMeasurer } from './document-layout-types'
import type { ParagraphListMarker } from '../model/document-lists'
import { documentShapeLayoutContext } from './document-shape-layout'
import { documentFormCombLayoutContext } from './document-form-comb-layout'
import {appendDocumentGroupImages} from './document-drawing-group-layout'
import { DocumentNoteCapacityBacktracking } from './document-note-capacity'
import { DocumentNoteConvergenceBudget } from './document-note-convergence'
import { documentNoteLayoutGeometry, sameDocumentNoteLayoutGeometry, type DocumentNoteLayoutGeometry } from './document-note-geometry'
import { documentFootnoteSectionCapacity, documentNoteFootprint, sameDocumentFootnoteBoundaries, sameDocumentNoteFootprint,
  sameDocumentFootnoteColumnReservations, sameDocumentFootnoteColumnDecorations, type DocumentFootnoteColumnReservation, type DocumentFootnoteColumnDecorationStates, type DocumentFootnoteBoundaries, type DocumentFootnoteSectionCapacity } from './document-note-footprint'

const EPSILON = 1e-6

function sameNumberMap<Key>(left: ReadonlyMap<Key, number>, right: ReadonlyMap<Key, number>): boolean {
  return left.size === right.size && [...left].every(([key, value]) => {
    const candidate = right.get(key)
    return candidate !== undefined && Math.abs(candidate - value) <= EPSILON
  })
}
function sameSet(left: ReadonlySet<number>, right: ReadonlySet<number>): boolean {
  return left.size === right.size && [...left].every(value => right.has(value))
}
function sameSeparatorMap(left: ReadonlyMap<number, string>, right: ReadonlyMap<number, string>): boolean {
  return left.size === right.size && [...left].every(([key, value]) => right.get(key) === value)
}
function sameLabels(left: ReadonlyMap<string, DocumentNoteLabel>, right: ReadonlyMap<string, DocumentNoteLabel>): boolean {
  return left.size === right.size && [...left].every(([key, label]) => {
    const candidate = right.get(key)
    return candidate?.label === label.label && candidate.number === label.number && candidate.page === label.page
      && candidate.recognized === label.recognized
  })
}

/** Refresh linked story projections after continuation pages change NUMPAGES. */
function refreshStories(model: DocumentModel, result: DocumentLayout, flow: DocumentSectionFlow, measurer: LayoutMeasurer,
  display: DocumentTextLayoutDisplay): void {
  result.pageHeaderFooters = layoutDocumentPageStories(model, result.pages, flow.settings, measurer, display)
  const notes = (result.auxiliaryContent ?? []).filter(content => content.host.kind !== 'story')
  result.auxiliaryContent = [...notes, ...result.pageHeaderFooters.flatMap(page => [page.headerBlockLayout, page.footerBlockLayout]
    .filter((content): content is NonNullable<typeof content> => !!content))]
}

/**
 * References, page restarts and bottom reservations form a bounded fixed point.
 * Every pass is a derived view of one source model. No cached reference text,
 * note body, source offset or printed page number is mutated by pagination.
 */
export function* layoutDocumentWithNotes(model: DocumentModel, measurer: LayoutMeasurer,
  bodyMarkers?: Map<string, ParagraphListMarker>): Generator<DocumentPaginationProgress, DocumentLayout> {
  const decorations = new DocumentNoteDecorationLayout(model, measurer)
  let referencePages = new Map<string, number>(), reservations = new Map<number, number>()
  let columnReservations = new Map<number, DocumentFootnoteColumnReservation>()
  let columnDecorationStates: DocumentFootnoteColumnDecorationStates = new Map()
  let notePages = new Map<string, readonly number[]>(), footnoteSectionCapacity = new Map<number, DocumentFootnoteSectionCapacity>()
  let noteGeometry: DocumentNoteLayoutGeometry = { references: new Map(), notes: new Map() }
  let footnoteNoticePages = new Set<number>(), endnoteNoticePages = new Set<number>()
  let separatorKinds = new Map<number, 'separator' | 'continuationSeparator'>()
  const referenceFloors = new Map<string, number>(), splitContinuousFootnotes = new Set<string>()
  let sharedBoundaries: DocumentFootnoteBoundaries = new Map(), capacity = new DocumentNoteCapacityBacktracking()
  let labels = resolveDocumentNoteLabels(model, referencePages)
  const convergence = new DocumentNoteConvergenceBudget(labels,
    new Set(model.blocks.filter(block => block.type === 'sectionBreak' && block.sectionBreak?.type === 'continuous').map(block => block.id)))
  let output: DocumentLayout | undefined, stable = false
  for (;;) {
    const display = { ...documentNoteReferenceDisplay(labels), ...documentShapeLayoutContext(model), combControls: documentFormCombLayoutContext(model) }
    const flow = new DocumentSectionFlow(model, { reservedPageBottom: reservations, reservedColumnBottom: columnReservations, referencePageFloors: referenceFloors,
      footnoteSectionCapacity, splitContinuousFootnotes })
    const result = createDocumentFlowResult(flow)
    const endnotes = new DocumentEndnoteLayout(model, measurer, labels, display, decorations, endnoteNoticePages, referencePages)
    yield* appendDocumentBlockSteps(model.blocks, flow, result, measurer, { textDisplay: display, markers: bodyMarkers,
      beforeSectionBreak: () => endnotes.finishSection(flow, result, flow.location.sectionId, false), sectionCheckpoint: () => endnotes.checkpoint() })
    endnotes.finishSection(flow, result, flow.location.sectionId, true)
    refreshStories(model, result, flow, measurer, display)
    const reached = documentLayoutReferencePages(result)
    // A reference inside a note becomes visible only after its parent was laid
    // out. Carry these addresses across passes, never invent an orphan region.
    for (const [key, label] of labels) if (label.reference.host?.kind === 'note' && !reached.has(key) && referencePages.has(key)) {
      reached.set(key, referencePages.get(key)!)
    }
    const footnotes = layoutDocumentFootnotes(model, flow, result, measurer, labels, display, reached, decorations,
      footnoteNoticePages, separatorKinds, columnDecorationStates)
    if (footnotes.conflictingBoundaries?.size) {
      // The body references and note frames in this pass are speculative. Do
      // not consume floors or reservations from them. A rejected source cut
      // is kept for this layout only, even after its later note has moved.
      if (!convergence.rejectSharedBoundaries(footnotes.conflictingBoundaries)) {
        throw new RangeError('连续分节注释回退未发现新的来源边界或已超过派生计算预算。')
      }
      for (const id of footnotes.conflictingBoundaries) splitContinuousFootnotes.add(id)
      capacity = new DocumentNoteCapacityBacktracking()
      yield { completed: 0, total: model.blocks.length }
      continue
    }
    const actualSharedBoundaries: DocumentFootnoteBoundaries = footnotes.sharedBoundaries ?? new Map()
    refreshStories(model, result, flow, measurer, display)
    const actualPages = documentLayoutReferencePages(result), actualLabels = resolveDocumentNoteLabels(model, actualPages)
    const actualNotePages = documentNoteFootprint(result)
    const actualGeometry = documentNoteLayoutGeometry(result)
    let floorsChanged = false
    for (const [key, label] of labels) {
      const page = actualPages.get(key)
      if (label.reference.host || page === undefined) continue
      const previous = referenceFloors.get(label.reference.run.id) ?? 0
      if (page > previous) { referenceFloors.set(label.reference.run.id, page); floorsChanged = true }
    }
    stable = labels.size === 0 || !floorsChanged && sameLabels(labels, actualLabels) && sameNumberMap(referencePages, actualPages)
      && sameNumberMap(reservations, footnotes.reservations) && sameSet(footnoteNoticePages, footnotes.noticePages)
      && sameSet(endnoteNoticePages, endnotes.noticePages) && sameSeparatorMap(separatorKinds, footnotes.separatorKinds)
      && sameDocumentNoteFootprint(notePages, actualNotePages) && sameDocumentFootnoteBoundaries(sharedBoundaries, actualSharedBoundaries)
      && sameDocumentNoteLayoutGeometry(noteGeometry, actualGeometry)
      && sameDocumentFootnoteColumnReservations(columnReservations, footnotes.columnReservations ?? new Map())
      && sameDocumentFootnoteColumnDecorations(columnDecorationStates, footnotes.columnDecorationStates ?? new Map())
    result.noteLabels = labels
    output = result
    const capacityState = { references: actualPages, reservations: footnotes.reservations,
      footnoteNotices: footnotes.noticePages, endnoteNotices: endnotes.noticePages, separators: footnotes.separatorKinds,
      notePages: actualNotePages, sharedFootnoteBoundaries: actualSharedBoundaries,
      referenceFrames: actualGeometry.references, noteFrames: actualGeometry.notes, columnReservations: footnotes.columnReservations,
      columnDecorations: footnotes.columnDecorationStates }
    const mayContinue = convergence.completePass(capacityState, actualLabels)
    if (stable) break
    if (!mayContinue) break
    const backtrack = capacity.observe(capacityState, actualLabels, referenceFloors)
    if (backtrack) referenceFloors.set(backtrack.runId, backtrack.page)
    referencePages = actualPages; reservations = footnotes.reservations
    columnReservations = footnotes.columnReservations ?? new Map()
    columnDecorationStates = footnotes.columnDecorationStates ?? new Map()
    notePages = actualNotePages; sharedBoundaries = actualSharedBoundaries; noteGeometry = actualGeometry
    footnoteSectionCapacity = documentFootnoteSectionCapacity(notePages, actualLabels, actualPages, reservations, sharedBoundaries)
    footnoteNoticePages = footnotes.noticePages; endnoteNoticePages = endnotes.noticePages; separatorKinds = footnotes.separatorKinds
    labels = actualLabels
  }
  if (!output) throw new RangeError('注释排版未产生文档页面。')
  if (!stable) {
    output.diagnostics ??= []
    output.diagnostics.push({ code: 'DOCUMENT_NOTE_LAYOUT_NOT_CONVERGED',
      message: `注释分页在 ${convergence.passes} 次派生计算后未收敛（${convergence.stopReason === 'hard-limit' ? '达到总轮次预算' : '没有新的可达依赖进展'}，本次上限 ${convergence.allowedPasses}）；源文档和注释内容完整保留，当前分页尚未确定，需要检查注释高度和引用位置。` })
  }
  for (const label of output.noteLabels?.values() ?? []) if (!label.recognized) {
    output.diagnostics ??= []
    output.diagnostics.push({ code: 'DOCUMENT_NOTE_NUMBER_FORMAT_FALLBACK', noteKind: label.reference.kind, noteId: label.reference.note.id,
      message: `未识别注释编号格式 ${label.settings.numberFormat}，当前显示十进制；原始编号设置保留。` })
  }
  arrangeDocumentPages(output)
  appendDocumentGroupImages(output)
  return output
}
