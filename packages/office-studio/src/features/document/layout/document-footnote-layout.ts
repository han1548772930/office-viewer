import { DocHostKind, DocNoteKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { documentModelForBlockHost } from '../services/document-block-host'
import { documentEffectiveSectionSetup } from '../services/document-settings'
import type { DocumentNoteLabel } from '../notes/document-note-numbering'
import { appendDocumentBlocks } from './document-block-layout'
import { appendFootnoteStoryDecoration, layoutDocumentPaginatedFootnotes, publishDocumentFootnoteStoryPages } from './document-footnote-story-flow'
import { DocumentSectionFlow, type DocumentFlowPageFrame, type DocumentSectionFlowOptions } from './document-section-flow'
import { DocumentNoteStoryPagination } from './document-note-story-pagination'
import { createDocumentFlowResult, documentNoteBodyDisplay, documentNoteContentFragments, positionDocumentNoteDecoration,
  translateDocumentNoteContent, type DocumentNoteDecorationLayout } from './document-note-layout-common'
import { advanceToDocumentFootnoteReference, documentFootnoteFrameColumns, documentFootnoteReferenceColumns } from './document-footnote-frame'
import { DocumentNoteFrameProvider } from './document-note-frame-provider'
import type { DocumentLayout, DocumentTextLayoutDisplay, LayoutAuxiliaryContent, LayoutMeasurer, LayoutNoteDecoration, LayoutPage } from './document-layout-types'
import { DocumentLayoutReplayJournal } from './document-layout-replay-journal'
import { documentContinuousFootnotePages, layoutContinuousFootnotePage, publishContinuousFootnotePage,
  type ContinuousFootnoteLayout } from './document-continuous-footnote-layout'
import type { DocumentFootnoteBoundaries, DocumentFootnoteColumnReservation, DocumentFootnoteColumnDecorationState, DocumentFootnoteColumnDecorationStates } from './document-note-footprint'
import { publishDocumentFootnoteColumns } from './document-footnote-column-publication'
import { documentSectionColumns } from '../model/document-section-columns'

export interface DocumentFootnoteLayoutResult {
  reservations: Map<number, number>; noticePages: Set<number>; separatorKinds: Map<number, 'separator' | 'continuationSeparator'>
  sharedBoundaries?: DocumentFootnoteBoundaries
  conflictingBoundaries?: ReadonlySet<string>
  columnReservations?: Map<number, DocumentFootnoteColumnReservation>
  columnDecorationStates?: Map<number, ReadonlyMap<number, DocumentFootnoteColumnDecorationState>>
}
interface FootnoteFrame {
  physical: LayoutPage; frame: DocumentFlowPageFrame; separator?: LayoutNoteDecoration; notice?: LayoutNoteDecoration; minimumBody: number
  story: boolean; separatorKind: 'separator' | 'continuationSeparator'
  columnMode?: boolean
}
interface FootnoteStream {
  flow: DocumentSectionFlow; frames: Map<number, FootnoteFrame>; content: LayoutAuxiliaryContent[]; first: DocumentNoteLabel
  rawNotes: DocumentLayout[]; decorations: DocumentLayout; pagination: DocumentNoteStoryPagination; sourceNote: { id: string }
  story: { firstPage?: number }
  journal: DocumentLayoutReplayJournal
}

/** Per-layout streams reserve physical pages and share paragraph/table/image pagination with body flow. */
export function layoutDocumentFootnotes(model: DocumentModel, bodyFlow: DocumentSectionFlow, result: DocumentLayout, measurer: LayoutMeasurer,
  labels: ReadonlyMap<string, DocumentNoteLabel>, display: DocumentTextLayoutDisplay, referencePages: ReadonlyMap<string, number>,
  decorations: DocumentNoteDecorationLayout, reservedNoticePages: ReadonlySet<number>, reservedSeparatorKinds: ReadonlyMap<number, 'separator' | 'continuationSeparator'>,
  reservedColumnDecorations: DocumentFootnoteColumnDecorationStates = new Map()): DocumentFootnoteLayoutResult {
  const output: DocumentFootnoteLayoutResult = { reservations: new Map(), noticePages: new Set(), separatorKinds: new Map() }
  const columns = documentFootnoteReferenceColumns(result)
  const ordered = [...labels.values()].filter(label => label.reference.kind === DocNoteKind.Footnote && referencePages.has(`footnote:${label.reference.note.id}`))
    .map((label, order) => {
      const page = referencePages.get(`footnote:${label.reference.note.id}`)!, source = columns.get(label.reference.note.id)
      return { label, order, page, column: source?.page === page ? source.column : undefined }
    })
    .sort((a, b) => a.page - b.page || a.order - b.order)
  if (!ordered.length) return output
  const finalizePages = bodyFlow.auxiliaryPageFinalizer()
  const minimumBody = new Map<number, number>()
  for (const line of [...result.lines, ...(result.auxiliaryContent ?? []).flatMap(content => content.lines)]) {
    if (line.repeatedHeader || !line.glyphs.some(glyph => glyph.note?.role === 'reference' && glyph.note.noteKind === DocNoteKind.Footnote)) continue
    const page = result.pages[line.page]
    // A later continuous section already starts below the first section on
    // this physical page. Its note must leave room for both the earlier section
    // and the line that owns the reference.
    const section = !line.host && page?.sections.find(section => section.fragment === line.sectionFragment)
    const height = page && section && section.sectionId !== page.sectionId ? section.y - page.content.y + line.height : line.height
    minimumBody.set(line.page, Math.max(minimumBody.get(line.page) ?? 0, height))
  }
  // A continuous section can retain an old wide physical page while its next
  // ordinary page uses narrower margins. Include that known continuation
  // geometry before choosing bounded versus real decoration-story layout.
  const nextPhysical = bodyFlow.pages.length < 40_000 ? bodyFlow.previewPhysicalPage(bodyFlow.pages.length) : undefined
  const possiblePages = nextPhysical ? [...bodyFlow.pages, nextPhysical] : bodyFlow.pages
  if (possiblePages.some(page => page.index >= ordered[0]!.page && !page.isParityBlank && decorations.requiresPagination('footnote',
    page.content.width, page.sectionId, page.content.height - Math.min(Math.max(0, page.content.height - 1), minimumBody.get(page.index) ?? 0)))) {
    const paginated = layoutDocumentPaginatedFootnotes(model, bodyFlow, result, measurer, labels, display, ordered, minimumBody, decorations)
    finalizePages(new Set(paginated.reservations.keys()))
    return paginated
  }
  const streams: Array<FootnoteStream | ContinuousFootnoteLayout> = []
  const sharedBoundaries = new Map<number, ReadonlySet<string>>(), conflictingBoundaries = new Set<string>()
  const continuous = documentContinuousFootnotePages(model, result, ordered)
  let current: FootnoteStream | undefined
  for (let index = 0; index < ordered.length; index++) {
    const reference = ordered[index]!, { label, page: referencePage } = reference
    const plan = continuous.get(referencePage)
    // A stream from an earlier reference can already own this page. Its
    // continuation keeps the normal capacity path and cannot be overwritten.
    if (plan && (!current || referencePage > current.flow.page.index)) {
      const trial = layoutContinuousFootnotePage(model, plan, measurer, display, decorations, bodyFlow.pageContentCapacity(plan.page))
      if (trial) {
        if ('splitAt' in trial) conflictingBoundaries.add(trial.splitAt)
        else { streams.push(trial.layout); sharedBoundaries.set(referencePage, plan.boundaries) }
        index += plan.noteCount - 1
        continue
      }
    }
    if (!current || referencePage > current.flow.page.index) {
      const section = documentEffectiveSectionSetup(model, label.reference.sectionId)
      const story: FootnoteStream['story'] = {}, rawNotes: DocumentLayout[] = [], sourceNote = { id: label.reference.note.id }
      const prepareFrame = (page: LayoutPage, local: number, forceStory = story.firstPage !== undefined): FootnoteFrame => {
        const physical = page.index
        const separatorKind = reservedSeparatorKinds.get(physical) ?? (local === 0 ? 'separator' : 'continuationSeparator')
        const body = Math.min(Math.max(0, page.content.height - 1), minimumBody.get(physical) ?? 0)
        const frameColumns = documentFootnoteFrameColumns(model, label, page, referencePage)
        const inheritedColumns = label.settings.columnCount === 0 && !label.reference.host && page.sections.length === 1 && page.sections[0]!.columns.length > 1
          ? page.sections[0]!.columns : undefined
        let columnLeft = page.content.x
        const explicitColumns = label.settings.columnCount > 1 ? documentSectionColumns({ columnCount: frameColumns.columnCount,
          columnGap: frameColumns.columnGap, columnProperties: frameColumns.columnProperties }, page.content.width).map((column, index) => {
          const result = { index, x: columnLeft, width: column.width }; columnLeft += column.width + column.paddingEnd; return result
        }) : undefined
        const noteColumns = inheritedColumns ?? explicitColumns
        if (forceStory || decorations.requiresPagination('footnote', page.content.width, page.sectionId, page.content.height - body)
          || noteColumns?.some(column => decorations.requiresPagination('footnote', column.width, page.sectionId, page.content.height - body))) {
          return { physical: page, frame: { ...page, ...frameColumns, noteStory: true,
            content: { ...page.content, height: Math.max(0, page.content.height - body) }, maximumContentHeight: page.content.height },
            minimumBody: body, story: true, separatorKind }
        }
        const separator = decorations.measure('footnote', separatorKind, page.content.width, page.sectionId)
        const notice = reservedNoticePages.has(physical) ? decorations.measure('footnote', 'continuationNotice', page.content.width, page.sectionId) : undefined
        if (noteColumns) {
          const states = reservedColumnDecorations.get(physical)
          const prefixes = noteColumns.map(column => decorations.measure('footnote', states?.get(column.index)?.separator
            ?? (local === 0 && column.index <= (reference.column ?? 0) ? 'separator' : 'continuationSeparator'), column.width, page.sectionId)?.height ?? 0)
          // A page-level reservation also applies before per-column feedback
          // exists. Otherwise publication adds a notice over already laid out text.
          const suffixes = noteColumns.map(column => (states?.get(column.index)?.notice ?? reservedNoticePages.has(physical))
            ? decorations.measure('footnote', 'continuationNotice', column.width, page.sectionId)?.height ?? 0 : 0)
          const capacities = prefixes.map((prefix, index) => page.content.height - prefix - suffixes[index]!)
          if (capacities.some(height => height <= 0)) throw new RangeError('脚注栏分隔内容没有留下可用高度。')
          return { physical: page, frame: { ...page, ...frameColumns, content: { ...page.content, height: Math.max(0, page.content.height - body) },
            maximumContentHeight: page.content.height, columnTopOffsets: prefixes, columnHeights: capacities.map(height => Math.max(0, height - body)),
            maximumColumnContentHeights: capacities, noteStory: false }, minimumBody: body, story: false, separatorKind, columnMode: true }
        }
        const prefix = separator?.height ?? 0, suffix = notice?.height ?? 0
        const maximum = page.content.height - prefix - suffix
        if (maximum <= 0) throw new RangeError('脚注分隔内容和续页提示需要留下正的注释高度。')
        const content = { x: page.content.x, y: page.content.y + prefix, width: page.content.width, height: Math.max(0, maximum - body) }
        const prepared: DocumentFlowPageFrame = { ...page, content, ...frameColumns, maximumContentHeight: maximum, noteStory: false }
        return { physical: page, frame: prepared, separator, notice, minimumBody: body, story: false, separatorKind }
      }
      const provider = new DocumentNoteFrameProvider<FootnoteFrame>(bodyFlow, referencePage, prepareFrame)
      const scoped: DocumentModel = { ...model, blocks: [], sectionSetup: { columnCount: section.columnCount, columnGap: section.columnGap, columnProperties: section.columns },
        sectionHeaderFooters: undefined, footnotes: undefined, endnotes: undefined }
      let pagination: DocumentNoteStoryPagination | undefined
      const startStoryPage = (target: DocumentSectionFlow) => {
        if (story.firstPage !== undefined) { pagination?.onPageStart(target); return }
        if (!target.noteStoryFrame) return
        story.firstPage = target.page.index
        const prepared = provider.frames.get(target.page.index)!
        if (prepared.separatorKind === 'separator') pagination?.appendInitialSeparator(target)
        else pagination?.appendContinuationSeparator(target)
      }
      const options: DocumentSectionFlowOptions = {
        paragraphSpacingHost: 'auxiliary',
        pageFrame: local => provider.read(local),
        previewPageFrame: local => provider.previewPrepared(local)?.frame,
        previewPageFrameSequence: () => {
          const sequence = provider.previewSequence(); let active = story.firstPage !== undefined
          return local => {
            const prepared = sequence(local)
            if (!prepared) return undefined
            const next = active && !prepared.story ? prepareFrame(prepared.physical, local, true) : prepared
            active ||= next.story
            return next.frame
          }
        },
        beforePageOverflow: target => { if (story.firstPage !== undefined) pagination?.beforePageOverflow(target) },
        beforeColumnOverflow: target => { if (story.firstPage !== undefined) pagination?.beforePageOverflow(target) },
        onColumnStart: target => { if (story.firstPage !== undefined) pagination?.onPageStart(target) },
        onPageStart: startStoryPage,
        previewNextFrame: (target, request) => pagination?.previewNextFrame(target, request, (branch, key) =>
          appendFootnoteStoryDecoration(decorations, branch, createDocumentFlowResult(branch), key, sourceNote.id), {
          active: story.firstPage !== undefined,
          activate: branch => branch.noteStoryFrame ? provider.frames.get(branch.page.index)?.separatorKind
            ?? reservedSeparatorKinds.get(branch.page.index) ?? 'continuationSeparator' : undefined,
        }),
      }
      const flow = new DocumentSectionFlow(scoped, options), decorationResults = createDocumentFlowResult(flow)
      pagination = new DocumentNoteStoryPagination(rawNotes, (target, key) =>
        appendFootnoteStoryDecoration(decorations, target, decorationResults, key, sourceNote.id), true)
      options.checkpoint = () => {
        const restore = pagination!.checkpoint(decorationResults), first = story.firstPage
        return () => { restore(); story.firstPage = first }
      }
      const content: LayoutAuxiliaryContent[] = [], journal = new DocumentLayoutReplayJournal(flow, [decorationResults], () => {
        const source = sourceNote.id
        return () => { rawNotes.length = 0; content.length = 0; sourceNote.id = source }
      })
      current = { flow, frames: provider.frames, content, first: label, rawNotes, decorations: decorationResults,
        pagination, sourceNote, story, journal }
      streams.push(current)
      journal.append(() => { if (flow.noteStoryFrame) { advanceToDocumentFootnoteReference(flow, reference); startStoryPage(flow) } })
    }
    const host = { kind: 'note' as const, noteKind: 'footnote' as const, noteId: label.reference.note.id }
    const scoped = documentModelForBlockHost(model, host), stream = current
    stream.journal.append(() => {
      stream.sourceNote.id = label.reference.note.id
      if (stream.story.firstPage !== undefined) stream.pagination.advanceToNextNote(stream.flow,
        () => advanceToDocumentFootnoteReference(stream.flow, reference))
      else advanceToDocumentFootnoteReference(stream.flow, reference)
      const note = createDocumentFlowResult(stream.flow)
      stream.rawNotes.push(note)
      appendDocumentBlocks(scoped.blocks, stream.flow, note, measurer, { textDisplay: documentNoteBodyDisplay(model, label, display) })
      stream.content.push(...documentNoteContentFragments(note, stream.flow, label))
    })
  }
  if (conflictingBoundaries.size) return { ...output, conflictingBoundaries }
  if (sharedBoundaries.size) output.sharedBoundaries = sharedBoundaries
  for (const stream of streams) {
    if ('plan' in stream) {
      output.reservations.set(stream.plan.page.index, stream.height)
      output.separatorKinds.set(stream.plan.page.index, 'separator')
      publishContinuousFootnotePage(stream, result)
      continue
    }
    const usedPages = [...new Set(stream.content.map(content => content.page))].sort((a, b) => a - b), last = usedPages.at(-1)
    for (const index of usedPages) {
      const prepared = stream.frames.get(index)!, page = prepared.physical, content = stream.content.filter(content => content.page === index)
      if (prepared.story) continue
      const local = stream.flow.pages.find(page => page.index === index)!
      if (prepared.columnMode && publishDocumentFootnoteColumns(page, local, content, prepared.minimumBody,
        stream.first, labels, decorations, result, output)) continue
      const used = Math.max(0, ...local.sections.map(section => section.usedHeight))
      const firstContent = content[0]!, kind = firstContent.continuedBefore ? 'continuationSeparator' : 'separator'
      output.separatorKinds.set(index, kind)
      const separator = decorations.measure('footnote', kind, page.content.width, page.sectionId)
      const notice = index === last ? undefined : decorations.measure('footnote', 'continuationNotice', page.content.width, page.sectionId)
      if (index !== last) output.noticePages.add(index)
      const total = (separator?.height ?? 0) + used + (notice?.height ?? 0)
      const reservation = Math.min(page.content.height - prepared.minimumBody, total)
      output.reservations.set(index, Math.max(0, reservation))
      const bodyBottom = Math.max(page.content.y, ...page.sections.map(section => section.y + section.usedHeight))
      const position = labels.get(`footnote:${firstContent.host.kind === DocHostKind.Note ? firstContent.host.noteId : ''}`)?.settings.position ?? stream.first.settings.position
      const top = (position === 'beneathText' ? bodyBottom : page.content.y + page.content.height - reservation) + (separator?.height ?? 0)
      const dy = top - prepared.frame.content.y, bounds = { x: page.content.x, y: top, width: page.content.width, height: Math.max(0, reservation - (separator?.height ?? 0) - (notice?.height ?? 0)) }
      result.auxiliaryContent!.push(...content.map(content => translateDocumentNoteContent(content, dy, bounds)))
      if (separator) result.noteDecorations!.push(positionDocumentNoteDecoration(separator, page, page.content.x, top - separator.height))
      if (notice) result.noteDecorations!.push(positionDocumentNoteDecoration(notice, page, page.content.x, top + bounds.height))
      if (total > reservation + 1e-6 && content.some(content => content.lines.some(line => line.y + line.height > prepared.frame.content.y + prepared.frame.content.height + 1e-6))) {
        result.diagnostics ??= []
        result.diagnostics.push({ code: 'DOCUMENT_NOTE_OVERSIZE', message: '注释中有超出物理页可用高度的内容；完整源内容已保留。', noteKind: 'footnote',
          noteId: firstContent.host.kind === DocHostKind.Note ? firstContent.host.noteId : undefined })
      }
    }
    if (stream.story.firstPage !== undefined) publishDocumentFootnoteStoryPages(stream, result, labels, output, stream.story.firstPage)
  }
  if (streams.some(stream => 'story' in stream && stream.story.firstPage !== undefined)) {
    result.diagnostics ??= []
    result.diagnostics.push({ code: 'DOCUMENT_NOTE_DECORATION_PAGINATED', noteKind: 'footnote',
      message: '脚注实际目的帧的装饰超过有界容量，已沿原来源位置切入故事分页；最终 Office 位置尚待文件样本验收。' })
  }
  finalizePages(new Set(output.reservations.keys()))
  return output
}
