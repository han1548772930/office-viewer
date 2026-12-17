import { DocBlockType } from '../../../domain/document-kinds'
import { documentSectionTabDisplay } from '../toc/document-toc-layout-context'
import type { DocumentBlock, DocumentCodeConfig, DocumentSectionBreakType } from '../../../domain/model'
import { paragraphListMarkers, type ParagraphListMarker } from '../model/document-lists'
import { imageForBlock } from '../model/document-model'
import { balanceDocumentSection } from './document-column-balance'
import { layoutDocumentParagraphSteps, paragraphGeometry, type DocumentParagraphContinuation } from './document-paragraph-layout'
import { layoutDocumentTableSteps } from './document-table-layout'
import { documentPictureInputAnchors, layoutDocumentPictureInputAnchor } from './document-picture-input-anchor'
import { isDocumentStructuredBlock, isDocumentTextBlock } from '../model/document-structural-blocks'
import { layoutDocumentStructuredBlock } from './document-structural-layout'
import type { DocumentParagraphDestinationFrame, DocumentParagraphFlowStart, DocumentParagraphTailRequirement, DocumentSectionFlow } from './document-section-flow'
import { completeDocumentLayout, type DocumentLayout, type DocumentPaginationProgress, type DocumentTextLayoutDisplay, type LayoutMeasurer, type LayoutSourceBreak } from './document-layout-types'
import { documentParagraphSuccessorRequirement, prepareDocumentBlockPagination } from './document-pagination-layout'
import { placeBeforeNoteFloats, documentNoteLabelOverflows, documentNoteLabelBand, documentDividerMetrics, documentNotePicturePlacement, measureDocumentNoteImageLabel } from './document-note-image-label'
import { documentImageObstacle } from './document-image-layout'
import type { DocumentTableContinuation } from './document-table-reflow'
import { appendDocumentParagraphBorders, documentParagraphBorderPlan } from './document-paragraph-border'
import { documentLayoutAppendCheckpoint } from './document-layout-checkpoint'
import { documentBlockTransactionSegments } from './document-block-transaction'
import { DocumentFrameReplayBudget } from './document-frame-replay'

export interface DocumentBlockLayoutOptions {
  markers?: Map<string, ParagraphListMarker>
  beforeSectionBreak?: (sectionId: string, type: DocumentSectionBreakType) => void
  /** Managed section callback state; required before replaying that callback. */
  sectionCheckpoint?: () => (() => void)
  textDisplay?: DocumentTextLayoutDisplay
  code?: DocumentCodeConfig
  /** Bottom padding of a decorated host, consumed after its last child. */
  endInset?: number
  /** Internal single-page source replay; never part of a document snapshot. */
  continuation?: DocumentParagraphContinuation
  tableContinuation?: DocumentTableContinuation
  /** A decorated parent's preflight can move its first paragraph. */
  paragraphFlowStart?: DocumentParagraphFlowStart
  balanceColumns?: boolean
  /** Internal ownership for same-flow children. Independent child-column
   * flows retain their own managed replay, including same-page transitions. */
  replayOwner?: DocumentSectionFlow
}

/** A zero-width carrier contributes visible glyphs and height, without a
 * synthetic text target. Rewrap the remaining source when the column changes. */
function prepareNoteCarrier<T extends { occupied: number }>(block: DocumentBlock, flow: DocumentSectionFlow, result: DocumentLayout,
  display: DocumentTextLayoutDisplay, measurer: LayoutMeasurer, geometry: () => { x: number; width: number },
  prepare: (label: Parameters<typeof documentNotePicturePlacement>[6], x: number, width: number) => T): T {
  const labels = display.positionedNoteLabels?.get(block.id), leading = display.leadingLabels?.get(block.id)
  let consumed = 0, splitting = false
  for (;;) {
    const { x, width } = geometry(), column = flow.column
    const group = measureDocumentNoteImageLabel(leading, measurer, consumed ? labels?.slice(consumed) : labels, width)
    if (group && (splitting || documentNoteLabelOverflows(block, group, flow.fullPageContentHeight))) {
      splitting = true
      for (let index = 0; index + 1 < group.rows; index++) {
        const row = group.row(index), band = documentNoteLabelBand(x, flow.cursor, width, row, flow.currentWrapObstacles)
        flow.ensureRoom(band.height, () => 0)
        if (column !== flow.column) break
        result.dividers.push({ blockId: block.id, ...(block.type === DocBlockType.Image ? { noteLabelImageId: block.id } : {}),
          page: flow.page.index, ...flow.location, x: band.x, y: band.y, width: 0, height: row.height,
          noteBodyLabel: row.place(0, 0, row.height) })
        flow.consume(band.height)
        consumed += row.count
      }
      if (column !== flow.column) continue
    }
    const prepared = prepare(group && splitting ? group.row(group.rows - 1) : group, x, width)
    if (prepared.occupied > 0) flow.ensureRoom(prepared.occupied, () => 0)
    if (column === flow.column) return prepared
  }
}

/** Body, notes and separator drafts share paragraph/table/object pagination. */
export function appendDocumentBlocks(blocks: DocumentBlock[], flow: DocumentSectionFlow, result: DocumentLayout,
  measurer: LayoutMeasurer, options: DocumentBlockLayoutOptions = {}): void {
  completeDocumentLayout(appendDocumentBlockSteps(blocks, flow, result, measurer, options))
}

export function* appendDocumentBlockSteps(blocks: DocumentBlock[], flow: DocumentSectionFlow, result: DocumentLayout,
  measurer: LayoutMeasurer, options: DocumentBlockLayoutOptions = {}): Generator<DocumentPaginationProgress, void> {
  const prepared = { ...options, markers: options.markers ?? paragraphListMarkers(blocks) }
  const pictureAnchors = documentPictureInputAnchors(blocks), anchorIds = new Set([...pictureAnchors.values()].map(block => block.id))
  const managedSections = options.beforeSectionBreak === undefined || options.sectionCheckpoint !== undefined
  for (const range of documentBlockTransactionSegments(blocks, flow, managedSections)) {
    const budget = new DocumentFrameReplayBudget()
    for (;;) {
      const checkpoint = options.replayOwner !== flow && range.replayable && flow.paginationEnabled
        && (flow.canDiscoverProviderFrames || options.sectionCheckpoint) ? flow.checkpoint({ allPages: managedSections }) : undefined,
        restore = checkpoint && documentLayoutAppendCheckpoint(result), restoreSections = checkpoint && options.sectionCheckpoint?.()
      try {
        yield* appendDocumentBlockRangeSteps(blocks, flow, result, measurer,
          { ...prepared, replayOwner: checkpoint ? flow : options.replayOwner }, range.start, range.end, pictureAnchors, anchorIds)
      } catch (error) {
        restore?.(); checkpoint?.restore(); restoreSections?.(); throw error
      }
      // A table/structure may reveal new geometry without requesting an
      // explicit paragraph preview. Reconsider earlier independent groups in
      // the same safe segment, including their keeps and preflight spacing.
      if (!checkpoint?.discoveredFrames()) break
      if (!budget.observe(checkpoint.frameVersion())) {
        result.diagnostics ??= []
        result.diagnostics.push({ code: 'DOCUMENT_BLOCK_REFLOW_BUDGET', message: '目的帧没有新增几何进展或超过文档物理帧预算；源内容完整保留，最终分页仍需验收。' })
        break
      }
      restore!(); checkpoint.restore(); restoreSections?.()
      yield { completed: range.start, total: blocks.length }
    }
  }
  if (blocks.length) yield { completed: blocks.length, total: blocks.length }
}

function* appendDocumentBlockRangeSteps(blocks: DocumentBlock[], flow: DocumentSectionFlow, result: DocumentLayout,
  measurer: LayoutMeasurer, options: DocumentBlockLayoutOptions, start: number, end: number,
  pictureAnchors: ReturnType<typeof documentPictureInputAnchors>, anchorIds: ReadonlySet<string>): Generator<DocumentPaginationProgress, void> {
  const markers = options.markers ?? paragraphListMarkers(blocks)
  const baseDisplay = { ...options.textDisplay, paragraphBorderTraditional: flow.paginationEnabled,
    paragraphCompatibilityMode: flow.compatibilityMode, paragraphKeepLinesDefault: flow.defaultParagraphKeepLines }
  let display = documentSectionTabDisplay(baseDisplay, flow.location.sectionId)
  const paginationContext = { markers, measurer, display, code: options.code }
  for (let index = start; index < end; index++) {
    const block = blocks[index]!
    yield { completed: index, total: blocks.length }
    if (anchorIds.has(block.id)) continue
    const sourceBreak = (side: 'before' | 'after') => {
      if (block.type !== DocBlockType.PageBreak && block.type !== DocBlockType.ColumnBreak && block.type !== DocBlockType.SectionBreak) return
      const sources = result.sourceBreaks ?? (result.sourceBreaks = [])
      const source: LayoutSourceBreak = { blockId: block.id, kind: block.type, side, page: flow.page.index, transition: 'none',
        x: flow.column.x, y: flow.cursor, width: flow.column.width, height: 0, ...flow.location }
      sources.push(source)
      return source
    }
    const finishBreak = (before: LayoutSourceBreak | undefined) => {
      const after = sourceBreak('after')
      if (!before || !after) return
      before.transition = after.transition = before.page !== after.page ? 'page' : before.column !== after.column ? 'column' : 'none'
      if (block.type === DocBlockType.SectionBreak && before.transition === 'none' && ['unspecified', 'nextPage'].includes(block.sectionBreak?.type ?? 'nextPage')
        && blocks[index - 1]?.type === DocBlockType.PageBreak) {
        before.replacesPageBreakId = after.replacesPageBreakId = blocks[index - 1]!.id
      }
    }
    if (block.type === DocBlockType.PageBreak || block.type === DocBlockType.ColumnBreak) {
      const { marker, occupied } = prepareNoteCarrier(block, flow, result, display, measurer, () => flow.column, (label, x, width) => {
        const marker = label && { label, band: documentNoteLabelBand(x, flow.cursor, width, label, flow.currentWrapObstacles) }
        return { marker, occupied: marker?.band.height ?? 0 }
      })
      if (marker) flow.consume(occupied)
      const before = sourceBreak('before')
      if (before && marker) before.noteBodyLabel = marker.label.place(marker.band.x - before.x, marker.band.y - before.y, marker.label.height)
      if (block.type === DocBlockType.PageBreak) flow.pageBreak()
      else flow.nextColumn(true)
      finishBreak(before)
      continue
    }
    if (block.type === DocBlockType.SectionBreak) {
      flow.finishPositionedTables()
      const type = block.sectionBreak?.type ?? 'nextPage'
      if (options.balanceColumns !== false && type === 'continuous' && !flow.continuousSectionBlockedByFootnotes(block.id) && flow.columnsChange(block.id)) {
        balanceDocumentSection(result, flow, blocks.slice(0, index), (request, trial) => {
          const candidate: DocumentLayout = { width: 0, height: 0, pages: trial.pages, pageContent: [], lines: [], cells: [], images: [], dividers: [],
            columnSeparators: [], pageHeaderFooters: [], headings: [] }
          appendDocumentBlocks(request.blocks, trial, candidate, measurer, { ...options, markers, beforeSectionBreak: undefined,
            sectionCheckpoint: undefined, balanceColumns: false, continuation: request.continuation, tableContinuation: request.tableContinuation })
          return candidate
        })
      }
      options.beforeSectionBreak?.(block.id, type)
      const before = sourceBreak('before')
      flow.startSection(block.id, type)
      display = documentSectionTabDisplay(baseDisplay, block.id)
      paginationContext.display = display
      finishBreak(before)
      continue
    }
    const continuation = index === 0 ? options.continuation : undefined
    const tableContinuation = index === 0 ? options.tableContinuation : undefined
    // Native table bodies and structured layout tables cannot contain an
    // introductory w:r directly. The note writer emits a separate paragraph.
    // Keep its label outside the first cell and repeated header fragments.
    if (!tableContinuation && !continuation?.lineIndex && (block.type === DocBlockType.Table || isDocumentStructuredBlock(block))) {
      const leading = display.leadingLabels?.get(block.id)
      if (leading?.label) {
        const measurePrefix = () => {
          const prefix = measureDocumentNoteImageLabel(leading, measurer, undefined, flow.column.width)!
          return { prefix, band: documentNoteLabelBand(flow.column.x, flow.cursor, flow.column.width, prefix, flow.currentWrapObstacles) }
        }
        let prepared = measurePrefix()
        flow.ensureRoom(prepared.band.height, () => (prepared = measurePrefix()).band.height)
        const { prefix, band } = prepared
        result.dividers.push({ blockId: block.id, page: flow.page.index, ...flow.location, x: band.x, y: band.y,
          width: 0, height: 0, noteBodyLabel: prefix.place(0, 0, prefix.height) })
        flow.consume(band.height)
      }
    }
    const paragraphStart = index === 0 && options.paragraphFlowStart ? options.paragraphFlowStart : flow.paragraphFlowStart()
    if (!continuation?.lineIndex && !tableContinuation) yield* prepareDocumentBlockPagination(blocks, index, flow, paginationContext,
      paragraphStart, continuation?.spaceBefore)
    flow.ensureRoom(1)
    const inputAnchor = pictureAnchors.get(block.id), style = inputAnchor?.style ?? block.style
    const borderPlan = isDocumentTextBlock(block) ? documentParagraphBorderPlan(blocks, index, flow.paginationEnabled) : undefined
    if (!borderPlan && !continuation?.lineIndex && !tableContinuation) flow.addSpace(style.spaceBefore)
    if (isDocumentStructuredBlock(block)) layoutDocumentStructuredBlock(block, flow, result,
      (children, childFlow, endInset = 0) => appendDocumentBlocks(children, childFlow, result, measurer, { ...options, textDisplay: display, markers, endInset,
        continuation: undefined, tableContinuation: undefined,
        paragraphFlowStart: block.type !== DocBlockType.Columns && childFlow === flow ? paragraphStart : undefined, code: block.code ?? options.code }))
    else if (block.type === DocBlockType.Table) yield* layoutDocumentTableSteps(block, markers, flow, result, measurer, display, options.code, tableContinuation)
    else if (block.type === DocBlockType.Image) {
      const image = imageForBlock(block)
      if (!image) continue
      const prepared = prepareNoteCarrier(block, flow, result, display, measurer, () => {
        const geometry = inputAnchor && paragraphGeometry(inputAnchor, markers.get(inputAnchor.id), flow.column.width, measurer)
        return { width: geometry ? geometry.width(0) : flow.column.width, x: flow.column.x + (geometry?.firstIndent ?? 0) }
      }, (label, left, width) => {
        const frame = { page: flow.page, column: flow.column, cursor: flow.cursor, obstacles: label ? flow.currentWrapObstacles : [] }
        const place = (obstacles: typeof frame.obstacles) => documentNotePicturePlacement(image,
          { ...frame, obstacles }, left, width, flow.fullPageContentHeight, style.align, label)
        const { position, box, occupied, labelX, labelY, labelHeight } = label
          ? placeBeforeNoteFloats(blocks, index, display, frame, style.spaceAfter, flow.fullPageContentHeight, place)
          : place(frame.obstacles)
        const positioned = { ...position, ...box,
          ...(label ? { noteBodyLabel: label.place(labelX - position.x, labelY - position.y, labelHeight) } : {}), blockId: block.id, src: image.src, alt: image.alt, page: flow.page.index, ...flow.location,
          objectImage: true, angle: image.angle, flipX: image.flipX, flipY: image.flipY, crop: image.crop, wrappingStyle: image.wrappingStyle ?? 'inline', layer: image.layer ?? 0 }
        return { occupied: Math.max(1, occupied), consumed: occupied, positioned }
      })
      const { positioned, consumed: occupied } = prepared
      result.images.push(positioned)
      const obstacle = documentImageObstacle(positioned, image)
      if (obstacle) flow.addImageObstacle(obstacle, positioned.blockId)
      if (inputAnchor) result.lines.push(layoutDocumentPictureInputAnchor(inputAnchor, positioned, { blockId: inputAnchor.id },
        flow.column.width, flow.column.x, measurer, result.images, markers.get(inputAnchor.id), display))
      if (occupied > 0) flow.consume(occupied)
    } else if (block.type === DocBlockType.Divider) {
      const prepared = prepareNoteCarrier(block, flow, result, display, measurer, () => flow.column, (label, x, width) => {
        const frame = { page: flow.page, column: flow.column, cursor: flow.cursor, obstacles: flow.currentWrapObstacles }
        const place = (obstacles: typeof frame.obstacles) => {
          const marker = label && documentNoteLabelBand(x, flow.cursor, width, label, obstacles)
          const labelHeight = marker?.height ?? 0, metrics = documentDividerMetrics(block, labelHeight)
          return { label, labelHeight, labelX: marker ? marker.x - x : 0, occupied: metrics.height, ...metrics }
        }
        return label ? placeBeforeNoteFloats(blocks, index, display, frame, style.spaceAfter, flow.fullPageContentHeight, place)
          : place(frame.obstacles)
      })
      const { label, labelHeight, labelX, border, bands, height } = prepared
      const fraction = typeof block.metadata.noteSeparatorWidthFraction === 'number' ? Math.max(0, Math.min(1, block.metadata.noteSeparatorWidthFraction)) : 1
      const separator = block.metadata.noteSeparatorWidthFraction !== undefined
      if (label && !bands.length) result.dividers.push({ blockId: block.id, page: flow.page.index, ...flow.location,
        x: flow.column.x, y: flow.cursor, width: 0, height: 0, noteBodyLabel: label.place(labelX, 0, labelHeight) })
      let bandOffset = 0
      for (const [index, width] of bands.entries()) {
        const offset = labelHeight + (separator ? 9 : border.padding + bandOffset + width / 2)
        if (index % 2 === 0) result.dividers.push({ blockId: block.id, x: flow.column.x,
          ...(index === 0 && label ? { noteBodyLabel: label.place(labelX, -offset, labelHeight) } : {}),
          y: flow.cursor + offset, width: flow.column.width * fraction,
          height: width, page: flow.page.index, ...flow.location, style: border.style,
          color: typeof block.metadata.noteSeparatorColor === 'string' ? block.metadata.noteSeparatorColor : separator ? '#b3bdca' : border.color })
        bandOffset += width
      }
      flow.consume(height)
    } else {
      const endInset = index === blocks.length - 1 && options.endInset ? options.endInset + (borderPlan?.spaceAfter ?? style.spaceAfter) : 0
      const firstLine = result.lines.length, trailing = borderPlan?.trailing ?? 0
      const previous = blocks[index - 1], previousParagraph = !!previous && isDocumentTextBlock(previous) && !isDocumentStructuredBlock(previous)
      let spacingColumn: typeof flow.column | undefined, resolvedBefore = 0
      const before = (destination?: DocumentParagraphDestinationFrame) => {
        if (destination) return flow.paragraphSpaceBefore(continuation?.spaceBefore ?? borderPlan?.spaceBefore ?? 0, paragraphStart,
          previousParagraph, flow.paragraphPagination(block.style).pageBreakBefore, destination)
        // Wrapping around a float can consume vertical room before a first
        // glyph. That must not restore spacing already suppressed in this frame.
        if (spacingColumn !== flow.column) {
          resolvedBefore = flow.paragraphSpaceBefore(continuation?.spaceBefore ?? borderPlan?.spaceBefore ?? 0, paragraphStart, previousParagraph,
            flow.paragraphPagination(block.style).pageBreakBefore)
          spacingColumn = flow.column
        }
        return resolvedBefore
      }
      let tailColumn: typeof flow.column | undefined
      const tailValues = new Map<number, DocumentParagraphTailRequirement>()
      const tail = (contentHeight = 0, destination?: DocumentParagraphDestinationFrame) => {
        if (destination) {
          const successor = documentParagraphSuccessorRequirement(blocks, index, flow, paginationContext,
            destination.cursor + contentHeight + trailing, destination)
          return { height: Math.max(Math.max(endInset, successor.height) + trailing, borderPlan?.tailRoom ?? 0), referenceFloor: successor.referenceFloor }
        }
        if (tailColumn !== flow.column) {
          tailValues.clear(); tailColumn = flow.column
        }
        const afterY = flow.cursor + contentHeight + trailing
        if (!tailValues.has(afterY)) {
          const successor = documentParagraphSuccessorRequirement(blocks, index, flow, paginationContext, afterY)
          tailValues.set(afterY, { height: Math.max(Math.max(endInset, successor.height) + trailing, borderPlan?.tailRoom ?? 0), referenceFloor: successor.referenceFloor })
        }
        return tailValues.get(afterY)!
      }
      yield* layoutDocumentParagraphSteps(block, markers.get(block.id), flow, result, measurer, display, options.code,
        tail, continuation, borderPlan?.leading ?? 0, before)
      if (borderPlan) {
        appendDocumentParagraphBorders(block, borderPlan, result.lines.slice(firstLine), result.dividers, !!continuation?.lineIndex)
        if (trailing > 0) flow.consume(trailing)
      }
    }
    flow.addSpace(borderPlan?.spaceAfter ?? style.spaceAfter)
  }
}
