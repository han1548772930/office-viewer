import type { DocumentBlock, DocumentCodeConfig, DocumentSectionBreakType } from '../../../domain/model'
import { paragraphListMarkers, type ParagraphListMarker } from '../model/document-lists'
import { imageForBlock } from '../model/document-model'
import { documentHorizontalLineBorder, documentParagraphBorderBands } from '../model/document-horizontal-line'
import { balanceDocumentSection } from './document-column-balance'
import { layoutDocumentParagraphSteps, paragraphGeometry, type DocumentParagraphContinuation } from './document-paragraph-layout'
import { layoutDocumentTableSteps } from './document-table-layout'
import { documentPictureInputAnchors, layoutDocumentPictureInputAnchor } from './document-picture-input-anchor'
import { isDocumentStructuredBlock, isDocumentTextBlock } from '../model/document-structural-blocks'
import { layoutDocumentStructuredBlock } from './document-structural-layout'
import type { DocumentParagraphDestinationFrame, DocumentParagraphFlowStart, DocumentParagraphTailRequirement, DocumentSectionFlow } from './document-section-flow'
import { completeDocumentLayout, type DocumentLayout, type DocumentPaginationProgress, type DocumentTextLayoutDisplay, type LayoutMeasurer, type LayoutSourceBreak } from './document-layout-types'
import { documentParagraphSuccessorRequirement, prepareDocumentBlockPagination } from './document-pagination-layout'
import { measureDocumentNoteImageLabel } from './document-note-image-label'
import { documentImageBox, documentImageObstacle, positionDocumentImage } from './document-image-layout'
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
  const display = { ...options.textDisplay, paragraphBorderTraditional: flow.paginationEnabled,
    paragraphCompatibilityMode: flow.compatibilityMode, paragraphKeepLinesDefault: flow.defaultParagraphKeepLines }
  const paginationContext = { markers, measurer, display, code: options.code }
  for (let index = start; index < end; index++) {
    const block = blocks[index]!
    yield { completed: index, total: blocks.length }
    if (anchorIds.has(block.id)) continue
    const sourceBreak = (side: 'before' | 'after') => {
      if (block.type !== 'pageBreak' && block.type !== 'columnBreak' && block.type !== 'sectionBreak') return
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
      if (block.type === 'sectionBreak' && before.transition === 'none' && ['unspecified', 'nextPage'].includes(block.sectionBreak?.type ?? 'nextPage')
        && blocks[index - 1]?.type === 'pageBreak') {
        before.replacesPageBreakId = after.replacesPageBreakId = blocks[index - 1]!.id
      }
    }
    if (block.type === 'pageBreak') { const before = sourceBreak('before'); flow.pageBreak(); finishBreak(before); continue }
    if (block.type === 'columnBreak') { const before = sourceBreak('before'); flow.nextColumn(true); finishBreak(before); continue }
    if (block.type === 'sectionBreak') {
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
      finishBreak(before)
      continue
    }
    const continuation = index === 0 ? options.continuation : undefined
    const tableContinuation = index === 0 ? options.tableContinuation : undefined
    const paragraphStart = index === 0 && options.paragraphFlowStart ? options.paragraphFlowStart : flow.paragraphFlowStart()
    if (!continuation?.lineIndex && !tableContinuation) yield* prepareDocumentBlockPagination(blocks, index, flow, paginationContext,
      paragraphStart, continuation?.spaceBefore)
    flow.ensureRoom(1)
    const inputAnchor = pictureAnchors.get(block.id), style = inputAnchor?.style ?? block.style
    const borderPlan = isDocumentTextBlock(block) ? documentParagraphBorderPlan(blocks, index, flow.paginationEnabled) : undefined
    if (!borderPlan && !continuation?.lineIndex && !tableContinuation) flow.addSpace(style.spaceBefore)
    if (isDocumentStructuredBlock(block)) layoutDocumentStructuredBlock(block, flow, result,
      (children, childFlow, endInset = 0) => appendDocumentBlocks(children, childFlow, result, measurer, { ...options, markers, endInset,
        continuation: undefined, tableContinuation: undefined,
        paragraphFlowStart: block.type !== 'columns' && childFlow === flow ? paragraphStart : undefined, code: block.code ?? options.code }))
    else if (block.type === 'table') yield* layoutDocumentTableSteps(block, markers, flow, result, measurer, display, options.code, tableContinuation)
    else if (block.type === 'image') {
      const image = imageForBlock(block)
      if (!image) continue
      const label = measureDocumentNoteImageLabel(display.leadingLabels?.get(block.id), measurer)
      const labelWidth = label?.width ?? 0
      const size = () => {
        const available = inputAnchor ? paragraphGeometry(inputAnchor, markers.get(inputAnchor.id), flow.column.width, measurer).width(0) : flow.column.width
        return documentImageBox(image, available - labelWidth, flow.fullPageContentHeight)
      }
      let prepared = size()
      while (true) {
        flow.ensureRoom(Math.max(label?.height ?? 0, (image.wrappingStyle ?? 'inline') === 'inline' ? prepared.height : 1))
        const next = size()
        if (Math.abs(next.width - prepared.width) < 1e-6 && Math.abs(next.height - prepared.height) < 1e-6) break
        prepared = next
      }
      const geometry = inputAnchor && paragraphGeometry(inputAnchor, markers.get(inputAnchor.id), flow.column.width, measurer)
      const available = (geometry ? geometry.width(0) : flow.column.width) - labelWidth
      const shift = style.align === 'center' ? (available - prepared.width) / 2 : style.align === 'right' ? available - prepared.width : 0
      const floated = (image.wrappingStyle ?? 'inline') !== 'inline'
      const occupied = Math.max(label?.height ?? 0, floated ? 0 : prepared.height)
      const labelX = flow.column.x + (geometry?.firstIndent ?? 0) + (floated ? 0 : shift)
      const position = floated ? positionDocumentImage(image, flow.page, flow.column, flow.cursor, prepared)
        : { x: labelX + labelWidth, y: flow.cursor + (occupied - prepared.height) }
      const positioned = { ...position, ...prepared,
        ...(label ? { noteBodyLabel: label.place(labelX - position.x, flow.cursor - position.y, occupied) } : {}), blockId: block.id, src: image.src, alt: image.alt, page: flow.page.index, ...flow.location,
        objectImage: true, angle: image.angle, flipX: image.flipX, flipY: image.flipY, crop: image.crop, wrappingStyle: image.wrappingStyle ?? 'inline', layer: image.layer ?? 0 }
      result.images.push(positioned)
      const obstacle = documentImageObstacle(positioned, image)
      if (obstacle) flow.addImageObstacle(obstacle, positioned.blockId)
      if (inputAnchor) result.lines.push(layoutDocumentPictureInputAnchor(inputAnchor, positioned, { blockId: inputAnchor.id },
        flow.column.width, flow.column.x, measurer, result.images, markers.get(inputAnchor.id), display))
      if (occupied > 0) flow.consume(occupied)
    } else if (block.type === 'divider') {
      const border = documentHorizontalLineBorder(block), bands = documentParagraphBorderBands(border), extent = bands.reduce((sum, width) => sum + width, 0)
      const height = Math.max(18, border.padding * 2 + extent)
      flow.ensureRoom(height)
      const fraction = typeof block.metadata.noteSeparatorWidthFraction === 'number' ? Math.max(0, Math.min(1, block.metadata.noteSeparatorWidthFraction)) : 1
      const separator = block.metadata.noteSeparatorWidthFraction !== undefined
      let bandOffset = 0
      for (const [index, width] of bands.entries()) {
        if (index % 2 === 0) result.dividers.push({ blockId: block.id, x: flow.column.x,
          y: flow.cursor + (separator ? 9 : border.padding + bandOffset + width / 2), width: flow.column.width * fraction,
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
