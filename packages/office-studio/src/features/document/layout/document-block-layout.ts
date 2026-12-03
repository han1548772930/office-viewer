import type { DocumentBlock, DocumentCodeConfig, DocumentSectionBreakType } from '../../../domain/model'
import { paragraphListMarkers, type ParagraphListMarker } from '../model/document-lists'
import { imageForBlock } from '../model/document-model'
import { documentHorizontalLineBorder, documentParagraphBottomBorder, documentParagraphBorderBands } from '../model/document-horizontal-line'
import { balanceDocumentSection } from './document-column-balance'
import { layoutDocumentParagraphSteps, paragraphGeometry, type DocumentParagraphContinuation } from './document-paragraph-layout'
import { layoutDocumentTableSteps } from './document-table-layout'
import { documentPictureInputAnchors, layoutDocumentPictureInputAnchor } from './document-picture-input-anchor'
import { isDocumentStructuredBlock } from '../model/document-structural-blocks'
import { layoutDocumentStructuredBlock } from './document-structural-layout'
import type { DocumentSectionFlow } from './document-section-flow'
import { completeDocumentLayout, type DocumentLayout, type DocumentPaginationProgress, type DocumentTextLayoutDisplay, type LayoutMeasurer, type LayoutSourceBreak } from './document-layout-types'
import { documentParagraphSuccessorHeight, prepareDocumentBlockPagination } from './document-pagination-layout'
import { documentImageBox, documentImageObstacle, positionDocumentImage } from './document-image-layout'
import type { DocumentTableContinuation } from './document-table-reflow'
import { appendDocumentParagraphBottomBorder } from './document-paragraph-border'

export interface DocumentBlockLayoutOptions {
  markers?: Map<string, ParagraphListMarker>
  beforeSectionBreak?: (sectionId: string, type: DocumentSectionBreakType) => void
  textDisplay?: DocumentTextLayoutDisplay
  code?: DocumentCodeConfig
  /** Bottom padding of a decorated host, consumed after its last child. */
  endInset?: number
  /** Internal single-page source replay; never part of a document snapshot. */
  continuation?: DocumentParagraphContinuation
  tableContinuation?: DocumentTableContinuation
  balanceColumns?: boolean
}

/** Body, notes and separator drafts share paragraph/table/object pagination. */
export function appendDocumentBlocks(blocks: DocumentBlock[], flow: DocumentSectionFlow, result: DocumentLayout,
  measurer: LayoutMeasurer, options: DocumentBlockLayoutOptions = {}): void {
  completeDocumentLayout(appendDocumentBlockSteps(blocks, flow, result, measurer, options))
}

export function* appendDocumentBlockSteps(blocks: DocumentBlock[], flow: DocumentSectionFlow, result: DocumentLayout,
  measurer: LayoutMeasurer, options: DocumentBlockLayoutOptions = {}): Generator<DocumentPaginationProgress, void> {
  const markers = options.markers ?? paragraphListMarkers(blocks)
  const pictureAnchors = documentPictureInputAnchors(blocks), anchorIds = new Set([...pictureAnchors.values()].map(block => block.id))
  const paginationContext = { markers, measurer, display: options.textDisplay, code: options.code }
  for (const [index, block] of blocks.entries()) {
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
      const type = block.sectionBreak?.type ?? 'nextPage'
      if (options.balanceColumns !== false && type === 'continuous' && flow.columnsChange(block.id)) {
        balanceDocumentSection(result, flow, blocks.slice(0, index), (request, trial) => {
          const candidate: DocumentLayout = { width: 0, height: 0, pages: trial.pages, pageContent: [], lines: [], cells: [], images: [], dividers: [],
            columnSeparators: [], pageHeaderFooters: [], headings: [] }
          appendDocumentBlocks(request.blocks, trial, candidate, measurer, { ...options, markers, beforeSectionBreak: undefined,
            balanceColumns: false, continuation: request.continuation, tableContinuation: request.tableContinuation })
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
    if (!continuation?.lineIndex && !tableContinuation) yield* prepareDocumentBlockPagination(blocks, index, flow, paginationContext)
    flow.ensureRoom(1)
    const inputAnchor = pictureAnchors.get(block.id), style = inputAnchor?.style ?? block.style
    if (!continuation?.lineIndex && !tableContinuation) flow.addSpace(style.spaceBefore)
    if (isDocumentStructuredBlock(block)) layoutDocumentStructuredBlock(block, flow, result,
      (children, childFlow, endInset = 0) => appendDocumentBlocks(children, childFlow, result, measurer, { ...options, markers, endInset,
        continuation: undefined, tableContinuation: undefined, code: block.code ?? options.code }))
    else if (block.type === 'table') yield* layoutDocumentTableSteps(block, markers, flow, result, measurer, options.textDisplay, options.code, tableContinuation)
    else if (block.type === 'image') {
      const image = imageForBlock(block)
      if (!image) continue
      const size = () => {
        const available = inputAnchor ? paragraphGeometry(inputAnchor, markers.get(inputAnchor.id), flow.column.width, measurer).width(0) : flow.column.width
        return documentImageBox(image, available, flow.fullPageContentHeight)
      }
      let prepared = size()
      while (true) {
        flow.ensureRoom((image.wrappingStyle ?? 'inline') === 'inline' ? prepared.height : 1)
        const next = size()
        if (Math.abs(next.width - prepared.width) < 1e-6 && Math.abs(next.height - prepared.height) < 1e-6) break
        prepared = next
      }
      const geometry = inputAnchor && paragraphGeometry(inputAnchor, markers.get(inputAnchor.id), flow.column.width, measurer)
      const available = geometry ? geometry.width(0) : flow.column.width
      const shift = style.align === 'center' ? (available - prepared.width) / 2 : style.align === 'right' ? available - prepared.width : 0
      const floated = (image.wrappingStyle ?? 'inline') !== 'inline'
      const position = floated ? positionDocumentImage(image, flow.page, flow.column, flow.cursor, prepared)
        : { x: flow.column.x + (geometry?.firstIndent ?? 0) + shift, y: flow.cursor }
      const positioned = { ...position, ...prepared, blockId: block.id, src: image.src, alt: image.alt, page: flow.page.index, ...flow.location,
        objectImage: true, angle: image.angle, flipX: image.flipX, flipY: image.flipY, crop: image.crop, wrappingStyle: image.wrappingStyle ?? 'inline', layer: image.layer ?? 0 }
      result.images.push(positioned)
      const obstacle = documentImageObstacle(positioned, image)
      if (obstacle) flow.addImageObstacle(obstacle, positioned.blockId)
      if (inputAnchor) result.lines.push(layoutDocumentPictureInputAnchor(inputAnchor, positioned, { blockId: inputAnchor.id },
        flow.column.width, flow.column.x, measurer, result.images, markers.get(inputAnchor.id), options.textDisplay))
      if (!floated) flow.consume(prepared.height)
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
      const endInset = index === blocks.length - 1 && options.endInset ? options.endInset + style.spaceAfter : 0
      const successor = documentParagraphSuccessorHeight(blocks, index, flow, paginationContext)
      const border = documentParagraphBottomBorder(block), borderBands = border && documentParagraphBorderBands(border)
      const borderExtent = border && borderBands?.length ? border.padding + borderBands.reduce((sum, width) => sum + width, 0) : 0
      yield* layoutDocumentParagraphSteps(block, markers.get(block.id), flow, result, measurer, options.textDisplay, options.code, Math.max(endInset, successor) + borderExtent, continuation)
      if (borderExtent > 0) {
        const geometry = paragraphGeometry(block, markers.get(block.id), flow.column.width, measurer)
        const extent = appendDocumentParagraphBottomBorder(block, result.lines.at(-1), result.dividers,
          { x: flow.column.x + geometry.indent, width: Math.max(1, flow.column.width - geometry.indent - geometry.rightIndent) })
        if (extent > 0) flow.consume(extent)
      }
    }
    flow.addSpace(style.spaceAfter)
  }
  if (blocks.length) yield { completed: blocks.length, total: blocks.length }
}
