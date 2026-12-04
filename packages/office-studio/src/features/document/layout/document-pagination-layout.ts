import type { DocumentBlock, DocumentCodeConfig } from '../../../domain/model'
import { isDocumentStructuredBlock, isDocumentTextBlock } from '../model/document-structural-blocks'
import type { ParagraphListMarker } from '../model/document-lists'
import type { DocumentParagraphFlowStart, DocumentSectionFlow } from './document-section-flow'
import type { DocumentPaginationProgress, DocumentTextLayoutDisplay, LayoutLine, LayoutMeasurer } from './document-layout-types'
import type { RawLine } from './document-text-layout'
import { measureDocumentImageTextRowSteps, measureDocumentParagraphLines, measureDocumentParagraphSteps, paragraphGeometry } from './document-paragraph-layout'
import { documentDecoratedBlockInsets } from './document-structural-layout'
import { measureDocumentBlockCollections } from './document-block-measurement'
import { measureDocumentTable, measureDocumentTableSteps } from './document-table-measurement'
import { documentTableOpeningHeight } from './document-table-opening'
import { documentParagraphBorderPlan } from './document-paragraph-border'
import { measureDocumentParagraphFlowSteps } from './document-paragraph-flow-measurement'
import { documentParagraphFloatingObstacles, documentParagraphFloatingPlacement } from './document-paragraph-floating'
import type { DocumentImageObstacle } from './document-image-layout'
import { completeDocumentLayout } from './document-layout-types'

/** Cooperative progress interval, never a limit on keepNext semantics. */
export const DOCUMENT_KEEP_NEXT_YIELD_INTERVAL = 32
const EPSILON = 1e-6
const textParagraph = (block: DocumentBlock | undefined): boolean => !!block && isDocumentTextBlock(block) && !isDocumentStructuredBlock(block)
interface PaginationContext {
  markers: Map<string, ParagraphListMarker>
  measurer: LayoutMeasurer
  display?: DocumentTextLayoutDisplay
  code?: DocumentCodeConfig
}

function linesFloor(lines: readonly (RawLine | LayoutLine)[], flow: DocumentSectionFlow): number {
  return lines.reduce((page, line) => Math.max(page,
    flow.referencePageFloor(line.glyphs.filter(glyph => glyph.note?.role === 'reference').map(glyph => glyph.run.id))), 0)
}

/** The last member only contributes its opening unless it has keepLines.
 * Explicit break tokens and pageBreakBefore stop adjacency. A table contributes
 * its first visible fragment, through the existing table measurement path. */
function* measureKeepChainSteps(blocks: readonly DocumentBlock[], index: number, width: number, flow: DocumentSectionFlow,
  context: PaginationContext, origin = { x: flow.column.x, y: flow.cursor }):
  Generator<DocumentPaginationProgress, { height: number; unobstructedHeight: number; count: number; lines: Array<RawLine | LayoutLine>; referenceFloor: number }> {
  let height = 0, unobstructedHeight = 0, count = 0, firstBefore = 0, referenceFloor = 0
  const lines: Array<RawLine | LayoutLine> = []
  const obstacles: DocumentImageObstacle[] = [], column = { ...flow.column, x: origin.x, width }
  for (let at = index; at < blocks.length; at++) {
    const block = blocks[at]
    if (!block || !textParagraph(block)) break
    const rules = flow.paragraphPagination(block.style)
    if (at > index && rules.pageBreakBefore) break
    const border = documentParagraphBorderPlan(blocks, at, flow.paginationEnabled)
    if (at === index) firstBefore = border.spaceBefore
    const measured = yield* measureDocumentParagraphSteps(block, context.markers.get(block.id), width, context.measurer, context.display, context.code,
      0, 0, flow.fullPageContentHeight, context.code !== undefined, border.leading)
    const following = blocks[at + 1], linkedTable = rules.keepNext && following?.type === 'table'
    const linked = rules.keepNext && textParagraph(following) && !flow.paragraphPagination(following.style).pageBreakBefore
    const whole = at === index || rules.keepLines || linked || linkedTable
    const opening = rules.widowControl ? 2 : 1
    const plainHeight = border.spaceBefore + (whole ? measured.height + border.trailing + border.spaceAfter
      : measured.heights.slice(0, opening).reduce((sum, value) => sum + value, 0) + (measured.lines.length <= opening ? border.tailRoom : 0))
    unobstructedHeight += plainHeight
    const placement = documentParagraphFloatingPlacement(block, flow.page, column, flow.location,
      origin.y + height + border.spaceBefore, flow.fullPageContentHeight, context.display)
    obstacles.push(...documentParagraphFloatingObstacles(placement))
    if ((flow.hasWrapObstacles || obstacles.length) && !measured.lines[0]?.embedded) {
      const actual = yield* measureDocumentParagraphFlowSteps({ block, list: context.markers.get(block.id), flow,
        measurer: context.measurer, display: context.display, code: context.code, geometry: measured.geometry,
        openingHeight: border.spaceBefore + border.leading, spaceBefore: border.spaceBefore, startY: origin.y + height,
        available: width, maximumRows: whole ? undefined : opening,
        maximumHeight: Math.max(0, flow.fullPageContentHeight - height + firstBefore),
        wrapBands: (y, rowHeight, start, end) => flow.imageWrapBandsAt(y, rowHeight, start, end, obstacles, column),
        measureRow: measureDocumentImageTextRowSteps })
      height += actual.height + (whole ? border.trailing + border.spaceAfter : actual.complete ? border.tailRoom : 0)
      referenceFloor = Math.max(referenceFloor, actual.referenceFloor)
    } else {
      height += plainHeight
      for (const line of whole ? measured.lines : measured.lines.slice(0, opening)) lines.push(line)
    }
    count++
    if (count % DOCUMENT_KEEP_NEXT_YIELD_INTERVAL === 0) yield { completed: at + 1, total: blocks.length }
    // No later member can make an already oversized group fit. Ignore the
    // first before-space here because a physical move can suppress it.
    if (height - firstBefore > flow.fullPageContentHeight + EPSILON) break
    if (linkedTable) {
      const table = yield* measureDocumentTableSteps(following, width, context.markers, context.measurer, 0,
        flow.fullPageContentHeight, context.display, context.code)
      const opening = documentTableOpeningHeight(following, table, flow.fullPageContentHeight)
      height += opening; unobstructedHeight += opening; count++
      // Offset/paragraph padding precede relative table geometry; only the
      // visible first fragment contributes reference floors.
      const contentOpening = documentTableOpeningHeight(following, table, flow.fullPageContentHeight, false)
      for (const line of table.lines) if (line.y < contentOpening) lines.push(line)
      break
    }
    if (!linked) break
  }
  return { height, unobstructedHeight, count, lines, referenceFloor }
}

function reserveTogether(height: () => number, lines: readonly (RawLine | LayoutLine)[], flow: DocumentSectionFlow, referenceFloor = 0): void {
  if (height() <= flow.fullPageContentHeight + EPSILON) flow.advanceToPage(Math.max(referenceFloor, linesFloor(lines, flow)))
  flow.keepContentTogether(height(), height)
}

/** Run before consuming spacing or capturing decoration starts. Measurements
 * are repeated after a move, because a frame boundary can suppress spacing
 * even when the wrap width stays the same. */
export function* prepareDocumentBlockPagination(blocks: readonly DocumentBlock[], index: number, flow: DocumentSectionFlow,
  context: PaginationContext, start: DocumentParagraphFlowStart = flow.paragraphFlowStart(),
  replaySpaceBefore?: number): Generator<DocumentPaginationProgress, void> {
  const block = blocks[index]!
  if (isDocumentStructuredBlock(block) && block.type !== 'columns') {
    const first = block.children?.[0]
    if (!first) return
    if (flow.paginationEnabled && textParagraph(first) && flow.paragraphPagination(first.style).pageBreakBefore) flow.paragraphPageBreakBefore()
    while (true) {
      const column = flow.column, available = column.width, inset = documentDecoratedBlockInsets(block), sum = inset.left + inset.right
      const scale = sum > available - 1 ? Math.max(0, available - 1) / Math.max(1, sum) : 1, width = Math.max(1, available - sum * scale)
      if (textParagraph(first)) {
        const innerContext = { ...context, code: block.code ?? context.code }
        const border = documentParagraphBorderPlan(block.children!, 0, flow.paginationEnabled)
        const before = () => flow.paragraphSpaceBefore(border.spaceBefore, start, false, flow.paragraphPagination(first.style).pageBreakBefore)
        const measured = yield* measureDocumentParagraphSteps(first, context.markers.get(first.id), width, context.measurer, context.display, innerContext.code,
          0, 0, flow.fullPageContentHeight, innerContext.code !== undefined, border.leading)
        const rules = flow.paragraphPagination(first.style), prefix = block.style.spaceBefore + inset.top
        const opening = measured.heights.slice(0, flow.paginationEnabled && rules.widowControl ? 2 : 1).reduce((height, value) => height + value, 0)
        if (flow.paginationEnabled && (rules.keepLines || rules.keepNext)) {
          const chain = yield* measureKeepChainSteps(block.children!, 0, width, flow, innerContext,
            { x: column.x + inset.left * scale, y: flow.cursor + prefix + before() - border.spaceBefore })
          const tail = chain.count === block.children!.length ? inset.bottom + block.style.spaceAfter : 0
          const requested = () => prefix + chain.height - border.spaceBefore + before() + tail
          if (requested() <= flow.fullPageContentHeight + EPSILON
            || prefix + chain.unobstructedHeight - border.spaceBefore + before() + tail <= flow.fullPageContentHeight + EPSILON)
            reserveTogether(requested, chain.lines, flow, chain.referenceFloor)
          else reserveTogether(() => prefix + before() + measured.height + border.trailing + border.spaceAfter, measured.lines, flow)
        } else {
          const requested = () => prefix + before() + opening
            + (measured.lines.length <= (flow.paginationEnabled && rules.widowControl ? 2 : 1) ? border.tailRoom : 0)
          flow.ensureRoom(requested(), requested)
        }
      } else {
        // Object-led containers share the existing table/image measurement;
        // this preflight only ensures that a first visible item can begin.
        const measured = measureDocumentBlockCollections([[block]], { width: available, markers: context.markers, measurer: context.measurer,
          measureTable: measureDocumentTable, maximumObjectHeight: flow.fullPageContentHeight, display: context.display, code: context.code })
        const firstHeight = measured.lines[0]?.height ?? measured.images[0]?.height ?? 1
        flow.ensureRoom(block.style.spaceBefore + inset.top + first.style.spaceBefore + firstHeight)
      }
      if (column === flow.column && Math.abs(available - flow.column.width) <= EPSILON) return
    }
  }
  if (!textParagraph(block)) return
  const rules = flow.paragraphPagination(block.style)
  const border = documentParagraphBorderPlan(blocks, index, flow.paginationEnabled)
  const before = () => flow.paragraphSpaceBefore(replaySpaceBefore ?? border.spaceBefore, start, textParagraph(blocks[index - 1]), rules.pageBreakBefore)
  if (flow.paginationEnabled && rules.pageBreakBefore) flow.paragraphPageBreakBefore()
  if (!border.spaceBefore && !border.leading && !border.trailing && (!flow.paginationEnabled || !rules.keepLines && !rules.keepNext && !rules.widowControl)) return
  while (true) {
    const column = flow.column, width = column.width
    const measured = yield* measureDocumentParagraphSteps(block, context.markers.get(block.id), width, context.measurer, context.display, context.code,
      0, 0, flow.fullPageContentHeight, context.code !== undefined, border.leading)
    if (flow.paginationEnabled && (rules.keepLines || rules.keepNext)) {
      const chain = yield* measureKeepChainSteps(blocks, index, width, flow, context,
        { x: column.x, y: flow.cursor + before() - border.spaceBefore })
      const requested = () => chain.height - border.spaceBefore + before()
      if (requested() <= flow.fullPageContentHeight + EPSILON
        || chain.unobstructedHeight - border.spaceBefore + before() <= flow.fullPageContentHeight + EPSILON)
        reserveTogether(requested, chain.lines, flow, chain.referenceFloor)
      else reserveTogether(() => before() + measured.height + border.trailing + border.spaceAfter, measured.lines, flow)
    } else {
      const opening = measured.heights.slice(0, flow.paginationEnabled && rules.widowControl ? 2 : 1).reduce((height, value) => height + value, 0)
      const requested = () => before() + opening + (measured.lines.length <= (flow.paginationEnabled && rules.widowControl ? 2 : 1) ? border.tailRoom : 0)
      flow.ensureRoom(requested(), requested)
    }
    if (column === flow.column && Math.abs(width - flow.column.width) <= EPSILON) return
  }
}

/** Reserve the successor opening on the current paragraph's last fragment,
 * so even an oversized predecessor can retain a feasible keepNext boundary. */
export function documentParagraphSuccessorHeight(blocks: readonly DocumentBlock[], index: number, flow: DocumentSectionFlow,
  context: PaginationContext, afterY = flow.cursor): number {
  const block = blocks[index]!, next = blocks[index + 1]
  if (!flow.paginationEnabled || !flow.paragraphPagination(block.style).keepNext || !next) return 0
  if (next.type === 'table') {
    const measurement = measureDocumentTable(next, flow.column.width, context.markers, context.measurer, 0,
      flow.fullPageContentHeight, context.display, context.code)
    return documentParagraphBorderPlan(blocks, index, flow.paginationEnabled).spaceAfter
      + documentTableOpeningHeight(next, measurement, flow.fullPageContentHeight)
  }
  if (!textParagraph(next)) return 0
  const rules = flow.paragraphPagination(next.style)
  if (rules.pageBreakBefore) return 0
  const border = documentParagraphBorderPlan(blocks, index + 1, flow.paginationEnabled)
  const previousAfter = documentParagraphBorderPlan(blocks, index, flow.paginationEnabled).spaceAfter
  const startY = afterY + previousAfter
  const placement = documentParagraphFloatingPlacement(next, flow.page, flow.column, flow.location,
    startY + border.spaceBefore, flow.fullPageContentHeight, context.display)
  const obstacles = documentParagraphFloatingObstacles(placement)
  const measured = measureDocumentParagraphLines(next, context.markers.get(next.id), flow.column.width, context.measurer, context.display, context.code,
    0, 0, flow.fullPageContentHeight, context.code !== undefined, border.leading)
  const opening = rules.widowControl ? 2 : 1
  if ((flow.hasWrapObstacles || obstacles.length) && !measured.lines[0]?.embedded) {
    const actual = completeDocumentLayout(measureDocumentParagraphFlowSteps({ block: next, list: context.markers.get(next.id), flow,
      measurer: context.measurer, display: context.display, code: context.code, geometry: paragraphGeometry(next, context.markers.get(next.id), flow.column.width, context.measurer),
      openingHeight: border.spaceBefore + border.leading, spaceBefore: border.spaceBefore, startY,
      maximumRows: rules.keepLines ? undefined : opening,
      wrapBands: (y, height, start, end) => flow.imageWrapBandsAt(y, height, start, end, obstacles), measureRow: measureDocumentImageTextRowSteps }))
    if (rules.keepLines && actual.complete && actual.height + border.trailing + border.spaceAfter <= flow.fullPageContentHeight + EPSILON)
      return previousAfter + actual.height + border.trailing + border.spaceAfter
    const rows = actual.rows.slice(0, opening), complete = actual.complete && rows.length === actual.rows.length
    return previousAfter + rows.reduce((height, row) => height + row.height, 0) + (complete ? border.tailRoom : 0)
  }
  const height = rules.keepLines && measured.height + border.spaceBefore + border.trailing + border.spaceAfter <= flow.fullPageContentHeight + EPSILON
    ? measured.height + border.trailing + border.spaceAfter : measured.heights.slice(0, opening).reduce((sum, value) => sum + value, 0)
      + (measured.lines.length <= opening ? border.tailRoom : 0)
  return previousAfter + border.spaceBefore + height
}
