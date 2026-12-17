import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentCodeConfig } from '../../../domain/model'
import { createRun, runText, sliceRuns, type DocumentRun } from '../model/document-model'
import type { ParagraphListMarker } from '../model/document-lists'
import { codeBlockData } from '../code-blocks/code-blocks'
import { documentCodeTabFont, documentCodeTabGrid, documentCodeTabRun } from '../code-blocks/document-code-tabs'
import { completeDocumentLayout, type DocumentLayout, type DocumentPaginationProgress, type DocumentTextLayoutDisplay, type LayoutImage, type LayoutLine, type LayoutMeasurer, type LayoutRect } from './document-layout-types'
import type { DocumentParagraphDestinationFrame, DocumentParagraphTailRequirement, DocumentSectionFlow } from './document-section-flow'
import { documentPhysicalLineHeight, paragraphLineHeight, positionLine, runFont, wrapRunSteps, type RawLine } from './document-text-layout'
import { documentTocEntryTab, documentTocPageTab } from '../toc/document-toc-layout'
import { documentTocTitleTabs } from '../toc/document-toc-title-tabs'
import { documentParagraphTabs, type DocumentParagraphTabs } from './document-paragraph-tabs'
import { planDocumentParagraphFragment } from './document-pagination-rules'
import { appendDocumentInlineImages, type DocumentImageObstacle } from './document-image-layout'
import { bindDocumentFloatingShapeOrigins, type DocumentFloatingShape } from './document-shape-layout'
import { documentParagraphDirection } from './document-bidi-line'
import { documentEmbeddedBlockHeight } from './document-embedded-layout'
import { bindDocumentParagraphBorderFrame } from './document-paragraph-border'
import { measureDocumentParagraphFlowSteps } from './document-paragraph-flow-measurement'
import { documentParagraphFloatingPlacement } from './document-paragraph-floating'
import { planDocumentParagraphDestinationWidow } from './document-paragraph-widow-layout'

export interface ParagraphGeometry {
  indent: number
  firstIndent: number
  rightIndent: number
  markerIndent?: number
  markerFont?: string
  markerHeight: number
  markerWidth: number
  width: (index: number) => number
}

export function paragraphGeometry(block: DocumentBlock, list: ParagraphListMarker | undefined, available: number, measurer: LayoutMeasurer): ParagraphGeometry {
  const legacyIndent = block.style.indent * 24
  const left = block.style.indentStart ?? legacyIndent
  let indent = left, firstIndent = left + (block.style.indentFirstLine ?? 0) - (block.style.hanging ?? 0)
  let rightIndent = block.style.indentEnd ?? 0
  let markerIndent: number | undefined, markerFont: string | undefined, markerHeight = 0, markerWidth = 0
  if (list) {
    const extra = block.style.indentStart === undefined ? legacyIndent : 0
    indent = list.inset + extra
    rightIndent = list.rightIndent
    markerIndent = list.markerIndent + extra
    markerFont = runFont(createRun('', { fontFamily: list.fontFamily, fontSize: list.fontSize, bold: list.bold, italic: list.italic }))
    markerHeight = list.picture ? list.picture.heightPx ?? list.fontSize * 4 / 3 : list.fontSize * 4 / 3
    markerWidth = list.picture ? list.picture.widthPx ?? markerHeight : measurer.measure(list.marker, markerFont)
    if (list.alignment === 'center') markerIndent -= markerWidth / 2
    else if (list.alignment === 'right' || list.alignment === 'end') markerIndent -= markerWidth
    firstIndent = Math.max(indent, markerIndent + markerWidth + (markerWidth ? list.gap : 0))
  } else if (block.type === DocBlockType.Checklist) {
    indent += 28 * (block.level + 1)
    firstIndent = indent
  } else if (block.type === DocBlockType.Quote) {
    indent += 16
    firstIndent += 16
  }
  return { indent, firstIndent, rightIndent, markerIndent, markerFont, markerHeight, markerWidth,
    width: index => Math.max(1, available - (index === 0 ? firstIndent : indent) - rightIndent) }
}

export function appendListMarker(line: LayoutLine, block: DocumentBlock, list: ParagraphListMarker | undefined, geometry: ParagraphGeometry, left: number, images: LayoutImage[]): void {
  if (!list || geometry.markerIndent === undefined) return
  if (geometry.markerFont) line.markerStyle = { x: left + geometry.markerIndent, width: geometry.markerWidth,
    font: geometry.markerFont, color: list.color, ...(list.picture?.src ? { picture: true as const } : {}) }
  if (list.picture?.src) {
    images.push({ blockId: block.id, listMarkerTarget: { ...line.target }, tableCellId: line.tableCellId, src: list.picture.src, alt: '项目符号', x: left + geometry.markerIndent,
      y: line.y + (line.height - geometry.markerHeight) / 2, width: geometry.markerWidth, height: geometry.markerHeight, page: line.page,
      sectionId: line.sectionId, sectionFragment: line.sectionFragment, column: line.column })
  }
}

export interface DocumentParagraphLineMeasurement {
  geometry: ParagraphGeometry
  lines: RawLine[]
  heights: number[]
  height: number
}

export interface DocumentImageTextRow {
  fragments: Array<{ band: LayoutRect; raw: RawLine }>
  geometry: ParagraphGeometry; height: number; nextOffset: number; complete: boolean
}

/** Physical fragment offset within its owning column or cell. */
export interface DocumentParagraphTabFrame { offsetPx: number; widthPx: number }

/** TOC marker/page ownership remains ahead of the shared paragraph grid. */
export function documentParagraphTextTabs(block: DocumentBlock, display?: DocumentTextLayoutDisplay): DocumentParagraphTabs | undefined {
  const toc = block.metadata.documentToc
  if (toc && typeof toc === 'object' && !Array.isArray(toc) && (toc as Record<string, unknown>).role === 'entry')
    return documentTocTitleTabs(block, display?.tocDefaultTabStop, display?.tocNoTabHangIndent, undefined, display?.tabCharacterGrid)
  return documentParagraphTabs(block, { tabCharacterGrid: display?.tabCharacterGrid, defaultStepPx: display?.tocDefaultTabStop, noTabHangIndent: display?.tocNoTabHangIndent })
}

/** Each fragment consumes the same source suffix once; all share one baseline. */
export function measureDocumentImageTextRow(block: DocumentBlock, list: ParagraphListMarker | undefined, available: number,
  bands: readonly LayoutRect[], measurer: LayoutMeasurer, display?: DocumentTextLayoutDisplay, parentCode?: DocumentCodeConfig,
  lineIndex = 0, baseOffset = 0, maximumImageHeight = Number.MAX_SAFE_INTEGER, nativeTable = parentCode !== undefined,
  paragraphOriginX?: number): DocumentImageTextRow {
  return completeDocumentLayout(measureDocumentImageTextRowSteps(block, list, available, bands, measurer, display,
    parentCode, lineIndex, baseOffset, maximumImageHeight, nativeTable, paragraphOriginX))
}

export function* measureDocumentImageTextRowSteps(block: DocumentBlock, list: ParagraphListMarker | undefined, available: number,
  bands: readonly LayoutRect[], measurer: LayoutMeasurer, display?: DocumentTextLayoutDisplay, parentCode?: DocumentCodeConfig,
  lineIndex = 0, baseOffset = 0, maximumImageHeight = Number.MAX_SAFE_INTEGER,
  nativeTable = parentCode !== undefined, paragraphOriginX?: number): Generator<DocumentPaginationProgress, DocumentImageTextRow> {
  const geometry = paragraphGeometry(block, list, available, measurer), indent = lineIndex === 0 ? geometry.firstIndent : geometry.indent
  const origin = paragraphOriginX ?? (bands[0]?.x ?? indent) - indent
  const fragments: DocumentImageTextRow['fragments'] = []
  let nextOffset = baseOffset, complete = false
  for (const band of bands) {
    const fragmentDisplay = fragments.length && display ? { ...display, leadingLabels: undefined } : display
    const measured = yield* measureDocumentParagraphSteps(block, list, band.width + indent + geometry.rightIndent,
      measurer, fragmentDisplay, parentCode, lineIndex, nextOffset, maximumImageHeight, nativeTable, 0,
      { offsetPx: band.x - origin - indent, widthPx: available }), first = measured.lines[0]!, following = measured.lines[1]
    fragments.push({ band, raw: { ...first, start: nextOffset + first.start, end: nextOffset + first.end,
      glyphs: first.glyphs.map(glyph => ({ ...glyph, offset: nextOffset + glyph.offset, end: nextOffset + glyph.end })) } })
    nextOffset += following?.start ?? first.end
    complete = !following
    if (complete || following!.start > first.end) break
  }
  const ascent = Math.max(0, ...fragments.map(fragment => fragment.raw.ascent ?? fragment.raw.fontHeight * 0.82))
  const descent = Math.max(0, ...fragments.map(fragment => fragment.raw.fontHeight - (fragment.raw.ascent ?? fragment.raw.fontHeight * 0.82)))
  const fontHeight = ascent + descent
  const row = { ...fragments[0]!.raw, fontHeight, glyphs: fragments.flatMap(fragment => fragment.raw.glyphs) }
  const height = documentPhysicalLineHeight([row], 0, lineIndex, geometry.markerHeight, block.style, display, nativeTable)
  for (const fragment of fragments) fragment.raw = { ...fragment.raw, fontHeight, ascent }
  return { fragments, geometry, height, nextOffset, complete }
}

/** Pagination preflight and drawing use the same wrapping, tabs, note labels,
 * code settings and actual line heights. Only geometry is returned here. */
export function measureDocumentParagraphLines(block: DocumentBlock, list: ParagraphListMarker | undefined, available: number,
  measurer: LayoutMeasurer, display?: DocumentTextLayoutDisplay, parentCode?: DocumentCodeConfig,
  lineIndex = 0, baseOffset = 0, maximumImageHeight = Number.MAX_SAFE_INTEGER, nativeTable = parentCode !== undefined, leadingHeight = 0,
  tabFrame?: DocumentParagraphTabFrame): DocumentParagraphLineMeasurement {
  return completeDocumentLayout(measureDocumentParagraphSteps(block, list, available, measurer, display, parentCode, lineIndex, baseOffset, maximumImageHeight, nativeTable, leadingHeight, tabFrame))
}

export function* measureDocumentParagraphSteps(block: DocumentBlock, list: ParagraphListMarker | undefined, available: number,
  measurer: LayoutMeasurer, display?: DocumentTextLayoutDisplay, parentCode?: DocumentCodeConfig, lineIndex = 0, baseOffset = 0,
  maximumImageHeight = Number.MAX_SAFE_INTEGER, nativeTable = parentCode !== undefined, leadingHeight = 0,
  tabFrame?: DocumentParagraphTabFrame): Generator<DocumentPaginationProgress, DocumentParagraphLineMeasurement> {
  const codeData = codeBlockData(block), geometry = paragraphGeometry(block, list, available, measurer)
  const embeddedHeight = documentEmbeddedBlockHeight(block, maximumImageHeight)
  const code = parentCode ?? (codeData ? { language: codeData.language, showLineNumbers: codeData.lineNumbers, tabSize: codeData.tabSize ?? 4, wrap: codeData.wrap ?? true } : undefined)
  const codeTabGrid = code ? documentCodeTabGrid(block, code.tabSize,
    measurer.measure(' '.repeat(code.tabSize), runFont(documentCodeTabRun(documentCodeTabFont(block)))), undefined, nativeTable) : undefined
  const paragraphTabs = code ? undefined : documentParagraphTextTabs(block, display)
  if (paragraphTabs && tabFrame && (!Number.isFinite(tabFrame.offsetPx) || !Number.isFinite(tabFrame.widthPx) || tabFrame.widthPx <= 0))
    throw new RangeError('段落制表网格缺少有效的物理段落坐标。')
  // A floating object can cut away either edge. Measure the occupied part of
  // the physical line from the same edge as its tab grid, within this column.
  const tabOrigin = (index: number) => {
    if ((paragraphTabs?.grid ?? codeTabGrid)?.direction === 'rtl') {
      return geometry.rightIndent + (tabFrame ? tabFrame.widthPx - tabFrame.offsetPx - available : 0)
    }
    return (index + lineIndex === 0 ? geometry.firstIndent : geometry.indent) + (paragraphTabs ? tabFrame?.offsetPx ?? 0 : 0)
  }
  const wrapping = { ...(code ? { softWrap: code.wrap, tabSize: code.tabSize,
    codeTabGrid } : {}), ...(paragraphTabs ? { paragraphTabGrid: paragraphTabs.grid,
    positionedTabFrame: { width: tabFrame?.widthPx ?? available, indentStart: geometry.indent, indentEnd: geometry.rightIndent },
    paragraphTabOffsets: new Set([...paragraphTabs.offsets].filter(offset => offset >= baseOffset).map(offset => offset - baseOffset)) } : {}),
    ...(code || paragraphTabs ? { tabOriginPx: tabOrigin } : {}), maximumImageHeight,
    gridMetrics: block.style.snapToGrid === false ? undefined : display?.gridMetrics,
    direction: documentParagraphDirection(block), paragraphRuns: block.runs, sourceOffset: baseOffset,
    combControls: display?.combControls?.get(block.id) }
  const pageTab = documentTocPageTab(block)
  const entryTab = documentTocEntryTab(block, measurer, (paragraphTabs ? tabFrame?.widthPx ?? available : available) - geometry.rightIndent,
    { titleTabOffsets: display?.tocTitleTabOffsets, noTabHangIndent: display?.tocNoTabHangIndent })
  const tabs = [...(entryTab ? [entryTab] : []), ...(pageTab ? pageTab.stops.map(stop => ({ ...stop, offset: pageTab.offset })) : [])]
  const rightTabs = (index: number) => tabs.filter(stop => stop.offset >= baseOffset).map(stop => ({ ...stop,
    offset: stop.offset - baseOffset,
    ...(stop.right === undefined ? {} : { right: Math.max(0, stop.right - tabOrigin(index)) }),
  }))
  const remaining = baseOffset === 0 ? block.runs as DocumentRun[] : sliceRuns(block.runs as DocumentRun[], baseOffset, runText(block.runs).length, true)
  if (!remaining.length && block.runs.length) remaining.push({ ...block.runs.at(-1)!, text: '' })
  let lines = yield* wrapRunSteps(remaining, index => geometry.width(index + lineIndex), measurer, block.style.wordWrap === true, undefined, tabs.length ? rightTabs : undefined,
    { ...display, leading: lineIndex === 0 && baseOffset === 0 ? display?.leadingLabels?.get(block.id) : undefined,
      bodyLabels: display?.positionedNoteLabels?.get(block.id) },
    embeddedHeight === undefined ? wrapping : { ...wrapping, softWrap: false })
  if (embeddedHeight !== undefined) {
    // The label remains one logical source range even when it contains hard
    // breaks. The child owns the visible box, rather than each label line
    // reserving another full child viewport or dropping the remaining text.
    const first = lines[0]!
    lines = [{ ...first, embedded: true, end: remaining.reduce((sum, run) => sum + run.text.length, 0),
      glyphs: lines.flatMap(line => line.glyphs), width: lines.reduce((sum, line) => sum + line.width, 0),
      fontHeight: Math.max(...lines.map(line => line.fontHeight)),
      ascent: Math.max(...lines.map(line => line.ascent ?? line.fontHeight * 0.82)) }]
  }
  const heights = lines.map((_, index) => (embeddedHeight
    ?? documentPhysicalLineHeight(lines, index, index + lineIndex, geometry.markerHeight, block.style, display, nativeTable))
    + (index + lineIndex === 0 ? leadingHeight : 0))
  return { geometry, lines, heights, height: heights.reduce((sum, value) => sum + value, 0) }
}

export interface DocumentParagraphContinuation { offset: number; lineIndex: number; spaceBefore?: number }

export function* layoutDocumentParagraphSteps(block: DocumentBlock, list: ParagraphListMarker | undefined, flow: DocumentSectionFlow,
  result: DocumentLayout, measurer: LayoutMeasurer, display?: DocumentTextLayoutDisplay, parentCode?: DocumentCodeConfig,
  trailingHeight: number | ((contentHeight?: number, destination?: DocumentParagraphDestinationFrame) => number | DocumentParagraphTailRequirement) = 0,
  continuation?: DocumentParagraphContinuation, leadingHeight = 0,
  openingSpaceBefore?: (destination?: DocumentParagraphDestinationFrame) => number): Generator<DocumentPaginationProgress, void> {
  const codeData = codeBlockData(block), text = runText(block.runs)
  let spaceBefore = continuation?.lineIndex ? 0 : openingSpaceBefore?.() ?? 0
  let openingHeight = leadingHeight + spaceBefore
  const tailRequirement = (contentHeight = 0, destination?: DocumentParagraphDestinationFrame): DocumentParagraphTailRequirement => {
    const value = typeof trailingHeight === 'function' ? trailingHeight(contentHeight, destination) : trailingHeight
    return typeof value === 'number' ? { height: value, referenceFloor: 0 } : value
  }
  const tailHeight = (contentHeight = 0, destination?: DocumentParagraphDestinationFrame) => tailRequirement(contentHeight, destination).height
  const embeddedHeight = documentEmbeddedBlockHeight(block, flow.fullPageContentHeight)
  if (embeddedHeight !== undefined) {
    let band: ReturnType<DocumentSectionFlow['imageWrapBand']>, leading = 0
    while (true) {
      const column = flow.column
      spaceBefore = continuation?.lineIndex ? 0 : openingSpaceBefore?.() ?? 0
      leading = continuation?.lineIndex ? 0 : leadingHeight + spaceBefore
      const contentHeight = () => embeddedHeight + (continuation?.lineIndex ? 0 : leadingHeight + (openingSpaceBefore?.() ?? 0))
      const tail = tailRequirement(contentHeight())
      if (contentHeight() + tail.height <= flow.fullPageContentHeight + 1e-6) flow.advanceToPage(tail.referenceFloor)
      if (column !== flow.column) continue
      flow.ensureRoom(embeddedHeight + leading + tailHeight(embeddedHeight + leading),
        () => contentHeight() + tailHeight(contentHeight()))
      if (column !== flow.column) continue
      band = flow.imageWrapBand(embeddedHeight + leading - spaceBefore, continuation?.lineIndex ? undefined : openingSpaceBefore)
      if (column === flow.column) break
    }
    const measured = yield* measureDocumentParagraphSteps(block, undefined, band.width, measurer, display,
      undefined, 0, 0, flow.fullPageContentHeight)
    const raw = measured.lines[0]!
    const line = positionLine(raw, { blockId: block.id }, band.x, flow.cursor + leading, band.width,
      measured.heights[0]!, flow.page.index, 'left', false)
    Object.assign(line, flow.location)
    if (!continuation?.lineIndex) line.paragraphSpaceBefore = spaceBefore
    bindDocumentParagraphBorderFrame(line, flow.column.x, flow.column.width, measured.geometry, flow.column.y, flow.column.y + flow.column.height)
    result.lines.push(line)
    flow.consume(measured.heights[0]! + leading)
    return
  }
  const flowKey = () => `${flow.page.index}:${flow.location.sectionFragment}:${flow.column.index}`
  let floatingFrame = '', floatingCommitted = false
  const floating: Array<{ image: LayoutImage; obstacle?: DocumentImageObstacle }> = []
  const floatingShapes: DocumentFloatingShape[] = []
  let floatingShapesPage = flow.page.index
  const synchronizeFloatingFrame = () => {
    if (floatingCommitted || floatingFrame === flowKey()) return
    for (const placed of floating) {
      if (placed.obstacle) flow.removeImageObstacle(placed.obstacle, placed.image.page)
      const index = result.images.indexOf(placed.image)
      if (index >= 0) result.images.splice(index, 1)
    }
    for (const placed of floatingShapes) if (placed.obstacle) flow.removeImageObstacle(placed.obstacle, floatingShapesPage)
    floatingShapes.length = 0
    floatingShapesPage = flow.page.index
    floating.length = 0; floatingFrame = flowKey()
    const placement = documentParagraphFloatingPlacement(block, flow.page, flow.column, flow.location,
      flow.cursor + spaceBefore, flow.fullPageContentHeight, display)
    for (const placed of placement.images) {
      if (!placed.grouped) result.images.push(placed.image)
      if (placed.obstacle) flow.addImageObstacle(placed.obstacle, placed.image.blockId)
      floating.push(placed)
    }
    for (const placed of placement.shapes) {
      floatingShapes.push(placed)
      if (placed.obstacle) flow.addImageObstacle(placed.obstacle, placed.shapeId.startsWith('chart:') ? placed.shapeId.slice(6) : placed.shapeId)
    }
  }
  synchronizeFloatingFrame()
  const retainBlockedFloatingAnchor = (frame: string, cursor: number, height: number) => {
    if (!floatingCommitted && [...floating, ...floatingShapes].some(placed => placed.obstacle) && (frame !== flowKey()
      || flow.cursor > cursor + 1e-6 && flow.cursor + height > flow.column.y + flow.column.height + 1e-6)) floatingCommitted = true
  }
  let lineIndex = continuation?.lineIndex ?? 0, baseOffset = continuation?.offset ?? 0
  const ensureRoom = (height: number, includesTail = false, contentHeight = 0) => {
    const tail = includesTail ? tailHeight(contentHeight) : 0
    flow.ensureRoom(height, () => {
      const openingDifference = lineIndex === 0 ? (openingSpaceBefore?.() ?? 0) - spaceBefore : 0
      return height + openingDifference + (includesTail ? tailHeight(contentHeight + openingDifference) - tail : 0)
    })
  }
  const hasParagraphTabs = !codeData && !parentCode && !!documentParagraphTextTabs(block, display)
  let available = flow.column.width, measuredTabOffset = 0, measuredTabWidth = flow.column.width
  let measured = yield* measureDocumentParagraphSteps(block, list, available, measurer, display, parentCode, lineIndex, baseOffset,
    flow.fullPageContentHeight, parentCode !== undefined, openingHeight)
  let geometry = measured.geometry, lines = measured.lines, rawIndex = 0, fragmentEnd = -1
  let fragmentKey = '', imageBandHeightFloor = 0, checkedKeepFrame = '', wrappedPlanFrame = '', wrappedPlanEnd = -1
  let widowDestinationKey = '', widowDestination: DocumentParagraphDestinationFrame | undefined
  const pagination = flow.paragraphPagination(block.style)
  const trackLines = measured.lines.length >= 32
  const firstLine = lineIndex
  let reportedLine = -1
  while (rawIndex < lines.length) {
    if (lineIndex === 0) {
      const nextBefore = openingSpaceBefore?.() ?? 0, difference = nextBefore - spaceBefore
      measured.heights[0] = measured.heights[0]! + difference
      measured.height += difference
      imageBandHeightFloor = Math.max(0, imageBandHeightFloor + difference)
      spaceBefore = nextBefore; openingHeight = leadingHeight + spaceBefore
    }
    const completed = lineIndex - firstLine
    if (trackLines && reportedLine !== completed) {
      yield { phase: 'paragraph-lines', completed, total: completed + lines.length - rawIndex }
      reportedLine = completed
    }
    synchronizeFloatingFrame()
    const currentKey = flowKey()
    if (wrappedPlanFrame === currentKey && lineIndex === wrappedPlanEnd) { flow.nextColumn(); fragmentEnd = -1; continue }
    if (fragmentEnd >= 0 && rawIndex === fragmentEnd && currentKey === fragmentKey) { flow.nextColumn(); fragmentEnd = -1; continue }
    const raw = lines[rawIndex]!
    const leading = lineIndex === 0 ? openingHeight : 0
    const wholeGeometry = paragraphGeometry(block, list, flow.column.width, measurer), wholeIndent = lineIndex === 0 ? wholeGeometry.firstIndent : wholeGeometry.indent
    if (lineIndex === 0 && flow.paginationEnabled && (pagination.keepLines || pagination.keepNext) && checkedKeepFrame !== currentKey) {
      let actual: { height: number; referenceFloor: number }
      if (flow.hasWrapObstacles) actual = yield* measureDocumentParagraphFlowSteps({ block, list, flow, measurer, display,
        code: parentCode, geometry: wholeGeometry, openingHeight, spaceBefore, measureRow: measureDocumentImageTextRowSteps })
      else {
        const full = Math.abs(available - flow.column.width) < 1e-6 ? measured : yield* measureDocumentParagraphSteps(block,
          list, flow.column.width, measurer, display, parentCode, 0, 0, flow.fullPageContentHeight, parentCode !== undefined, openingHeight)
        actual = { height: full.height, referenceFloor: flow.referencePageFloor(full.lines.flatMap(line =>
          line.glyphs.filter(glyph => glyph.note?.role === 'reference').map(glyph => glyph.run.id))) }
      }
      checkedKeepFrame = currentKey
      const trailing = tailRequirement(actual.height), required = actual.height + trailing.height
      if (required <= flow.fullPageContentHeight + 1e-6) flow.advanceToPage(Math.max(actual.referenceFloor, trailing.referenceFloor))
      const currentRequired = () => {
        const height = actual.height - spaceBefore + (openingSpaceBefore?.() ?? 0)
        return height + tailHeight(height)
      }
      flow.keepContentTogether(currentRequired(), currentRequired)
      if (currentKey !== flowKey()) { fragmentEnd = -1; continue }
    }
    if (flow.paginationEnabled && pagination.widowControl && widowDestinationKey !== currentKey) {
      widowDestination = flow.paragraphDestinationDependsOnCursor ? undefined : flow.nextParagraphFrame(); widowDestinationKey = currentKey
    }
    if (flow.paginationEnabled && pagination.widowControl && wrappedPlanFrame !== currentKey
      && (flow.hasWrapObstacles || flow.paragraphDestinationDependsOnCursor || widowDestination?.nextAfterContent
        || widowDestination && Math.abs(widowDestination.column.width - flow.column.width) > 1e-6)) {
      const actual = yield* measureDocumentParagraphFlowSteps({ block, list, flow, measurer, display, code: parentCode,
        geometry: wholeGeometry, openingHeight, spaceBefore, lineIndex, offset: baseOffset + raw.start,
        maximumHeight: flow.remainingContentHeight, overflowRows: 2, measureRow: measureDocumentImageTextRowSteps })
      const terminal = actual.complete ? tailRequirement(actual.height) : { height: 0, referenceFloor: 0 }
      const heights = actual.rows.map(row => row.height), tail = terminal.height
      if (actual.complete && heights.at(-1)! + tail <= flow.fullPageContentHeight + 1e-6)
        actual.rows.at(-1)!.referenceFloor = Math.max(actual.rows.at(-1)!.referenceFloor, terminal.referenceFloor)
      const plan = yield* planDocumentParagraphDestinationWidow({ block, list, flow, destination: widowDestination, current: actual,
        lineIndex, openingHeight, spaceBefore, destinationSpaceBefore: destination => openingSpaceBefore?.(destination) ?? spaceBefore,
        trailingHeight: tailHeight(actual.height), destinationTrailingHeight: tailRequirement,
        measurer, display, code: parentCode, moveFloating: !floatingCommitted && lineIndex === 0,
        floatingObstacles: [...floating, ...floatingShapes].flatMap(item => item.obstacle ? [item.obstacle] : []),
        geometry: width => paragraphGeometry(block, list, width, measurer), measureRow: measureDocumentImageTextRowSteps })
      if (plan.moveToNext) { flow.nextColumn(); fragmentEnd = -1; continue }
      if (!plan.lineCount && plan.requiredHeight <= flow.fullPageContentHeight + 1e-6
        && (!flow.atFullColumnStart || plan.requiredHeight <= flow.remainingContentHeight + 1e-6)) {
        ensureRoom(plan.requiredHeight, actual.complete && plan.requiredHeight >= actual.height + tail - 1e-6, actual.height)
        fragmentEnd = -1; continue
      }
      let take = Math.max(1, plan.lineCount)
      const future = actual.rows.slice(0, take).findIndex(row => row.referenceFloor > flow.page.index)
      if (future >= 0 && future < 2 && heights[0]! + (heights[1] ?? 0) <= flow.fullPageContentHeight + 1e-6) {
        flow.advanceToPage(actual.rows[future]!.referenceFloor); fragmentEnd = -1; continue
      }
      if (future === 0) { flow.advanceToPage(actual.rows[0]!.referenceFloor); fragmentEnd = -1; continue }
      if (future >= 0) take = Math.min(take, Math.max(1, future))
      wrappedPlanFrame = currentKey; wrappedPlanEnd = lineIndex + take; fragmentEnd = -1
    }
    const minimumHeight = paragraphLineHeight(Math.max(block.runs[0]?.fontSize ? block.runs[0].fontSize * 4 / 3 : 14.67,
      lineIndex === 0 ? wholeGeometry.markerHeight : 0), block.style, display, parentCode !== undefined) + leading
    ensureRoom(Math.max(minimumHeight, imageBandHeightFloor))
    if (currentKey !== flowKey()) { fragmentEnd = -1; continue }
    const beforeWrapCursor = flow.cursor
    const readingBands = flow.imageWrapBands(Math.max(minimumHeight, imageBandHeightFloor) - (lineIndex === 0 ? spaceBefore : 0),
      wholeIndent, wholeGeometry.rightIndent, lineIndex === 0 ? openingSpaceBefore : undefined)
    // A full-column float can own an otherwise textless frame. Retain that
    // anchor when wrapping sends the first text below it to a later frame.
    retainBlockedFloatingAnchor(currentKey, beforeWrapCursor, Math.max(minimumHeight, imageBandHeightFloor))
    if (currentKey !== flowKey()) { fragmentEnd = -1; continue }
    if (readingBands.length > 1) {
      const rowStart = baseOffset + raw.start, row = yield* measureDocumentImageTextRowSteps(block, list, flow.column.width, readingBands,
        measurer, display, parentCode, lineIndex, rowStart, flow.fullPageContentHeight, parentCode !== undefined, flow.column.x)
      const occupiedHeight = row.height + leading
      if (occupiedHeight > Math.max(minimumHeight, imageBandHeightFloor) + 1e-6) { imageBandHeightFloor = occupiedHeight; continue }
      const beforeFrame = flowKey(), referenceFloor = flow.referencePageFloor(row.fragments.flatMap(fragment =>
        fragment.raw.glyphs.filter(glyph => glyph.note?.role === 'reference').map(glyph => glyph.run.id)))
      flow.advanceToPage(referenceFloor)
      if (beforeFrame !== flowKey()) { fragmentEnd = -1; continue }
      const terminal = row.complete ? tailRequirement(occupiedHeight) : { height: 0, referenceFloor: 0 }
      const requiredHeight = occupiedHeight + terminal.height
      if (requiredHeight <= flow.fullPageContentHeight + 1e-6) flow.advanceToPage(terminal.referenceFloor)
      if (beforeFrame !== flowKey()) { fragmentEnd = -1; continue }
      if (requiredHeight <= flow.fullPageContentHeight + 1e-6) ensureRoom(requiredHeight, row.complete, occupiedHeight)
      else ensureRoom(occupiedHeight)
      if (beforeFrame !== flowKey()) { fragmentEnd = -1; continue }
      const rowKey = `${block.id}:${flow.page.index}:${flow.location.sectionFragment}:${flow.column.index}:${rowStart}`
      if (lineIndex === 0 && block.type === DocBlockType.Heading) result.headings.push({ id: block.id, text, level: block.level || 1, y: flow.cursor + leading, page: flow.page.index })
      for (const [fragmentIndex, fragment] of row.fragments.entries()) {
        const first = lineIndex === 0 && fragmentIndex === 0
        const line = positionLine(fragment.raw, { blockId: block.id }, fragment.band.x, flow.cursor + leading, fragment.band.width,
          row.height, flow.page.index, block.style.align, !row.complete, first ? list?.marker ?? (block.type === DocBlockType.Quote ? '│' : undefined) : undefined)
        Object.assign(line, flow.location, { rowKey, fragmentIndex, fragmentCount: row.fragments.length })
        if (first) line.paragraphSpaceBefore = spaceBefore
        if (first) appendListMarker(line, block, list, wholeGeometry, fragment.band.x - wholeIndent, result.images)
        if (codeData) {
          line.codeBlock = { language: codeData.language, lineNumber: lineIndex + 1, numberVisible: fragmentIndex === 0 }
          line.x += 8; line.width = Math.max(2, line.width - 16); for (const glyph of line.glyphs) glyph.x += 8
          if (line.tabBars) line.tabBars = line.tabBars.map(position => position + 8)
        }
        if (first && block.type === DocBlockType.Checklist) line.checklist = { blockId: block.id, checked: block.checklist?.checked === true }
        bindDocumentParagraphBorderFrame(line, flow.column.x, flow.column.width, wholeGeometry, flow.column.y, flow.column.y + flow.column.height)
        bindDocumentFloatingShapeOrigins(line, floatingShapes)
        appendDocumentInlineImages(line, result.images)
        result.lines.push(line)
        if (first) appendNoteSeparator(block, wholeGeometry, flow, result, line)
      }
      floatingCommitted = true
      flow.consume(occupiedHeight)
      baseOffset = row.nextOffset; lineIndex++; rawIndex = 0; fragmentEnd = -1; imageBandHeightFloor = 0
      available = flow.column.width; measuredTabOffset = 0; measuredTabWidth = flow.column.width
      measured = yield* measureDocumentParagraphSteps(block, list, available, measurer, display, parentCode, lineIndex, baseOffset,
        flow.fullPageContentHeight, parentCode !== undefined, openingHeight)
      geometry = measured.geometry; lines = row.complete ? [] : measured.lines
      continue
    }
    const textHeight = documentPhysicalLineHeight(lines, rawIndex, lineIndex, geometry.markerHeight, block.style, display, parentCode !== undefined), height = textHeight + leading
    const beforeFrame = flowKey()
    flow.advanceToPage(flow.referencePageFloor(raw.glyphs.filter(glyph => glyph.note?.role === 'reference').map(glyph => glyph.run.id)))
    ensureRoom(height)
    if (beforeFrame !== flowKey()) { fragmentEnd = -1; continue }
    imageBandHeightFloor = Math.max(imageBandHeightFloor, height)
    const beforeActualWrapCursor = flow.cursor
    const actualBands = flow.imageWrapBands(imageBandHeightFloor - (lineIndex === 0 ? spaceBefore : 0),
      wholeIndent, wholeGeometry.rightIndent, lineIndex === 0 ? openingSpaceBefore : undefined), imageBand = actualBands[0]!
    retainBlockedFloatingAnchor(beforeFrame, beforeActualWrapCursor, imageBandHeightFloor)
    if (beforeFrame !== flowKey()) { fragmentEnd = -1; continue }
    if (actualBands.length > 1) continue
    const measurementWidth = imageBand.width + wholeIndent + wholeGeometry.rightIndent
    const tabOffset = hasParagraphTabs ? imageBand.x - flow.column.x - wholeIndent : 0
    if (Math.abs(available - measurementWidth) > 1e-6 || hasParagraphTabs
      && (Math.abs(measuredTabOffset - tabOffset) > 1e-6 || Math.abs(measuredTabWidth - flow.column.width) > 1e-6)) {
      // A continuous section can retain the old page's margins until overflow.
      // Rewrap only the unplaced suffix, with its original UTF-16 positions.
      baseOffset += raw.start
      available = measurementWidth
      measuredTabOffset = tabOffset; measuredTabWidth = flow.column.width
      measured = yield* measureDocumentParagraphSteps(block, list, available, measurer, display, parentCode, lineIndex, baseOffset,
        flow.fullPageContentHeight, parentCode !== undefined, openingHeight,
        hasParagraphTabs ? { offsetPx: tabOffset, widthPx: flow.column.width } : undefined)
      geometry = measured.geometry; lines = measured.lines; rawIndex = 0; fragmentEnd = -1
      continue
    }
    const key = `${flow.page.index}:${flow.location.sectionFragment}:${flow.column.index}`
    if (wrappedPlanFrame !== key && (fragmentEnd < 0 || fragmentKey !== key)) {
      const contentHeight = measured.heights.slice(rawIndex).reduce((sum, value) => sum + value, 0), terminal = tailRequirement(contentHeight), trailing = terminal.height
      const plan = planDocumentParagraphFragment(measured.heights, rawIndex, flow.remainingContentHeight,
        flow.fullPageContentHeight, flow.paginationEnabled && pagination.widowControl, trailing)
      if (!plan.lineCount && plan.requiredHeight <= flow.fullPageContentHeight + 1e-6
        && (!flow.atFullColumnStart || plan.requiredHeight <= flow.remainingContentHeight + 1e-6)) {
        const remainingHeight = measured.heights.slice(rawIndex).reduce((sum, value) => sum + value, trailing)
        ensureRoom(plan.requiredHeight, plan.requiredHeight >= remainingHeight - 1e-6, contentHeight); fragmentEnd = -1; continue
      }
      let take = Math.max(1, plan.lineCount)
      // A retained note reference floor is a stronger physical boundary. Move
      // a two-line opening together when the first reference would isolate it.
      const future = lines.slice(rawIndex, rawIndex + take).map((line, index) => ({ index,
        floor: Math.max(flow.referencePageFloor(line.glyphs.filter(glyph => glyph.note?.role === 'reference').map(glyph => glyph.run.id)),
          rawIndex + index === lines.length - 1 && measured.heights.at(-1)! + trailing <= flow.fullPageContentHeight + 1e-6 ? terminal.referenceFloor : 0) }))
        .find(value => value.floor > flow.page.index)
      if (future && future.index < 2 && flow.paginationEnabled && pagination.widowControl
        && (measured.heights[rawIndex]! + (measured.heights[rawIndex + 1] ?? 0)) <= flow.fullPageContentHeight + 1e-6) {
        flow.advanceToPage(future.floor); fragmentEnd = -1; continue
      }
      if (future) take = Math.min(take, Math.max(1, future.index))
      if (future?.index === 0) { flow.advanceToPage(future.floor); fragmentEnd = -1; continue }
      fragmentEnd = rawIndex + take; fragmentKey = key
    }
    if (lineIndex === 0 && block.type === DocBlockType.Heading) result.headings.push({ id: block.id, text, level: block.level || 1, y: flow.cursor + leading, page: flow.page.index })
    const marker = lineIndex === 0 ? list?.marker ?? (block.type === DocBlockType.Quote ? '│' : undefined) : undefined
    const line = positionLine({ ...raw, start: baseOffset + raw.start, end: baseOffset + raw.end,
      glyphs: raw.glyphs.map(glyph => ({ ...glyph, offset: baseOffset + glyph.offset, end: baseOffset + glyph.end })) },
    { blockId: block.id }, imageBand.x, flow.cursor + leading, geometry.width(lineIndex), textHeight, flow.page.index,
    block.style.align, rawIndex < lines.length - 1, marker)
    Object.assign(line, flow.location)
    if (lineIndex === 0) line.paragraphSpaceBefore = spaceBefore
    if (lineIndex === 0) appendListMarker(line, block, list, geometry, imageBand.x - wholeIndent, result.images)
    if (codeData) {
      line.codeBlock = { language: codeData.language, lineNumber: lineIndex + 1 }
      line.x += 8
      line.width = Math.max(2, line.width - 16)
      for (const glyph of line.glyphs) glyph.x += 8
      if (line.tabBars) line.tabBars = line.tabBars.map(position => position + 8)
    }
    if (lineIndex === 0 && block.type === DocBlockType.Checklist) line.checklist = { blockId: block.id, checked: block.checklist?.checked === true }
    bindDocumentParagraphBorderFrame(line, flow.column.x, flow.column.width, wholeGeometry, flow.column.y, flow.column.y + flow.column.height)
    bindDocumentFloatingShapeOrigins(line, floatingShapes)
    appendDocumentInlineImages(line, result.images)
    result.lines.push(line)
    if (lineIndex === 0) appendNoteSeparator(block, geometry, flow, result, line)
    floatingCommitted = true
    flow.consume(height)
    imageBandHeightFloor = 0
    rawIndex++; lineIndex++
  }
  if (trackLines) yield { phase: 'paragraph-lines', completed: lineIndex - firstLine, total: lineIndex - firstLine }
}

function appendNoteSeparator(block: DocumentBlock, geometry: ParagraphGeometry, flow: DocumentSectionFlow, result: DocumentLayout, line: LayoutLine): void {
  if (!block.metadata.noteSeparator || typeof block.metadata.noteSeparator !== 'object') return
  const separator = block.metadata.noteSeparator, fraction = Reflect.get(separator, 'widthFraction'), color = Reflect.get(separator, 'color')
  const fieldType = Reflect.get(separator, 'fieldType')
  if (Reflect.get(separator, 'version') === 1 && (fieldType === 'FOOTNOTE_SEPARATOR' || fieldType === 'FOOTNOTE_CONTINUATION_SEPARATOR')) {
    const em = block.runs[0]!.fontSize * 4 / 3, thickness = em / 20
    result.dividers.push({ blockId: block.id, x: flow.column.x + geometry.firstIndent, y: line.baseline - em / 4 - thickness / 2,
      width: fieldType === 'FOOTNOTE_SEPARATOR' ? Math.min(192, flow.column.width) : flow.column.width,
      height: thickness, noteSeparator: true, page: flow.page.index, ...flow.location, ...(typeof color === 'string' ? { color } : {}) })
    return
  }
  if (Reflect.get(separator, 'version') === 1 && typeof fraction === 'number' && Number.isFinite(fraction) && fraction >= 0 && fraction <= 1) {
    result.dividers.push({ blockId: block.id, x: flow.column.x + geometry.firstIndent, y: line.y + Math.max(1, line.height - 2), width: geometry.width(0) * fraction,
      height: 1, page: flow.page.index, ...flow.location, ...(typeof color === 'string' ? { color } : {}) })
  }
}
