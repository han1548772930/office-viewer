import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentBlock } from '../../../domain/model'
import { runText } from '../model/document-model'
import { documentTextFieldParagraphs } from '../model/document-text-fields'
import { isDocumentStructuredBlock } from '../model/document-structural-blocks'
import { documentDecoratedBlockInsets, documentColumnMetrics, documentColumnWidths, documentInsetFrame } from '../model/document-structural-geometry'
import type { DocumentParagraphDestinationFrame, DocumentSectionFlow } from './document-section-flow'
import { documentKeepContentRequirement } from './document-pagination-rules'
import type { DocumentLayout, LayoutColumn, LayoutFlowLocation, LayoutPage, LayoutRect } from './document-layout-types'
import { documentQuoteLineColor } from '../model/document-structured-appearance'
import { documentLayoutAppendCheckpoint } from './document-layout-checkpoint'
import { DocumentColumnNoteCapacity } from './document-column-note-capacity'
import { DocumentFrameReplayBudget } from './document-frame-replay'

type AppendChildren = (blocks: DocumentBlock[], flow: DocumentSectionFlow, trailingInset?: number) => void
type Positioned = LayoutRect & Partial<LayoutFlowLocation> & { page: number }
const locationKey = (value: Pick<Positioned, 'page' | 'sectionFragment' | 'column'>) => `${value.page}:${value.sectionFragment ?? 0}:${value.column ?? 0}`
const cursorLocation = (flow: DocumentSectionFlow) => ({ ...flow.location, page: flow.page.index, cursor: flow.cursor })
const offsets = (layout: DocumentLayout) => ({ lines: layout.lines.length, cells: layout.cells.length, images: layout.images.length,
  dividers: layout.dividers.length, fragments: layout.tableFragments?.length ?? 0, containers: layout.containers?.length ?? 0,
  sourceBreaks: layout.sourceBreaks?.length ?? 0, structures: layout.structureFragments?.length ?? 0 })
const physicalColumns = (flow: DocumentSectionFlow) => flow.pages.flatMap(page => page.sections.flatMap(section => section.columns.map(column => ({
  key: locationKey({ page: page.index, sectionFragment: section.fragment, column: column.index }), page, section, column,
}))))

/** Publish the actual frames occupied by one native structure row. Source
 * completion is captured before reserving its minimum, never inferred from
 * the absence of glyphs in a later page. */
function appendStructureSources(block: DocumentBlock, flow: DocumentSectionFlow, result: DocumentLayout,
  start: ReturnType<typeof cursorLocation>, end: ReturnType<typeof cursorLocation>,
  contentEnds: Array<ReturnType<typeof cursorLocation>>, row = 0, columnId?: string): void {
  const frames = physicalColumns(flow), first = frames.findIndex(frame => frame.key === locationKey(start)),
    last = frames.findIndex(frame => frame.key === locationKey(end))
  if (first < 0 || last < first) throw new RangeError('结构行缺少真实的物理来源帧。')
  const occupied = frames.slice(first, last + 1).map((frame, index, sequence) => ({ ...frame,
    top: index === 0 ? start.cursor : frame.column.y,
    bottom: index === sequence.length - 1 ? end.cursor : frame.column.y + frame.column.height }))
  const rowHeight = occupied.reduce((sum, frame) => sum + Math.max(0, frame.bottom - frame.top), 0)
  const endings = contentEnds.map(end => ({ frame: frames.findIndex(frame => frame.key === locationKey(end)), cursor: end.cursor }))
  if (endings.some(end => end.frame < first || end.frame > last)) throw new RangeError('结构内容来源不在所属行的物理帧内。')
  let consumedHeight = 0
  const fragments = result.structureFragments ?? (result.structureFragments = [])
  for (const [index, frame] of occupied.entries()) {
    const { page, section, column } = frame, height = Math.max(0, frame.bottom - frame.top)
    fragments.push({ blockId: block.id, kind: block.type as 'quote' | 'callout' | 'code' | 'columns', page: page.index, row,
      ...(columnId ? { columnId } : {}), x: column.x, y: frame.top, width: column.width, height,
      sectionId: section.sectionId, sectionFragment: section.fragment, column: column.index, consumedHeight, rowHeight,
      contentComplete: endings.every(end => end.frame < first + index || end.frame === first + index && end.cursor <= frame.top + 1e-6),
      first: index === 0, last: index === occupied.length - 1 })
    consumedHeight += height
  }
}

/** Large minimums occupy real subsequent frames, including empty frames, rather than overflowing one page. */
function reserveColumnMinimum(flow: DocumentSectionFlow, start: ReturnType<typeof cursorLocation>, minHeight: number): void {
  const frames = physicalColumns(flow), first = frames.findIndex(frame => frame.key === locationKey(start)), last = frames.findIndex(frame => frame.key === locationKey(cursorLocation(flow)))
  const used = first === last ? flow.cursor - start.cursor : first < 0 || last < first ? 0
    : frames.slice(first, last + 1).reduce((sum, frame, index, sequence) => sum + (index === 0 ? frame.column.y + frame.column.height - start.cursor
      : index === sequence.length - 1 ? flow.cursor - frame.column.y : frame.column.height), 0)
  let remaining = Math.max(0, minHeight - used)
  while (remaining > 1e-6) {
    const capacity = Math.max(0, flow.column.y + flow.column.height - flow.cursor)
    if (capacity <= 1e-6) { flow.nextColumn(); continue }
    const height = Math.min(remaining, capacity); flow.consume(height); remaining -= height
    if (remaining > 1e-6) flow.nextColumn()
  }
}

export { DOCUMENT_COLUMN_HORIZONTAL_PADDING, DOCUMENT_COLUMN_MIN_HEIGHT } from '../model/document-structural-blocks'
export { documentDecoratedBlockInsets, documentColumnMetrics, documentColumnWidths } from '../model/document-structural-geometry'

function appendContainerDecorations(block: DocumentBlock, flow: DocumentSectionFlow, result: DocumentLayout,
  start: ReturnType<typeof cursorLocation>, from: ReturnType<typeof offsets>): void {
  const items: Positioned[] = [...result.lines.slice(from.lines), ...result.cells.slice(from.cells), ...result.images.slice(from.images),
    ...result.dividers.slice(from.dividers), ...(result.tableFragments?.slice(from.fragments) ?? [])]
  const firstLineByFrame = new Map<string, number>()
  if (block.callout?.showIcon) for (const line of result.lines.slice(from.lines)) {
    const frame = locationKey(line)
    if (!firstLineByFrame.has(frame)) firstLineByFrame.set(frame, line.y)
  }
  const frames = physicalColumns(flow), first = frames.findIndex(frame => frame.key === locationKey(start)), last = frames.findIndex(frame => frame.key === locationKey(cursorLocation(flow)))
  const keys = first >= 0 && last >= first ? frames.slice(first, last + 1).map(frame => frame.key)
    : [...new Set([locationKey(start), ...items.map(locationKey), locationKey(cursorLocation(flow))])]
  const end = cursorLocation(flow), decorations = result.containers ?? (result.containers = [])
  for (const [index, key] of keys.entries()) {
    // Two child frames can occupy different columns of the same physical
    // page. Retain the matched frame rather than looking up the page alone.
    const frame = frames.find(frame => frame.key === key)
    if (!frame) continue
    const { page, section, column } = frame
    const top = key === locationKey(start) ? start.cursor : column.y, bottom = key === locationKey(end) ? end.cursor : column.y + column.height
    decorations.push({ blockId: block.id, kind: block.type as 'quote' | 'callout' | 'code' | 'columns', x: column.x, y: top,
      width: column.width, height: Math.max(1, bottom - top), page: page.index, sectionId: section.sectionId, sectionFragment: section.fragment,
      column: column.index, first: index === 0, last: index === keys.length - 1, ...(block.callout ? { callout: { ...block.callout } } : {}),
      ...(firstLineByFrame.has(key) ? { calloutFirstLineOffset: firstLineByFrame.get(key)! - top } : {}),
      ...(block.code ? { codeWrap: block.code.wrap } : {}),
      ...(block.columns ? { columnGroup: { columnIds: block.columns.columns.map(value => value.id), ...documentColumnWidths(block.columns, column.width), ...documentColumnMetrics(block.columns) } } : {}),
      ...(block.type === DocBlockType.Quote ? { quoteLineColor: documentQuoteLineColor(block) } : {}) })
  }
}

/** Container decoration, text and hit targets all use the parent's physical page cursor. */
export function layoutDocumentStructuredBlock(block: DocumentBlock, flow: DocumentSectionFlow, result: DocumentLayout, append: AppendChildren): void {
  if (!isDocumentStructuredBlock(block)) throw new TypeError('结构排版需要一个真实容器。')
  if (block.type === DocBlockType.Columns) { layoutColumns(block, flow, result, append); return }
  const from = offsets(result), start = cursorLocation(flow), { left, right, top, bottom } = documentDecoratedBlockInsets(block)
  let contentEnd = start
  flow.withColumnInsets(left, right, () => {
    flow.addSpace(top); append(block.children!, flow, bottom); contentEnd = cursorLocation(flow); flow.addSpace(bottom)
  })
  if (block.type === DocBlockType.Code) {
    const paragraphs = documentTextFieldParagraphs({ blocks: block.children! }), byId = new Map(paragraphs.map(paragraph => [paragraph.block.id, paragraph]))
    const source = paragraphs.map(paragraph => runText(paragraph.block.runs)).join('\n')
    for (const line of result.lines.slice(from.lines)) {
      if (line.codeBlock?.containerId && line.codeBlock.containerId !== block.id) continue
      const paragraph = byId.get(line.target.cellBlockId ?? line.target.blockId)
      if (!paragraph) continue
      const offset = paragraph.absoluteStart + line.start, lineNumber = 1 + (source.slice(0, offset).match(/\n/g)?.length ?? 0)
      const previousCharacter = offset > 0 ? source[offset - 1] : undefined
      line.codeBlock = { language: block.code!.language, lineNumber, containerId: block.id, sourceOffset: paragraph.absoluteStart,
        showLineNumbers: block.code!.showLineNumbers, numberVisible: offset === 0 || previousCharacter === '\n' }
    }
  }
  appendContainerDecorations(block, flow, result, start, from)
  appendStructureSources(block, flow, result, start, cursorLocation(flow), block.children!.length ? [contentEnd] : [])
}

interface ParentFrame {
  page: LayoutPage; column: LayoutColumn; location: LayoutFlowLocation; top: number; x: number; width: number; height: number; fullContentHeight: number
  /** A committed full-width story notice closes every sibling's content row. */
  contentBottom?: number
  contentUsed?: number
}

function layoutColumns(block: DocumentBlock, flow: DocumentSectionFlow, result: DocumentLayout, append: AppendChildren): void {
  const checkpoint = flow.paragraphDestinationDependsOnCursor ? flow.checkpoint({ allPages: true }) : undefined
  if (!checkpoint) { layoutColumnsPass(block, flow, result, append); return }
  const restore = documentLayoutAppendCheckpoint(result), capacity = new DocumentColumnNoteCapacity()
  const budget = new DocumentFrameReplayBudget()
  for (;;) {
    const version = capacity.version
    try { layoutColumnsPass(block, flow, result, append, capacity) } catch (error) {
      restore(); checkpoint.restore(); throw error
    }
    if (capacity.version === version) break
    restore(); checkpoint.restore()
    if (!budget.observe(capacity.version)) throw new RangeError('兄弟栏共享注释容量没有进展或超过物理帧重排预算。')
  }
}

function layoutColumnsPass(block: DocumentBlock, flow: DocumentSectionFlow, result: DocumentLayout, append: AppendChildren,
  capacity?: DocumentColumnNoteCapacity): void {
  const group = block.columns!, metrics = documentColumnMetrics(group)
  flow.ensureRoom(Math.min(metrics.minHeight, flow.fullPageContentHeight))
  const prepared = documentColumnWidths(group, flow.column.width), fromGroup = offsets(result), groupStart = cursorLocation(flow)
  if (prepared.stacked) {
    for (const [index, column] of group.columns.entries()) {
      flow.ensureRoom(Math.min(metrics.minHeight, flow.fullPageContentHeight))
      const start = cursorLocation(flow)
      flow.withColumnInsets(metrics.horizontalPadding, metrics.horizontalPadding, () => append(column.blocks, flow))
      const contentEnd = cursorLocation(flow)
      reserveColumnMinimum(flow, start, metrics.minHeight)
      if (index + 1 < group.columns.length) flow.addSpace(group.gap)
      appendStructureSources(block, flow, result, start, cursorLocation(flow), column.blocks.length ? [contentEnd] : [], index, column.id)
    }
    appendContainerDecorations(block, flow, result, groupStart, fromGroup)
    return
  }
  const frames: ParentFrame[] = [], endings: Array<{ frame: number; used: number }> = [], contentEnds: Array<ReturnType<typeof cursorLocation>> = []
  const capture = () => frames.push({ page: flow.page, column: flow.column, location: { ...flow.location }, top: flow.cursor,
    x: flow.column.x, width: flow.column.width, height: Math.max(1, flow.column.y + flow.column.height - flow.cursor), fullContentHeight: flow.fullPageContentHeight })
  capture()
  const frameAt = (index: number) => {
    while (frames.length <= index) { flow.nextColumn(); capture() }
    return frames[index]!
  }
  const previewFrameAt = (index: number): ParentFrame | undefined => {
    if (frames[index]) return frames[index]
    if (index !== frames.length) return undefined
    // Stateful candidate prediction is handled by the child transition below.
    if (flow.paragraphDestinationDependsOnCursor) return undefined
    const next = flow.nextParagraphFrame()
    return next ? { page: next.page, column: next.column, location: next.location, top: next.cursor,
      x: next.column.x, width: next.column.width, height: Math.max(1, next.column.y + next.column.height - next.cursor),
      fullContentHeight: next.fullContentHeight } : undefined
  }
  const sharedFrameEnd = (frame: ParentFrame, cursor: number) => Math.max(cursor, flow.cursor,
    capacity ? frame.top + (frame.contentUsed ?? 0) : frame.column.y + frame.column.usedHeight,
    capacity?.requiredBottom(frame) ?? frame.top)
  for (const [columnIndex, column] of group.columns.entries()) {
    const from = offsets(result)
    const childFrame = (frame: ParentFrame) => {
      const dimensions = documentColumnWidths(group, frame.width)
      const x = frame.x + dimensions.widths.slice(0, columnIndex).reduce((sum, width) => sum + width + dimensions.gap, 0), width = dimensions.widths[columnIndex]!
      return { ...frame.page, content: { x, y: frame.top, width, height: capacity || frame.contentBottom === undefined ? frame.height
        : Math.max(0, Math.min(frame.height, frame.contentBottom - frame.top)) }, columnCount: 1, columnGap: 0,
        maximumContentHeight: frame.fullContentHeight }
    }
    const mappedDestination = (parent: DocumentParagraphDestinationFrame, target: DocumentSectionFlow,
      advance: (height: number) => DocumentParagraphDestinationFrame | undefined,
      fragment = target.location.sectionFragment + 1): DocumentParagraphDestinationFrame => {
      const prepared = childFrame({ page: parent.page, column: parent.column, location: parent.location, top: parent.cursor,
        x: parent.column.x, width: parent.column.width, height: Math.max(0, parent.column.y + parent.column.height - parent.cursor),
        fullContentHeight: parent.fullContentHeight })
      const inner = documentInsetFrame(prepared.content.x, prepared.content.width, metrics.horizontalPadding, metrics.horizontalPadding)
      const mapped: DocumentParagraphDestinationFrame = {
        page: { ...prepared, sections: [] }, column: { ...target.column, ...inner,
          y: prepared.content.y, height: prepared.content.height, usedHeight: 0, full: false },
        location: { ...target.location, sectionFragment: fragment, column: 0 },
        cursor: parent.cursor, fullContentHeight: parent.fullContentHeight, obstacles: parent.obstacles }
      const mapNext = (next: DocumentParagraphDestinationFrame | undefined) => next ? mappedDestination(next, target,
        height => next.nextAfterContent?.(height), fragment + 1) : undefined
      mapped.nextAfterContent = height => mapNext(advance(height))
      mapped.advanceForRequirement = requirement => {
        if (parent.advanceForRequirement) {
          const next = parent.advanceForRequirement(requirement)
          return next === parent ? mapped : mapNext(next)
        }
        const room = mapped.column.y + mapped.column.height - mapped.cursor,
          required = requirement.keepTogether ? documentKeepContentRequirement(requirement.height, mapped.fullContentHeight, room,
            Math.abs(room - mapped.fullContentHeight) <= 1e-6) : requirement.height
        return (requirement.referenceFloor ?? 0) <= mapped.page.index && (required === undefined || required <= room + 1e-6)
          ? mapped : mapped.nextAfterContent!(0)
      }
      mapped.advanceForOpening = height => mapped.advanceForRequirement!({ height })
      for (const key of ['nextAfterContent', 'advanceForRequirement', 'advanceForOpening']) Object.defineProperty(mapped, key, { enumerable: false })
      return mapped
    }
    const parentDestination = (index: number, cursor: number, afterContent: boolean): DocumentParagraphDestinationFrame | undefined => {
      const next = frames[index + 1]
      if (next) {
        const parent: DocumentParagraphDestinationFrame = { page: next.page, column: { ...next.column,
          height: capacity || next.contentBottom === undefined ? next.column.height : Math.max(0, next.contentBottom - next.column.y) }, location: { ...next.location },
          cursor: next.top, fullContentHeight: next.fullContentHeight, obstacles: [] }
        parent.nextAfterContent = height => parentDestination(index + 1, next.top + height, height > 0)
        return parent
      }
      const current = frames[index]
      if (!current || index !== frames.length - 1) return undefined
      const ending = sharedFrameEnd(current, cursor)
      return flow.nextParagraphFrame({ cursor: ending, afterContent: afterContent || ending > current.top + 1e-6 })
    }
    let activeChild: DocumentSectionFlow | undefined
    const commitChildFrame = (index: number) => {
      const previous = frames[index - 1]
      // Commit the shared bottom before advancing the parent. Authored page
      // breaks also request frames but do not call the child's overflow hook.
      // Adapted from the committed column capacity used for footnote carry-over
      // in ONLYOFFICE sdk-all.js:10546-10547,12701-12702 (web-comp 99dbe255).
      if (activeChild && previous && index === frames.length && activeChild.page === activeChild.pages[index - 1]) {
        const ending = sharedFrameEnd(previous, activeChild.cursor)
        if (flow.paragraphDestinationDependsOnCursor) previous.contentBottom = ending
        if (ending > flow.cursor) flow.consume(ending - flow.cursor)
      }
      return childFrame(frameAt(index))
    }
    const child = flow.fork(commitChildFrame, index => {
      const preview = previewFrameAt(index)
      return preview && childFrame(preview)
    }, {
      previewNextFrame: (target, request) => {
        const local = target.pages.indexOf(target.page), next = parentDestination(local, request.cursor ?? target.cursor, request.afterContent === true)
        return next && mappedDestination(next, target, height => next.nextAfterContent?.(height))
      },
      replayPageFrame: commitChildFrame,
      checkpoint: scope => {
        const parent = flow.checkpoint(scope)
        if (!parent) return undefined
        const retained = frames.map(frame => ({ ...frame })), previousEndings = [...endings], previousContentEnds = [...contentEnds]
        return () => {
          parent.restore(); frames.length = 0; frames.push(...retained)
          endings.length = 0; endings.push(...previousEndings); contentEnds.length = 0; contentEnds.push(...previousContentEnds)
        }
      },
    })
    activeChild = child
    const childStart = cursorLocation(child)
    child.withColumnInsets(metrics.horizontalPadding, metrics.horizontalPadding, () => append(column.blocks, child))
    // Several child frames can map to different parent columns on the same
    // physical page. Preserve the actual local frame, not its repeated index.
    const childContentEnd = cursorLocation(child), sourceFrame = frameAt(child.pages.indexOf(child.page))
    if (column.blocks.length) contentEnds.push({ ...sourceFrame.location, page: sourceFrame.page.index, cursor: childContentEnd.cursor })
    reserveColumnMinimum(child, childStart, metrics.minHeight)
    for (const page of child.pages) {
      const local = child.pages.indexOf(page), frame = frameAt(local), used = Math.max(...page.sections.map(section => section.usedHeight), 0)
      frame.contentUsed = Math.max(frame.contentUsed ?? 0, used)
      frame.column.usedHeight = Math.max(frame.column.usedHeight, frame.top - frame.column.y + used)
      const section = frame.page.sections.find(section => section.fragment === frame.location.sectionFragment)!
      section.usedHeight = Math.max(...section.columns.map(column => column.usedHeight))
      if (local === child.pages.length - 1) endings.push({ frame: local, used })
    }
    // Child section/column indices are transient; all editor addresses refer to parent geometry.
    const remap = (items: Array<Positioned & { sectionId?: string; sectionFragment?: number; column?: number }>) => {
      for (const item of items) {
        // Oversized objects, floated anchors and zero-height break positions
        // can lie outside the visual page rectangle. The child section is the
        // exact owner, including several frames on the same physical page.
        let local = item.sectionFragment === undefined ? -1 : child.pages.findIndex(page => page.index === item.page
          && page.sections.some(section => section.fragment === item.sectionFragment && (item.sectionId === undefined || section.sectionId === item.sectionId)))
        if (local < 0) local = child.pages.findIndex(page => page.index === item.page
          && item.x >= page.content.x - 1e-6 && item.x <= page.content.x + page.content.width + 1e-6
          && item.y >= page.content.y - 1e-6 && item.y <= page.content.y + page.content.height + 1e-6)
        if (local < 0) throw new RangeError('兄弟栏内容缺少实际子帧所有权，不能映射到首帧。')
        const frame = frameAt(local); Object.assign(item, frame.location)
      }
    }
    remap(result.lines.slice(from.lines)); remap(result.cells.slice(from.cells)); remap(result.images.slice(from.images)); remap(result.dividers.slice(from.dividers))
    remap(result.tableFragments?.slice(from.fragments) ?? []); remap(result.containers?.slice(from.containers) ?? [])
    remap(result.sourceBreaks?.slice(from.sourceBreaks) ?? []); remap(result.structureFragments?.slice(from.structures) ?? [])
  }
  for (const frame of frames) capacity?.observe(frame, frame.contentUsed ?? 0, frame.contentBottom)
  const last = frames.length - 1, frame = frames[last]!, used = Math.max(0, ...endings.filter(ending => ending.frame === last).map(ending => ending.used))
  flow.cursor = frame.top; flow.consume(used)
  const containers = result.containers ?? (result.containers = [])
  for (const [index, entry] of frames.entries()) {
    const dimensions = documentColumnWidths(group, entry.width)
    containers.push({ blockId: block.id, kind: 'columns', x: entry.x, y: entry.top, width: entry.width,
      height: Math.max(1, index === last ? used : entry.height), page: entry.page.index, ...entry.location,
      first: index === 0, last: index === last,
      columnGroup: { columnIds: group.columns.map(column => column.id), ...dimensions, ...metrics } })
  }
  appendStructureSources(block, flow, result, groupStart, cursorLocation(flow), contentEnds)
}
