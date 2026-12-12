import type { DocumentBlock, DocumentCodeConfig } from '../../../domain/model'
import { tableForBlock } from '../model/document-model'
import { documentTableHorizontalOffset } from '../model/document-table-style'
import { assertDocumentTablePositioning } from '../model/document-table-positioning'
import type { ParagraphListMarker } from '../model/document-lists'
import type { DocumentLayout, DocumentPaginationProgress, DocumentTextLayoutDisplay, LayoutMeasurer, LayoutRect } from './document-layout-types'
import type { DocumentSectionFlow } from './document-section-flow'
import { documentTableActiveKeep, documentTableSoftKeep, documentTablePaginationContent, insertDocumentTablePageGap, intersectTableRect, measureDocumentTableSteps, translateTableLine, translateTableRect,
  type DocumentTableMeasurement } from './document-table-measurement'
import { documentTableContinuationOffset, documentTableReflowRows, documentTableSourceContinuation,
  type DocumentTableContinuation } from './document-table-reflow'
import { documentFloatingTableObstacle, documentFloatingTableOrigin, documentFloatingTableTop,
  type DocumentFloatingTablePlacement } from './document-floating-table'

const EPSILON = 1e-6

/** Map one measured source strip to a physical page/column, retaining cell owners. */
function appendSlice(measurement: DocumentTableMeasurement, start: number, end: number, flow: DocumentSectionFlow,
  result: DocumentLayout, left: number, repeatedHeader: boolean, sourceContinuation?: DocumentTableContinuation, positionedTop?: number): void {
  const top = positionedTop ?? flow.cursor, dx = left, dy = top - start
  const band: LayoutRect = { x: left, y: top, width: measurement.width, height: end - start }
  // Carry source ownership across worker serialization and page presentation.
  // A floating table can overlap unrelated body content at identical points.
  const location = { ...flow.location, page: flow.page.index, tableRootId: measurement.tables[0]?.tableId }
  for (const cell of measurement.cells) {
    const from = Math.max(start, cell.y), to = Math.min(end, cell.y + cell.height)
    if (to <= from + EPSILON) continue
    const rectangle = { ...cell, x: left + cell.x, y: top + from - start, height: to - from, ...location,
      continuedBefore: cell.continuedBefore || from > cell.y + EPSILON, continuedAfter: to < cell.y + cell.height - EPSILON, repeatedHeader }
    if (cell.clip) rectangle.clip = intersectTableRect(translateTableRect(cell.clip, dx, dy), band)
    result.cells.push(rectangle)
  }
  for (const source of measurement.lines) {
    const visible = documentTablePaginationContent(source)
    if (visible.width <= 0 || visible.height <= 0 || visible.y < start - EPSILON || visible.y + visible.height > end + EPSILON) continue
    const line = translateTableLine(source, dx, dy)
    if (repeatedHeader) line.glyphs = line.glyphs.filter(glyph => glyph.note?.role !== 'bodyLabel')
    Object.assign(line, location)
    line.repeatedHeader = repeatedHeader
    line.clip = line.clip ? intersectTableRect(line.clip, band) : { ...band }
    result.lines.push(line)
  }
  for (const source of measurement.images) {
    const visible = documentTablePaginationContent(source)
    if (visible.width <= 0 || visible.height <= 0 || visible.y < start - EPSILON || visible.y + visible.height > end + EPSILON) continue
    result.images.push({ ...translateTableRect(source, dx, dy), ...location, repeatedHeader,
      clip: source.clip ? intersectTableRect(translateTableRect(source.clip, dx, dy), band) : { ...band } })
  }
  for (const source of measurement.dividers) {
    const from = source.vertical ? Math.max(start, source.y) : source.y
    const to = source.vertical ? Math.min(end, source.y + source.height) : source.y
    if (source.vertical ? to <= from + EPSILON : source.y < start - EPSILON || source.y >= end - EPSILON) continue
    result.dividers.push({ ...translateTableRect(source, dx, dy), ...location, ...(source.vertical ? { y: from + dy, height: to - from } : {}),
      clip: source.clip ? intersectTableRect(translateTableRect(source.clip, dx, dy), band) : { ...band } })
  }
  result.containers ??= []
  for (const source of measurement.containers) {
    const from = Math.max(start, source.y), to = Math.min(end, source.y + source.height)
    if (to <= from + EPSILON) continue
    result.containers.push({ ...source, x: left + source.x, y: top + from - start, height: to - from, ...location,
      first: source.first && from <= source.y + EPSILON, last: source.last && to >= source.y + source.height - EPSILON,
      clip: source.clip ? intersectTableRect(translateTableRect(source.clip, dx, dy), band) : { ...band } })
  }
  result.tableFragments ??= []
  for (const source of measurement.tables) {
    const from = Math.max(start, source.y), to = Math.min(end, source.y + source.height)
    if (to <= from + EPSILON) continue
    const x = left + source.x, y = top + from - start
    const continuedBefore = source.continuedBefore || from > source.y + EPSILON
    result.tableFragments.push({ tableId: source.tableId, depth: source.depth, x, y,
      ...(source.tableWindowPath ? { tableWindowPath: source.tableWindowPath, tableInnerClip: source.tableInnerClip } : {}),
      ...(source.explicitTableWidth ? { explicitTableWidth: true } : {}),
      ...(source.nestedViewportWidth ? { nestedViewportWidth: source.nestedViewportWidth } : {}),
      width: source.width, height: to - from, ...location, sourceStart: from - source.y, sourceEnd: to - source.y,
      columnWidths: [...source.columnWidths], rows: source.rows.map(row => ({ ...row, y: top + row.y - start })), repeatedHeader,
      ...(source.depth === 0 && !repeatedHeader && !continuedBefore && !sourceContinuation
        ? { textAnchorOffset: { x: x - flow.column.x, y: y - flow.cursor } } : {}),
      ...(source.depth === 0 && sourceContinuation ? { sourceContinuation } : {}),
      ...(source.clip ? { clip: intersectTableRect(translateTableRect(source.clip, dx, dy), band) } : {}),
      continuedBefore, continuedAfter: to < source.y + source.height - EPSILON })
  }
  if (positionedTop === undefined) flow.consume(end - start)
}

function atomicRoom(measurement: DocumentTableMeasurement, start: number): number {
  const next = measurement.indivisible.find(interval => !documentTableSoftKeep(interval) && interval.end > start + EPSILON)
  return next ? Math.max(1, next.end - Math.max(start, next.start)) : 1
}

/**
 * Move fitting nonsplitting rows and unstarted kept paragraphs together.
 * Oversized paragraphs start in a fresh column and then relax after their
 * first text fragment. Oversized rows retain the existing whole-line policy.
 * These Office behaviors remain a sample-validation requirement.
 */
function tableCut(measurement: DocumentTableMeasurement, start: number, room: number, fullRoom: number, freshColumn: boolean,
  relaxParagraphKeeps = false): number {
  const respectsKeep = (interval: DocumentTableMeasurement['indivisible'][number]) => !relaxParagraphKeeps || interval.kind !== 'paragraph'
  let end = Math.min(measurement.height, start + room)
  if (measurement.indivisible.some(interval => respectsKeep(interval) && documentTableActiveKeep(interval, start) && interval.start <= start + EPSILON
    && interval.end > end + EPSILON && (interval.end - start <= fullRoom + EPSILON
      || interval.kind === 'paragraph' && !freshColumn))) return start
  while (true) {
    const blocked = measurement.indivisible.filter(interval => respectsKeep(interval) && documentTableSoftKeep(interval) && interval.start < end - EPSILON && interval.end > end + EPSILON
      && interval.start > start + EPSILON && (interval.kind === 'paragraph' || interval.end - interval.start <= fullRoom + EPSILON))
    if (!blocked.length) break
    end = Math.min(...blocked.map(interval => interval.start))
  }
  const crossing = measurement.indivisible.filter(interval => !documentTableSoftKeep(interval) && interval.start < end - EPSILON && interval.end > end + EPSILON)
  if (crossing.length) {
    const first = Math.min(...crossing.map(interval => interval.start))
    if (first > start + EPSILON) insertDocumentTablePageGap(measurement, first, end - first)
    else return start
  }
  return end
}

export function* layoutDocumentTableSteps(block: DocumentBlock, markers: Map<string, ParagraphListMarker>, flow: DocumentSectionFlow,
  result: DocumentLayout, measurer: LayoutMeasurer, display?: DocumentTextLayoutDisplay, code?: DocumentCodeConfig,
  continuation?: DocumentTableContinuation): Generator<DocumentPaginationProgress, void> {
  const checkpoint = !continuation && tableForBlock(block)?.style?.positioning ? flow.deferFloatingTable(block.id) : undefined
  const placements: DocumentFloatingTablePlacement[] | undefined = checkpoint ? [] : undefined
  try {
    yield* appendDocumentTableFragments(block, markers, flow, result, measurer, display, code, continuation, placements)
  } finally {
    checkpoint?.restore()
  }
  if (placements) flow.publishFloatingTable(placements)
}

function* appendDocumentTableFragments(block: DocumentBlock, markers: Map<string, ParagraphListMarker>, flow: DocumentSectionFlow,
  result: DocumentLayout, measurer: LayoutMeasurer, display: DocumentTextLayoutDisplay | undefined,
  code: DocumentCodeConfig | undefined, continuation: DocumentTableContinuation | undefined,
  placements: DocumentFloatingTablePlacement[] | undefined): Generator<DocumentPaginationProgress, void> {
  const table = tableForBlock(block)
  if (!table?.rows.length) return
  const position = table.style?.positioning
  if (position) assertDocumentTablePositioning(position)
  const offsetY = table.style?.offsetY ?? 0
  if (!Number.isFinite(offsetY)) throw new RangeError('表格纵向偏移必须是有限 CSS px')
  // Offset is retained in the model; a negative derived position is bounded by
  // this section column's top so it cannot paint into another physical page.
  if (!continuation && !position) flow.addSpace(Math.max(offsetY, flow.column.y - flow.cursor))
  const reflowRows = documentTableReflowRows(block), firstRow = continuation?.row ?? 0
  let available = flow.column.width
  let maximum = flow.fullPageContentHeight
  let activeContinuation = continuation
  let measurement = yield* measureDocumentTableSteps(block, available, markers, measurer, 0, maximum, display, code, activeContinuation)
  const sourceStart = () => activeContinuation ? documentTableContinuationOffset(block, reflowRows, measurement, activeContinuation) : 0
  // Before publishing the first fragment, remeasure if a continuous section
  // sends the beginning of the table to a column with different margins.
  while (!position) {
    flow.ensureRoom(Math.min(measurement.rowHeights[firstRow]!, Math.max(1, atomicRoom(measurement, sourceStart()))))
    if (Math.abs(available - flow.column.width) <= EPSILON
      && (maximum === flow.fullPageContentHeight || Math.abs(maximum - flow.fullPageContentHeight) <= EPSILON)) break
    available = flow.column.width
    maximum = flow.fullPageContentHeight
    measurement = yield* measureDocumentTableSteps(block, available, markers, measurer, 0, maximum, display, code, activeContinuation)
  }
  let start = sourceStart(), continued = !!continuation, publishedFrame = ''
  const frameKey = () => `${flow.page.index}:${flow.location.sectionFragment}:${flow.column.index}`
  const geometryChanged = () => Math.abs(available - flow.column.width) > EPSILON
    || Math.abs(maximum - flow.fullPageContentHeight) > EPSILON
  while (start < measurement.height - EPSILON) {
    // Every cell retains its exact unplaced source suffix. Remeasure that
    // suffix in the new column, including split rows and merged owners.
    if (geometryChanged()) {
      const next = documentTableSourceContinuation(block, measurement, start, activeContinuation)
      if (next) {
        activeContinuation = next
        available = flow.column.width; maximum = flow.fullPageContentHeight
        measurement = yield* measureDocumentTableSteps(block, available, markers, measurer, 0, maximum, display, code, activeContinuation)
        start = sourceStart()
        if (start >= measurement.height - EPSILON) break
      }
    }
    const switchAt = measurement.height
    const boundary = flow.column.y + flow.column.height
    const fullRoom = flow.fullPageContentHeight
    const atomic = atomicRoom(measurement, start)
    const unsplit = measurement.indivisible.filter(interval => documentTableActiveKeep(interval, start) && interval.start <= start + EPSILON
      && interval.end > start + EPSILON && interval.end - start <= fullRoom + EPSILON)
    const required = unsplit.reduce((height, interval) => Math.max(height, interval.end - start), atomic)
    const requiredFirst = Math.min(required, fullRoom)
    const origin = position && documentFloatingTableOrigin(position, flow.page, flow.column, flow.cursor,
      measurement.width, measurement.height - start, !!continuation || !!publishedFrame || start > EPSILON)
    let top = origin?.y ?? flow.cursor
    if (origin && position) {
      if (flow.atFullColumnStart) top = Math.min(top, boundary - requiredFirst)
      top = documentFloatingTableTop({ x: origin.x, y: top, width: measurement.width,
        height: Math.min(measurement.height - start, Math.max(requiredFirst, boundary - top)) }, position, flow.tableWrapObstacles())
    }
    let room = boundary - top
    if (room <= EPSILON) { flow.nextColumn(); continued = true; continue }
    const futureReferences = measurement.lines.flatMap(line => {
      if (line.y + line.height <= start + EPSILON || line.y >= start + room - EPSILON) return []
      const floor = flow.referencePageFloor(line.glyphs.filter(glyph => glyph.note?.role === 'reference').map(glyph => glyph.run.id))
      if (floor <= flow.page.index) return []
      const row = measurement.indivisible.find(interval => documentTableActiveKeep(interval, start) && interval.start <= line.y + EPSILON && interval.end >= line.y + line.height - EPSILON)
      return [{ at: row?.start ?? line.y, page: floor }]
    }).sort((left, right) => left.at - right.at)
    const future = futureReferences[0]
    if (future && future.at <= start + EPSILON) { flow.advanceToPage(future.page); continued = start > EPSILON; continue }
    if (future) room = Math.min(room, future.at - start)
    const header = measurement.headerHeight
    // A continuous section may start in a short remainder of the current page.
    // Row indivisibility is bounded by the full destination page, so a fitting
    // row can move there instead of being treated as an oversized row.
    // Oversized headers or large objects keep their full source content. Skip
    // the derived repeat when it would leave no space for the next object.
    const repeat = continued && publishedFrame !== frameKey() && start >= header - EPSILON && header > EPSILON
      && header + required <= fullRoom + EPSILON && header < room - EPSILON
    let end = tableCut(measurement, start, Math.min(room - (repeat ? header : 0), switchAt - start), fullRoom - (repeat ? header : 0), flow.atFullColumnStart)
    // A kept paragraph in one cell can begin inside a peer cell's first line.
    // If even a fresh column cannot place that prefix, relax the paragraph
    // preference before invoking the exceptional oversized-object path.
    const atUsableStart = flow.atFullColumnStart && (!position || room >= requiredFirst - EPSILON)
    if (end <= start + EPSILON && atUsableStart) end = tableCut(measurement, start,
      Math.min(room - (repeat ? header : 0), switchAt - start), fullRoom - (repeat ? header : 0), true, true)
    if (end <= start + EPSILON) {
      if (!atUsableStart) { flow.nextColumn(); continued = true; continue }
      // A single glyph line larger than the physical page cannot be broken
      // without changing its text/size. Use the same one-time overflow rule
      // as ordinary paragraph layout, retaining the complete layout object.
      const object = measurement.indivisible.find(interval => !documentTableSoftKeep(interval) && interval.start <= start + EPSILON && interval.end > start + EPSILON)
      if (!object) throw new RangeError('表格分页无法推进')
      end = object.end
      // Keep every overlapping peer object whole as well. Publishing only
      // one tall line could otherwise consume part of another cell's text.
      for (const interval of measurement.indivisible) {
        if (interval.start >= end - EPSILON) break
        if (!documentTableSoftKeep(interval) && interval.end > start + EPSILON) end = Math.max(end, interval.end)
      }
      const previousFrame = frameKey()
      if (!position) flow.ensureRoom(end - start + (repeat ? header : 0))
      if (frameKey() !== previousFrame) { continued = true; continue }
    }
    const left = origin?.x ?? flow.column.x + documentTableHorizontalOffset(table, measurement.width, flow.column.width)
    // A header is published only after the body cut is known to make progress.
    if (repeat) appendSlice(measurement, 0, header, flow, result, left, true, undefined, position ? top : undefined)
    const sourceContinuation = start > EPSILON || activeContinuation
      ? documentTableSourceContinuation(block, measurement, start, activeContinuation) : undefined
    appendSlice(measurement, start, end, flow, result, left, false, sourceContinuation, position ? top + (repeat ? header : 0) : undefined)
    if (position) {
      const height = end - start + (repeat ? header : 0)
      const obstacle = documentFloatingTableObstacle({ x: left, y: top, width: measurement.width, height }, position)
      flow.recordPositionedTable(obstacle, block.id, top + height, placements === undefined)
      placements?.push({ ...flow.location, page: flow.page.index, tableId: block.id, obstacle, bottom: top + height })
    }
    publishedFrame = frameKey()
    start = end
    if (start < measurement.height - EPSILON) {
      continued = true
      if (geometryChanged() && Math.abs(start - switchAt) <= EPSILON && flow.remainingContentHeight > EPSILON) continue
      flow.nextColumn()
    }
  }
}
