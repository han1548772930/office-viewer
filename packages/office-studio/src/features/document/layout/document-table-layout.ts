import type { DocumentBlock, DocumentCodeConfig } from '../../../domain/model'
import { tableForBlock } from '../model/document-model'
import { documentTableOuterGap } from './document-table-spacing'
import { documentTableHorizontalOffset } from '../model/document-table-style'
import { assertDocumentTablePositioning } from '../model/document-table-positioning'
import type { ParagraphListMarker } from '../model/document-lists'
import type { DocumentLayout, DocumentPaginationProgress, DocumentTextLayoutDisplay, LayoutMeasurer, LayoutRect } from './document-layout-types'
import type { DocumentSectionFlow } from './document-section-flow'
import { alignCellDrawings } from './document-cell-pages'
import { topAlignDocumentTableRow, documentTableEndMarkAnchor, documentTableActiveKeep, documentTableSoftKeep, documentTablePaginationContent, insertDocumentCellLineGaps, insertDocumentTablePageGap, resizeDocumentTableRowTail, intersectTableRect, measureDocumentTableSteps, translateTableLine, translateTableRect,
  type DocumentTableMeasurement } from './document-table-measurement'
import { documentTableContinuationOffset, documentTableReflowRows, documentTableSourceContinuation,
  type DocumentTableContinuation } from './document-table-reflow'
import { documentFloatingTableObstacle, documentFloatingTableOrigin, documentFloatingTableTop,
  type DocumentFloatingTablePlacement } from './document-floating-table'

const EPSILON = 1e-6

/** Map one measured source strip to a physical page/column, retaining cell owners. */
function appendSlice(measurement: DocumentTableMeasurement, start: number, end: number, flow: DocumentSectionFlow,
  result: DocumentLayout, left: number, repeatedHeader: boolean, sourceContinuation?: DocumentTableContinuation, positionedTop?: number, followsRepeatedHeader = false,
  before = 0, after = 0): void {
  const top = (positionedTop ?? flow.cursor) + before, dx = left, dy = top - start
  const band: LayoutRect = { x: left, y: top, width: measurement.width, height: end - start }
  // Carry source ownership across worker serialization and page presentation.
  // A floating table can overlap unrelated body content at identical points.
  const location = { ...flow.location, page: flow.page.index, tableRootId: measurement.tables[0]?.tableId }
  const splitCells = new Set<string>()
  const continuationRows = new Map<string, DocumentTableMeasurement['tables'][number]['rows']>()
  for (const cell of measurement.cells) {
    const from = Math.max(start, cell.y), to = Math.min(end, cell.y + cell.height)
    if (to <= from + EPSILON) continue
    const rectangle = { ...cell, x: left + cell.x, y: top + from - start, height: to - from, ...location,
      continuedBefore: cell.continuedBefore || from > cell.y + EPSILON, continuedAfter: to < cell.y + cell.height - EPSILON, repeatedHeader }
    if (rectangle.cellId && (rectangle.continuedBefore || rectangle.continuedAfter)) splitCells.add(rectangle.cellId)
    const atFrameTop = flow.paginationEnabled && !followsRepeatedHeader && !repeatedHeader && Math.abs(from - start) <= EPSILON
    if (cell.pageFrameBorders) {
      const atFrameBottom = flow.paginationEnabled && !repeatedHeader && Math.abs(to - end) <= EPSILON
      const first = atFrameTop && !rectangle.continuedBefore && cell.pageFrameBorders.top
      const last = atFrameBottom && !rectangle.continuedAfter && cell.pageFrameBorders.bottom
      if ((first || last) && rectangle.borders) rectangle.borders = { ...rectangle.borders,
        ...(first ? { top: first } : {}), ...(last ? { bottom: last } : {}) }
      delete rectangle.pageFrameBorders
    }
    if (cell.mergePageTops && cell.tableId) {
      if (rectangle.continuedBefore && !repeatedHeader && Math.abs(from - start) <= EPSILON) {
        let rows = continuationRows.get(cell.tableId)
        if (!rows) {
          const source = measurement.tables.find(table => table.tableId === cell.tableId)
          rows = source?.rows.filter(row => row.y + row.height > start + EPSILON && row.y < end - EPSILON) ?? []
          continuationRows.set(cell.tableId, rows)
        }
        const first = rows[0], edge = first && cell.mergePageTops[first.row - (cell.row ?? 0) - 1]
        if (edge && first && edge.row === first.row) {
          // A repeated header changes the visual seam but not the first body
          // row that supplies a continued merge's top and neighbour borders.
          rectangle.continuationTop = flow.paginationEnabled ? edge.frame ?? edge.border : edge.border
          // Covered source cells follow the split-merge path before the
          // independent spacing path in the fixed renderer.
          delete rectangle.spacingInsets
          rectangle.continuationSides = []
          for (const row of rows) {
            if (row.y >= to - EPSILON) break
            const part = cell.mergePageTops[row.row - (cell.row ?? 0) - 1]
            if (part && part.row === row.row) rectangle.continuationSides.push({
              start: Math.max(0, row.y - from), end: Math.min(to, row.y + row.height) - from, right: part.right,
            })
          }
          if (!rectangle.continuedAfter && rectangle.borders && cell.borders) {
            rectangle.borders = { ...rectangle.borders, bottom: cell.borders.bottom }
          }
        }
      }
      delete rectangle.mergePageTops
    }
    if (cell.clip) rectangle.clip = intersectTableRect(translateTableRect(cell.clip, dx, dy), band)
    result.cells.push(rectangle)
  }
  for (const source of measurement.lines) {
    const visible = documentTablePaginationContent(source)
    if (source.hiddenCellEndMark) {
      // The mark has no ink or pagination interval. Attach it once to the
      // slice containing its source baseline, including a final cell edge.
      const anchor = documentTableEndMarkAnchor(source)
      if (anchor < start - EPSILON || anchor >= end - EPSILON) continue
    } else if (visible.width <= 0 || visible.height <= 0 || visible.y < start - EPSILON || visible.y + visible.height > end + EPSILON) continue
    const shift = source.tableCellId && splitCells.has(source.tableCellId) ? source.verticalCellAlignmentShift ?? 0 : 0
    const line = translateTableLine(source, dx + shift, dy)
    if (shift) {
      alignCellDrawings(line, 0, shift)
      if (line.clip) line.clip.x -= shift
      if (line.tableInnerClip) line.tableInnerClip = { ...line.tableInnerClip, left: line.tableInnerClip.left - shift }
    }
    delete line.verticalCellAlignmentShift
    if (repeatedHeader) line.glyphs = line.glyphs.filter(glyph => glyph.note?.role !== 'bodyLabel')
    Object.assign(line, location)
    line.repeatedHeader = repeatedHeader
    line.clip = line.clip ? intersectTableRect(line.clip, band) : { ...band }
    result.lines.push(line)
  }
  for (const source of measurement.images) {
    const visible = documentTablePaginationContent(source)
    if (visible.width <= 0 || visible.height <= 0 || visible.y < start - EPSILON || visible.y + visible.height > end + EPSILON) continue
    const shift = source.tableCellId && splitCells.has(source.tableCellId) ? source.verticalCellAlignmentShift ?? 0 : 0
    const image = translateTableRect(source, dx + shift, dy)
    if (shift && image.tableInnerClip) image.tableInnerClip = { ...image.tableInnerClip, left: image.tableInnerClip.left - shift }
    delete image.verticalCellAlignmentShift
    if (repeatedHeader) delete image.noteBodyLabel
    result.images.push({ ...image, ...location, repeatedHeader,
      clip: source.clip ? intersectTableRect(translateTableRect(source.clip, dx, dy), band) : { ...band } })
  }
  for (const source of measurement.dividers) {
    if (repeatedHeader && source.noteBodyLabel) continue
    const from = source.vertical ? Math.max(start, source.y) : source.y
    const to = source.vertical ? Math.min(end, source.y + source.height) : source.y
    if (source.vertical ? to <= from + EPSILON : source.y < start - EPSILON || source.y >= end - EPSILON) continue
    const { verticalCellAlignmentShift, ...rule } = source
    const shift = source.tableCellId && splitCells.has(source.tableCellId) ? verticalCellAlignmentShift ?? 0 : 0
    result.dividers.push({ ...translateTableRect(rule, dx + shift, dy), ...location, ...(source.vertical ? { y: from + dy, height: to - from } : {}),
      clip: source.clip ? intersectTableRect(translateTableRect(source.clip, dx, dy), band) : { ...band } })
  }
  result.containers ??= []
  for (const source of measurement.containers) {
    const from = Math.max(start, source.y), to = Math.min(end, source.y + source.height)
    if (to <= from + EPSILON) continue
    const { verticalCellAlignmentShift, ...frame } = source
    const shift = source.tableCellId && splitCells.has(source.tableCellId) ? verticalCellAlignmentShift ?? 0 : 0
    const sliced = source.cellDirection && (source.kind === 'quote' || source.kind === 'callout')
      && (from > source.y + EPSILON || to < source.y + source.height - EPSILON)
    result.containers.push({ ...frame, x: left + source.x + shift, y: top + from - start, height: to - from, ...location,
      ...(sliced ? { verticalFragment: { offset: (source.verticalFragment?.offset ?? 0) + from - source.y,
        extent: source.verticalFragment?.extent ?? source.height } } : {}),
      first: source.first && from <= source.y + EPSILON, last: source.last && to >= source.y + source.height - EPSILON,
      clip: source.clip ? intersectTableRect(translateTableRect(source.clip, dx, dy), band) : { ...band } })
  }
  result.tableFragments ??= []
  for (const source of measurement.tables) {
    const from = Math.max(start, source.y), to = Math.min(end, source.y + source.height)
    if (to <= from + EPSILON) continue
    const insetTop = source === measurement.tables[0] ? before : Math.min(source.gridInsetTop ?? 0, from - start)
    const insetBottom = source === measurement.tables[0] ? after : Math.min(source.gridInsetBottom ?? 0, end - to)
    const x = left + source.x, y = top + from - start - insetTop
    const continuedBefore = source.continuedBefore || from > source.y + EPSILON
    result.tableFragments.push({ tableId: source.tableId, depth: source.depth, x, y,
      ...(source.tableWindowPath ? { tableWindowPath: source.tableWindowPath, tableInnerClip: source.tableInnerClip } : {}),
      ...(source.gridInsetLeft ? { gridInsetLeft: source.gridInsetLeft } : {}),
      ...(source.explicitTableWidth ? { explicitTableWidth: true } : {}),
      ...(positionedTop !== undefined && source.depth === 0 ? { floatingTable: true } : {}),
      ...(source.nestedViewportWidth ? { nestedViewportWidth: source.nestedViewportWidth } : {}),
      ...(insetTop ? { gridInsetTop: insetTop } : {}), ...(insetBottom ? { gridInsetBottom: insetBottom } : {}),
      width: source.width, height: to - from + insetTop + insetBottom, ...location, sourceStart: from - source.y, sourceEnd: to - source.y,
      columnWidths: [...source.columnWidths], rows: source.rows.map(row => ({ ...row, y: top + row.y - start })), repeatedHeader,
      ...(source.depth === 0 && !repeatedHeader && !continuedBefore && !sourceContinuation
        ? { textAnchorOffset: { x: x - flow.column.x, y: y - flow.cursor } } : {}),
      ...(source.depth === 0 && sourceContinuation ? { sourceContinuation } : {}),
      ...(source.clip ? { clip: intersectTableRect(translateTableRect(source.clip, dx, dy), band) } : {}),
      continuedBefore, continuedAfter: to < source.y + source.height - EPSILON })
  }
  if (positionedTop === undefined) flow.consume(end - start + before + after)
}

/** Locate the owning physical row on either side of a source boundary.
 * Layout gaps added above a crossing line are already in rowStarts. */
function rowIndexAtCut(measurement: DocumentTableMeasurement, offset: number, after: boolean): number {
  let lo = 0, hi = measurement.rowHeights.length
  const point = offset + (after ? EPSILON : -EPSILON)
  while (lo < hi) {
    const middle = (lo + hi) >>> 1
    if (measurement.rowStarts[middle + 1]! <= point) lo = middle + 1
    else hi = middle
  }
  return Math.min(lo, measurement.rowHeights.length - 1)
}

function rowAtCut(measurement: DocumentTableMeasurement, offset: number, after: boolean) {
  return measurement.rowBoxes?.[rowIndexAtCut(measurement, offset, after)]
}

// Univer 1.6.3 TRADITIONAL_DOCUMENT_COMPATIBILITY_POLICY.table.
// The first table can be returned to the current page after precomputation.
// Additional rows use only the row tolerance, never a fresh page allowance.
const FIRST_TABLE_OVERFLOW = 12
const ROW_OVERFLOW = 4

function tableOverflowRoom(flow: DocumentSectionFlow, measurement: DocumentTableMeasurement, start: number,
  room: number, prefix: number, bottomGap: (at: number) => number, initial: boolean): number {
  if (!flow.paginationEnabled || flow.noteStoryFrame || room <= prefix + EPSILON
    || flow.fullPageContentHeight + EPSILON < flow.page.content.height
    || flow.column.y + flow.column.height < flow.page.content.y + flow.page.content.height - EPSILON) return room
  const limit = start + room - prefix
  const row = rowIndexAtCut(measurement, limit, false)
  const origin = measurement.rowStarts[row]!, end = measurement.rowStarts[row + 1]!
  if (origin < start - EPSILON || origin >= limit - EPSILON || measurement.rowPagination?.[row]?.trailingSpace) return room
  const required = prefix + end - start + bottomGap(end)
  const tolerance = initial && row === 0 ? FIRST_TABLE_OVERFLOW : ROW_OVERFLOW
  if (required <= room || required > room + tolerance + EPSILON) return room
  if (measurement.pageBreaks?.some(item => item.at > start + EPSILON && item.at <= end + EPSILON)) return room
  if (measurement.lines.some(line => line.y >= start - EPSILON && line.y < end - EPSILON
    && (line.glyphs.some(glyph => glyph.note?.role === 'reference') || line.y + line.height > limit + EPSILON))) return room
  if (measurement.images.some(image => image.y >= start - EPSILON && image.y < end - EPSILON
    && image.y + image.height > limit + EPSILON)) return room
  return required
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
  const forced = measurement.pageBreaks?.find(item => item.at > start + EPSILON)
  let limit = Math.min(measurement.height, start + room, forced?.at ?? Infinity)
  while (limit > start + EPSILON) {
    const row = rowIndexAtCut(measurement, limit, false), origin = measurement.rowStarts[row]!
    const trial = limit < measurement.rowStarts[row + 1]! - EPSILON && origin >= start - EPSILON
      ? topAlignDocumentTableRow(measurement, row) : measurement
    const end = cutAlignedTable(trial, start, limit - start, fullRoom, freshColumn, relaxParagraphKeeps)
    if (trial === measurement) return end
    if (end > origin + EPSILON) {
      Object.assign(measurement, trial)
      return end
    }
    // A whole-row move must not commit the provisional top alignment.
    limit = origin
  }
  return start
}

function cutAlignedTable(measurement: DocumentTableMeasurement, start: number, room: number, fullRoom: number, freshColumn: boolean,
  relaxParagraphKeeps: boolean): number {
  const respectsKeep = (interval: DocumentTableMeasurement['indivisible'][number]) => !relaxParagraphKeeps || interval.kind !== 'paragraph'
  const boundary = measurement.pageBreaks?.find(item => item.at > start + EPSILON)
  const forced = boundary && boundary.at <= start + room + EPSILON
  let end = Math.min(measurement.height, start + room, boundary?.at ?? Infinity)
  // A structural boundary overrides soft keeps. The other cells still need
  // a whole line on one side of it, just as for a natural cut.
  if (forced) {
    let first = end
    for (let i = measurement.indivisible.length - 1; i >= 0; i--) {
      const interval = measurement.indivisible[i]!
      if (!documentTableSoftKeep(interval) && interval.start < first - EPSILON && interval.end > first + EPSILON) first = interval.start
    }
    if (first < end - EPSILON) {
      if (first <= start + EPSILON) return start
      const markers = measurement.pageBreaks!
      insertDocumentTablePageGap(measurement, first, end - first)
      measurement.pageBreaks = measurement.pageBreaks!.map((item, index) => Math.abs(markers[index]!.at - end) <= EPSILON
        ? markers[index]! : item)
    }
    return end
  }
  if (measurement.indivisible.some(interval => respectsKeep(interval) && documentTableActiveKeep(interval, start) && interval.start <= start + EPSILON
    && interval.end > end + EPSILON && (interval.end - start <= fullRoom + EPSILON
      || interval.kind === 'paragraph' && !freshColumn))) return start
  while (true) {
    const blocked = measurement.indivisible.filter(interval => respectsKeep(interval) && documentTableSoftKeep(interval) && interval.start < end - EPSILON && interval.end > end + EPSILON
      && interval.start > start + EPSILON && (interval.kind === 'paragraph' || interval.end - interval.start <= fullRoom + EPSILON))
    if (blocked.length) {
      end = Math.min(...blocked.map(interval => interval.start))
      continue
    }
    // Decide before inserting a gap. Moving a first line after splitting
    // would publish a strip containing just the top margin and a border.
    const row = rowIndexAtCut(measurement, end, false)
    const opening = measurement.rowPagination?.[row]?.opening ?? 0
    const origin = measurement.rowStarts[row]!
    if (opening <= EPSILON || origin < start - EPSILON || end >= measurement.rowStarts[row + 1]! - EPSILON
      || measurement.rowHeights[row]! > fullRoom + EPSILON || end >= origin + opening - EPSILON) break
    if (origin <= start + EPSILON) {
      if (relaxParagraphKeeps && freshColumn) break
      return start
    }
    end = origin
  }
  const crossing = measurement.indivisible.filter(interval => !documentTableSoftKeep(interval) && interval.start < end - EPSILON && interval.end > end + EPSILON)
  if (crossing.length) {
    const first = Math.min(...crossing.map(interval => interval.start))
    if (first <= start + EPSILON) return start
    const row = rowIndexAtCut(measurement, end, false)
    if (!insertDocumentCellLineGaps(measurement, row, end, crossing)) {
      insertDocumentTablePageGap(measurement, first, end - first)
    }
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
    const initialRoom = flow.remainingContentHeight
    const permitted = !continuation && tableOverflowRoom(flow, measurement, 0, initialRoom,
      documentTableOuterGap(measurement.rowBoxes?.[0], 'top', flow.paginationEnabled, false),
      at => documentTableOuterGap(rowAtCut(measurement, at, false), 'bottom', flow.paginationEnabled,
        at < measurement.height - EPSILON), true) > initialRoom
    if (!permitted) flow.ensureRoom(Math.min(measurement.rowHeights[firstRow]!, Math.max(1, atomicRoom(measurement, sourceStart()))))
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
    const boundary = flow.column.y + flow.column.height
    const fullRoom = flow.fullPageContentHeight
    const atomic = atomicRoom(measurement, start)
    const unsplit = measurement.indivisible.filter(interval => documentTableActiveKeep(interval, start) && interval.start <= start + EPSILON
      && interval.end > start + EPSILON && interval.end - start <= fullRoom + EPSILON)
    const manual = measurement.pageBreaks?.find(boundary => boundary.at > start + EPSILON)
    const required = Math.min(manual ? manual.at - start : Infinity,
      unsplit.reduce((height, interval) => Math.max(height, interval.end - start), atomic))
    const requiredFirst = Math.min(required, fullRoom)
    const traditional = flow.paginationEnabled
    const openingGap = documentTableOuterGap(rowAtCut(measurement, start, true), 'top', traditional, start > EPSILON || !!activeContinuation)
    const headerGap = documentTableOuterGap(measurement.rowBoxes?.[0], 'top', traditional, false)
    const bottomGap = (at: number) => documentTableOuterGap(rowAtCut(measurement, at, false), 'bottom', traditional, at < measurement.height - EPSILON)
    const remainingHeight = measurement.height - start + openingGap + bottomGap(measurement.height)
    const origin = position && documentFloatingTableOrigin(position, flow.page, flow.column, flow.cursor,
      measurement.width, remainingHeight, !!continuation || !!publishedFrame || start > EPSILON)
    let top = origin?.y ?? flow.cursor
    if (origin && position) {
      if (flow.atFullColumnStart) top = Math.min(top, boundary - requiredFirst)
      top = documentFloatingTableTop({ x: origin.x, y: top, width: measurement.width,
        height: Math.min(remainingHeight, Math.max(requiredFirst, boundary - top)) }, position, flow.tableWrapObstacles())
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
    const leadingRow = rowIndexAtCut(measurement, start, true)
    const pagination = measurement.rowPagination?.[leadingRow]
    const sameRow = pagination?.resumed || start > measurement.rowStarts[leadingRow]! + EPSILON
    // A modern continuation inside a source row has no header. A new
    // source row on a new page is still eligible in both document modes.
    const repeat = (traditional || !sameRow) && continued && publishedFrame !== frameKey() && start >= header - EPSILON && header > EPSILON
      && headerGap + header + required + bottomGap(start + required) <= fullRoom + EPSILON
      && headerGap + header + atomic < room + EPSILON
    const before = repeat ? headerGap : openingGap, prefix = before + (repeat ? header : 0)
    // Only a row already carried over to this column can end its split
    // here. Account for a repeated header and the closing rule before
    // sizing that last strip. Remeasurement resets its local source origin.
    if (pagination && pagination.finalMinimum > EPSILON && sameRow) {
      const rowEnd = measurement.rowStarts[leadingRow + 1]!
      const capacity = Math.min(fullRoom, room) - prefix - bottomGap(rowEnd)
      const extra = Math.min(capacity, pagination.finalMinimum) - (rowEnd - start)
      if (extra > EPSILON && (!manual || manual.at >= rowEnd - EPSILON)) {
        resizeDocumentTableRowTail(measurement, leadingRow, extra)
      }
    }
    if (!future && !position) {
      room = tableOverflowRoom(flow, measurement, start, room, prefix, bottomGap, !continued && !activeContinuation)
    }
    const switchAt = measurement.height
    // Reserve the closing edge of the last fitting row. Re-evaluate if the
    // boundary crosses into a row with a thicker edge. Never insert a line
    // gap until the physical frame allowance has been accounted for.
    let limit = Math.max(0, Math.min(room - prefix, switchAt - start))
    let reserved = 0
    while (limit > EPSILON) {
      reserved = bottomGap(start + limit)
      const adjusted = room - prefix - reserved
      if (adjusted >= limit - EPSILON) break
      limit = Math.max(0, adjusted)
    }
    const availableFull = Math.max(0, fullRoom - prefix - reserved)
    let end = tableCut(measurement, start, limit, availableFull, flow.atFullColumnStart)
    // A keep may pull the cut back to a row whose closing rule is thicker
    // than the predicted one. Only shrink the source span on a retry.
    while (end > start + EPSILON && prefix + end - start + bottomGap(end) > room + EPSILON) {
      limit = Math.max(0, room - prefix - bottomGap(end))
      end = tableCut(measurement, start, limit, availableFull, flow.atFullColumnStart)
    }
    // A kept paragraph in one cell can begin inside a peer cell's first line.
    // If even a fresh column cannot place that prefix, relax the paragraph
    // preference before invoking the exceptional oversized-object path.
    const atUsableStart = flow.atFullColumnStart && (!position || room >= requiredFirst - EPSILON)
    if (end <= start + EPSILON && atUsableStart) end = tableCut(measurement, start, limit, availableFull, true, true)
    if (end <= start + EPSILON && atUsableStart && limit <= EPSILON) {
      // An oversized authored frame cannot consume a page on its own.
      const first = measurement.rowStarts.find(value => value > start + EPSILON) ?? measurement.height
      end = tableCut(measurement, start, first - start, first - start, true, true)
    }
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
      if (!position) flow.ensureRoom(end - start + prefix + bottomGap(end))
      if (frameKey() !== previousFrame) { continued = true; continue }
    }
    const after = bottomGap(end)
    const left = origin?.x ?? flow.column.x + documentTableHorizontalOffset(table, measurement.width, flow.column.width, flow.paginationEnabled)
    // A header is published only after the body cut is known to make progress.
    if (repeat) appendSlice(measurement, 0, header, flow, result, left, true, undefined, position ? top : undefined, false, before)
    const sourceContinuation = start > EPSILON || activeContinuation
      ? documentTableSourceContinuation(block, measurement, start, activeContinuation) : undefined
    appendSlice(measurement, start, end, flow, result, left, false, sourceContinuation, position ? top + (repeat ? prefix : 0) : undefined, !!repeat, repeat ? 0 : before, after)
    if (position) {
      const height = end - start + prefix + after
      const obstacle = documentFloatingTableObstacle({ x: left, y: top, width: measurement.width, height }, position)
      flow.recordPositionedTable(obstacle, block.id, top + height, placements === undefined)
      placements?.push({ ...flow.location, page: flow.page.index, tableId: block.id, obstacle, bottom: top + height })
    }
    publishedFrame = frameKey()
    start = end
    if (start < measurement.height - EPSILON) {
      continued = true
      if (measurement.pageBreaks?.some(boundary => Math.abs(boundary.at - start) <= EPSILON)) flow.pageBreak()
      else flow.nextColumn()
    }
  }
}
