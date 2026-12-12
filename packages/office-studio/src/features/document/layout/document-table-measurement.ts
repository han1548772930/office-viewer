import type { DocumentBlock, DocumentCodeConfig } from '../../../domain/model'
import { tableForBlock } from '../model/document-model'
import { documentTableCellTarget, documentTableGrid, type DocumentTableGridCell } from '../model/document-table-grid'
import { documentTableAppearanceSlots } from '../model/document-table-merge-origin'
import { authoredCellBorder, documentTableBorderDefaults, documentTablePageFrameBorders, documentTablePaintBorder, documentTablePaintBorders, documentTableCellFill,
  documentTableHasWidth, documentTableRowProperties, DOCUMENT_TABLE_MIN_ROW_HEIGHT } from '../model/document-table-style'
import type { ParagraphListMarker } from '../model/document-lists'
import type { DocumentTextLayoutDisplay, LayoutCell, LayoutDivider, LayoutImage, LayoutLine, LayoutMeasurer, LayoutRect, LayoutTableRowMetric, LayoutFlowLocation } from './document-layout-types'
import { type DocumentTableRowBox, documentTableGridInsets, documentTableRowHeightInset, documentTableRowBoxes, documentTableCellBox, type DocumentTableCellBox } from './document-table-spacing'
import { verticalTableLine } from './document-table-vertical'
import { measureDocumentTableColumnSteps } from './document-table-intrinsic-widths'
import { completeDocumentLayout, type DocumentPaginationProgress } from './document-layout-types'
import { documentTableCellContentContainers } from '../model/document-table-continuations'
import { measureDocumentBlockCollectionSteps, intersectDocumentRect as intersectTableRect, translateDocumentLine as translateTableLine,
  translateDocumentRect as translateTableRect, type DocumentBlockContentMeasurement } from './document-block-measurement'
import type { LayoutContainerDecoration } from './document-layout-types'
import type { DocumentTableSourceContinuation } from './document-block-continuation'

export { intersectDocumentRect as intersectTableRect, translateDocumentLine as translateTableLine, translateDocumentRect as translateTableRect } from './document-block-measurement'

export interface TableVerticalInterval {
  start: number; end: number; kind: 'line' | 'image' | 'row' | 'paragraph'
  /** A cell paragraph stays unstarted while only its opening clearance is consumed. */
  firstLineEnd?: number
}
export const documentTableSoftKeep = (interval: TableVerticalInterval): boolean => interval.kind === 'row' || interval.kind === 'paragraph'
/** Paragraph keepLines relaxes after its first real text fragment; a row's
 * nonsplitting remainder keeps the established row policy. */
export const documentTableActiveKeep = (interval: TableVerticalInterval, start: number): boolean => interval.kind === 'row'
  || interval.kind === 'paragraph' && (interval.firstLineEnd === undefined
    ? interval.start >= start - 1e-6 : interval.firstLineEnd > start + 1e-6)
export interface MeasuredDocumentTable extends LayoutRect, Partial<LayoutFlowLocation> {
  /** Distance from the frame origin to the physical column grid. */
  gridInsetLeft?: number
  gridInsetTop?: number; gridInsetBottom?: number
  /** A declared table width survives measurement separately from grid widths. */
  explicitTableWidth?: boolean
  nestedViewportWidth?: number
  tableId: string; depth: number; columnWidths: number[]; rows: LayoutTableRowMetric[]
  clip?: LayoutRect
  continuedBefore?: boolean
}
export interface DocumentTableMeasurement {
  rowBoxes?: DocumentTableRowBox[]
  width: number; height: number; rowHeights: number[]; rowStarts: number[]; headerHeight: number; headerRowCount: number
  lines: LayoutLine[]; cells: LayoutCell[]; images: LayoutImage[]; dividers: LayoutDivider[]; tables: MeasuredDocumentTable[]; containers: LayoutContainerDecoration[]
  /** Visible lines/images are atomic; row and paragraph keeps may relax when oversized. */
  indivisible: TableVerticalInterval[]
}
interface CellContent extends DocumentBlockContentMeasurement { verticalExtent?: number; terminator: boolean; box: DocumentTableCellBox; owner: DocumentTableGridCell; width: number; x: number }
const EPSILON = 1e-6

/** Empty paragraphs have no ink. Keep their existing insertion line atomic
 * during pagination without changing the measured line or its text width. */
/** The zero-ink mark belongs to the following strip at an internal cut and
 * to the last strip at the cell's trailing clip edge. */
export function documentTableEndMarkAnchor(line: LayoutLine): number {
  if (!line.clip) return line.y
  return Math.max(line.clip.y, Math.min(line.y, line.clip.y + line.clip.height - EPSILON * 2))
}

export function documentTableVisibleContent(item: LayoutLine | LayoutImage): LayoutRect {
  if ('glyphs' in item && item.start === item.end && !item.glyphs.length && item.width === 0 && item.clip
    && item.x >= item.clip.x && item.x <= item.clip.x + item.clip.width) {
    return intersectTableRect({ ...item.clip, y: item.y, height: item.height }, item.clip)
  }
  return item.clip ? intersectTableRect(item, item.clip) : item
}

/** Pagination must keep the vertical band of horizontal overflow content.
 * The original clip remains in place for unscrolled output and printing. */
export function documentTablePaginationContent(item: LayoutLine | LayoutImage): LayoutRect {
  if ('glyphs' in item && item.hiddenCellEndMark) return { x: item.x, y: documentTableEndMarkAnchor(item), width: 0, height: 0 }
  const inner = item.tableInnerClip
  if (!inner || !item.clip) return documentTableVisibleContent(item)
  return documentTableVisibleContent({ ...item, clip: { ...item.clip, x: item.x + inner.left, width: inner.width } })
}

function translatedClipped<T extends LayoutRect & { clip?: LayoutRect }>(item: T, dx: number, dy: number, parent: LayoutRect): T {
  const shifted = translateTableRect(item, dx, dy)
  return { ...shifted, clip: item.clip ? intersectTableRect(translateTableRect(item.clip, dx, dy), parent) : { ...parent } }
}
function singleCellTerminator(containers: DocumentBlock[][], content: DocumentBlockContentMeasurement): boolean {
  if (containers.length !== 1 || containers[0]!.length !== 1 || content.lines.length !== 1
    || content.images.length || content.tables.length || content.containers.length || content.dividers.length) return false
  const paragraph = containers[0]![0]!, line = content.lines[0]!
  const { spacingRule, lineHeight } = paragraph.style
  if ((spacingRule === 'exact' || spacingRule === 'atLeast') && lineHeight > 0) return false
  return paragraph.type === 'paragraph' && !paragraph.runs.some(run => run.text.length > 0)
    && line.start === line.end && !line.glyphs.length
}

function prefix(values: readonly number[]): number[] {
  const positions = [0]
  for (const value of values) positions.push(positions.at(-1)! + value)
  return positions
}
/** Relative measurement is shared by pagination and table resize controls, without mutating the model. */
export function measureDocumentTable(block: DocumentBlock, available: number, markers: Map<string, ParagraphListMarker>, measurer: LayoutMeasurer, depth = 0, maximumObjectHeight = Number.POSITIVE_INFINITY,
  display?: DocumentTextLayoutDisplay, code?: DocumentCodeConfig, continuation?: DocumentTableSourceContinuation): DocumentTableMeasurement {
  return completeDocumentLayout(measureDocumentTableSteps(block, available, markers, measurer, depth, maximumObjectHeight, display, code, continuation))
}

export function* measureDocumentTableSteps(block: DocumentBlock, available: number, markers: Map<string, ParagraphListMarker>, measurer: LayoutMeasurer,
  depth = 0, maximumObjectHeight = Number.POSITIVE_INFINITY, display?: DocumentTextLayoutDisplay, code?: DocumentCodeConfig,
  continuation?: DocumentTableSourceContinuation): Generator<DocumentPaginationProgress, DocumentTableMeasurement> {
  const table = tableForBlock(block)
  if (!table) throw new RangeError('表格模型不存在')
  const grid = documentTableGrid(table)
  const firstRow = continuation?.row ?? 0, consumed = continuation?.consumedHeight ?? 0
  if (continuation && (table.rows[firstRow]?.id !== continuation.rowId || !Number.isFinite(consumed) || consumed < 0)) throw new RangeError('表格续排来源或高度无效。')
  const widths = yield* measureDocumentTableColumnSteps(block, available, markers, measurer, display, code)
  const columns = prefix(widths), contents: CellContent[] = []
  const tracked = grid.anchors.length >= 32, total = grid.anchors.length * 2
  if (tracked) yield { phase: 'table-cells', completed: 0, total }
  const properties = table.rows.map((_row, index) => documentTableRowProperties(table, index))
  const traditional = display?.paragraphBorderTraditional === true
  const rows = documentTableRowBoxes(grid, traditional), insets = documentTableGridInsets(rows)
  for (const owner of grid.anchors) {
    const width = columns[owner.column + owner.colSpan]! - columns[owner.column]!
    const box = documentTableCellBox(grid, owner, width, rows, traditional), { margin } = box
    const resumed = !!continuation?.content && (consumed > EPSILON || owner.row < firstRow) && owner.row <= firstRow && owner.row + owner.rowSpan > firstRow
    const top = resumed ? 0 : margin.top
    const contentWidth = Math.max(1, width - margin.left - margin.right)
    const containers = documentTableCellContentContainers(owner.cell)
    const vertical = owner.cell.style.textDirection === 'tbRlV' && !code
      && containers.every(group => group.every(child => child.type === 'paragraph' && !markers.has(child.id)))
    const rowExtent = vertical ? properties.slice(owner.row, owner.row + owner.rowSpan)
      .reduce((sum, row) => sum + Math.max(0, row.height ?? 0), 0) : 0
    const inlineExtent = rowExtent > 0 ? Math.max(1, rowExtent - (resumed ? consumed : 0))
      : Number.isFinite(maximumObjectHeight) ? maximumObjectHeight : width
    const measure = (limit: number) => measureDocumentBlockCollectionSteps(containers, { width: limit, markers, measurer,
      measureTable: measureDocumentTable, measureTableSteps: measureDocumentTableSteps,
      target: paragraphId => documentTableCellTarget(block.id, owner, paragraphId), tableCellId: owner.cell.id,
      hideCellEndMark: traditional && owner.cell.style.tcHideMark === true,
      tableDepth: depth + 1, nextTableDepth: depth + 1, maximumObjectHeight,
      maximumImageHeight: maximumObjectHeight - top - margin.bottom, display, code,
      ...(resumed ? { continuation: continuation?.content } : {}) })
    let content = yield* measure(vertical ? Math.max(1, inlineExtent - top - margin.bottom) : contentWidth)
    let verticalExtent: number | undefined
    if (vertical) {
      if (content.images.length || content.tables.length || content.dividers.length || content.containers.length
        || content.lines.some(line => line.marker || line.embedded || line.tabBars?.length || line.codeBlock || line.pictureInputAnchorImageId
          || line.glyphs.some(glyph => glyph.note || glyph.chartAtom || glyph.shapeAtom || glyph.imageAtom || glyph.comb))) {
        content = yield* measure(contentWidth)
      } else {
        verticalExtent = content.height
        let height = 0
        for (const line of content.lines) if (line.height > 0) height = Math.max(height, line.x + line.width)
        content = { ...content, height }
      }
    }
    const row = properties[owner.row]!
    const terminator = !resumed && row.heightRule === 'atLeast' && (row.height ?? 0) > 0 && singleCellTerminator(containers, content)
    contents.push({ ...content, verticalExtent, terminator, owner, box, width, x: columns[owner.column]! + insets.left, height: content.height + top + margin.bottom })
    if (tracked) yield { phase: 'table-cells', completed: contents.length, total }
  }
  const resizeInsets = properties.map((row, index) => documentTableRowHeightInset(rows, index, row.heightRule === 'exact', traditional))
  const heights = properties.map((row, index) => {
    const inset = resizeInsets[index]!
    if (row.heightRule === 'exact') return (row.height ?? DOCUMENT_TABLE_MIN_ROW_HEIGHT) + inset
    const minimum = row.heightRule === 'atLeast' && row.height !== undefined ? row.height + inset : 0
    return minimum > 0 ? minimum : DOCUMENT_TABLE_MIN_ROW_HEIGHT
  })
  if (consumed > 0) heights[firstRow] = Math.max(0, heights[firstRow]! - consumed)
  for (const content of contents) if (!content.terminator && content.owner.rowSpan === 1 && properties[content.owner.row]!.heightRule !== 'exact') {
    heights[content.owner.row] = Math.max(heights[content.owner.row]!, content.height)
  }
  // Add merged content overflow once, in source order. Explicit exact heights
  // are protected, so a fixed tail falls back to the last adjustable row.
  for (const content of contents) {
    const { owner } = content
    if (owner.rowSpan === 1 || content.terminator) continue
    const end = owner.row + owner.rowSpan
    const first = continuation?.content && end > firstRow ? Math.max(owner.row, firstRow) : owner.row
    let deficit = content.height, last = -1
    for (let row = first; row < end; row++) {
      deficit -= heights[row]!
      if (properties[row]!.heightRule !== 'exact') last = row
    }
    if (deficit > EPSILON && last >= 0) heights[last] = heights[last]! + deficit
  }
  let headerRowCount = table.headerRowCount ?? 0
  // Imported header flags can end inside a rowSpan. Repeat its complete
  // merged owner in the view, without changing the persisted declaration.
  while (grid.anchors.some(owner => owner.row < headerRowCount && owner.row + owner.rowSpan > headerRowCount)) {
    headerRowCount = Math.max(headerRowCount, ...grid.anchors.filter(owner => owner.row < headerRowCount).map(owner => owner.row + owner.rowSpan))
  }
  const starts = prefix(heights), result: DocumentTableMeasurement = { rowBoxes: rows, width: columns.at(-1)! + insets.left + insets.right, height: starts.at(-1)!,
    rowHeights: heights, rowStarts: starts, headerRowCount,
    headerHeight: starts[headerRowCount]!, lines: [], cells: [], images: [], dividers: [], tables: [], containers: [], indivisible: [] }
  result.tables.push({ tableId: block.id, depth, x: 0, y: 0, width: result.width, height: result.height, continuedBefore: consumed > 0,
    ...(insets.left ? { gridInsetLeft: insets.left } : {}),
    ...(documentTableHasWidth(table) ? { explicitTableWidth: true } : {}),
    columnWidths: widths, rows: table.rows.map((row, index) => ({ row: index, id: row.id, ...(resizeInsets[index] ? { resizeInset: resizeInsets[index] } : {}), ...(rows?.[index]?.frame ? { spacingFrame: rows[index]!.frame } : {}), y: starts[index]!, height: heights[index]!, contentHeight: heights[index]! })) })
  for (const [index, content] of contents.entries()) {
    const { owner, box: { margin, spacingInsets } } = content
    const resumed = !!continuation?.content && (consumed > EPSILON || owner.row < firstRow) && owner.row <= firstRow && owner.row + owner.rowSpan > firstRow
    const top = resumed ? 0 : margin.top, y = starts[resumed ? firstRow : owner.row]!, height = starts[owner.row + owner.rowSpan]! - y
    const extra = Math.max(0, height - content.height), align = owner.cell.style.verticalAlign ?? 'top'
    const split = resumed || height > maximumObjectHeight + EPSILON
    const center = Math.max(0, (height - (content.height - top - margin.bottom)) / 2 - top)
    const dy = y + top + (split ? 0 : align === 'center' ? center : align === 'bottom' ? extra : 0), dx = content.x + margin.left
    const clip = { x: dx, y: y + top, width: Math.max(0, content.width - margin.left - margin.right), height: Math.max(0, height - top - margin.bottom) }
    const slots = owner.rowSpan > 1 ? documentTableAppearanceSlots(grid, owner) : undefined
    const pageFrameBorders = documentTablePageFrameBorders(grid, owner)
    const mergeRight = owner.rowSpan > 1 ? authoredCellBorder(grid, owner, 'right') : undefined
    const mergePageTops = owner.rowSpan > 1 ? Array.from({ length: owner.rowSpan - 1 }, (_, offset) => {
      const previous = slots?.[offset * owner.colSpan]?.appearance?.borders
      const current = slots?.[(offset + 1) * owner.colSpan]?.appearance?.borders
      const defaults = documentTableBorderDefaults(table, owner.row + offset + 1), inside = defaults?.insideHorizontal
      const secondary = previous?.bottom ?? documentTableBorderDefaults(table, owner.row + offset)?.insideHorizontal
      const frame = !current?.top && inside
        ? documentTablePaintBorder(defaults?.top ?? { ...inside, width: 0 }, secondary) : undefined
      const row = owner.row + offset + 1, neighbour = grid.cellAt(row, owner.column + owner.colSpan)
      const right = documentTablePaintBorder(mergeRight, neighbour && authoredCellBorder(grid, neighbour, 'left'))
      return { row, right, border: documentTablePaintBorder(current?.top ?? inside, secondary), ...(frame ? { frame } : {}) }
    }) : undefined
    result.cells.push({ x: content.x, y, width: content.width, height, target: documentTableCellTarget(block.id, owner), page: 0,
      contentMargin: { ...margin, top }, ...(spacingInsets ? { spacingInsets } : {}),
      fill: documentTableCellFill(table, owner.cell), borders: documentTablePaintBorders(grid, owner), ...(mergePageTops ? { mergePageTops } : {}),
      ...(pageFrameBorders ? { pageFrameBorders } : {}), tableId: block.id, cellId: owner.cell.id,
      row: owner.row, columnIndex: owner.column, rowSpan: owner.rowSpan, colSpan: owner.colSpan, depth, continuedBefore: resumed })
    if (content.verticalExtent != null) {
      const space = Math.max(0, clip.width - content.verticalExtent)
      const center = Math.max(0, (content.width - content.verticalExtent) / 2 - margin.right)
      const shift = split ? 0 : align === 'center' ? center : align === 'bottom' ? space : 0
      const right = clip.x + clip.width - shift
      for (const source of content.lines) {
        const line = verticalTableLine(source, right, clip.y, clip)
        if (shift > 0) line.verticalCellAlignmentShift = shift
        result.lines.push(line)
      }
      if (tracked) yield { phase: 'table-cells', completed: contents.length + index + 1, total }
      continue
    }
    for (const source of content.lines) {
      // A positive minimum can be smaller than the empty caret line. Keep
      // its insertion point inside the visible row without growing the row.
      const line = translateTableLine(source, dx, dy)
      if (content.terminator && height > 0) {
        const region = clip.height > 0 ? clip : { ...clip, y, height }
        line.y = Math.max(region.y, Math.min(line.y, region.y + region.height - line.height))
        line.clip = { ...region }
        result.lines.push(line)
        continue
      }
      line.clip = line.clip ? intersectTableRect(line.clip, clip) : { ...clip }
      result.lines.push(line)
    }
    result.cells.push(...content.cells.map(item => translatedClipped(item, dx, dy, clip)))
    result.images.push(...content.images.map(item => translatedClipped(item, dx, dy, clip)))
    // Paragraph rules extend through the author's padding into cell margins;
    // text still clips to the content box, while rules stop at the cell box.
    const borderClip = { x: content.x, y, width: content.width, height }
    result.dividers.push(...content.dividers.map(item => translatedClipped(item, dx, dy, item.paragraphBorderSide ? borderClip : clip)))
    result.containers.push(...content.containers.map(item => translatedClipped(item, dx, dy, clip)))
    result.tables.push(...content.tables.map(item => ({ ...translatedClipped(item, dx, dy, clip), rows: item.rows.map(row => ({ ...row, y: row.y + dy })) })))
    for (const interval of content.indivisible) {
      const start = Math.max(clip.y, interval.start + dy), end = Math.min(clip.y + clip.height, interval.end + dy)
      if (end > start + EPSILON) result.indivisible.push({ ...interval, start, end,
        ...(interval.firstLineEnd === undefined ? {} : { firstLineEnd: Math.min(end, Math.max(start, interval.firstLineEnd + dy)) }) })
    }
    if (tracked) yield { phase: 'table-cells', completed: contents.length + index + 1, total }
  }
  for (const item of [...result.lines, ...result.images]) {
    const visible = documentTablePaginationContent(item)
    if (visible.width > 0 && visible.height > EPSILON) result.indivisible.push({ start: visible.y, end: visible.y + visible.height, kind: 'glyphs' in item ? 'line' : 'image' })
  }
  properties.forEach((row, index) => {
    const start = starts[index]!, end = starts[index + 1]!
    if (!row.allowSplit) result.indivisible.push({ start, end, kind: 'row' })
    if (!traditional || row.heightRule !== 'atLeast' || row.height === undefined) return
    // Protect just the authored opening band. tableCut relaxes this interval
    // when the band exceeds a fresh page, even for a nonsplitting row.
    const minimum = row.height + resizeInsets[index]! - (index === firstRow ? consumed : 0)
    if (minimum > EPSILON && (row.allowSplit || minimum < end - start - EPSILON)) {
      result.indivisible.push({ start, end: Math.min(end, start + minimum), kind: 'row' })
    }
  })
  result.indivisible.sort((a, b) => a.start - b.start || a.end - b.end)
  return result
}

/**
 * Staggered cell lines need not share a natural page boundary. Insert derived
 * space before all crossing objects, so every line moves whole to the next
 * fragment. Stretch intersected row/cell rectangles and shift later rows;
 * this affects the layout only, never row settings or text in the document.
 */
export function insertDocumentTablePageGap(measurement: DocumentTableMeasurement, at: number, height: number): void {
  if (height <= EPSILON) return
  const shiftedRect = <T extends LayoutRect>(rect: T): T => rect.y >= at - EPSILON ? translateTableRect(rect, 0, height)
    : rect.y + rect.height > at + EPSILON ? { ...rect, height: rect.height + height } : { ...rect }
  const shiftedClip = <T extends LayoutRect & { clip?: LayoutRect }>(item: T): T => ({ ...shiftedRect(item), ...(item.clip ? { clip: shiftedRect(item.clip) } : {}) })
  measurement.lines = measurement.lines.map(line => {
    const anchor = line.hiddenCellEndMark ? documentTableEndMarkAnchor(line) : line.y
    const shifted = anchor >= at - EPSILON ? translateTableLine(line, 0, height) : { ...line }
    if (line.clip) shifted.clip = shiftedRect(line.clip)
    return shifted
  })
  measurement.containers = measurement.containers.map(shiftedClip)
  measurement.images = measurement.images.map(image => ({ ...image, ...(image.y >= at - EPSILON ? { y: image.y + height } : {}),
    ...(image.clip ? { clip: shiftedRect(image.clip) } : {}) }))
  measurement.cells = measurement.cells.map(shiftedClip)
  measurement.dividers = measurement.dividers.map(divider => ({
    ...(divider.vertical ? shiftedRect(divider) : divider.y >= at - EPSILON ? translateTableRect(divider, 0, height) : divider),
    ...(divider.clip ? { clip: shiftedRect(divider.clip) } : {}),
  }))
  measurement.tables = measurement.tables.map(table => ({ ...shiftedClip(table), rows: table.rows.map(row => shiftedRect({ ...row, x: 0, width: 0 })) }))
  measurement.indivisible = measurement.indivisible.map(interval => ({ ...(interval.start >= at - EPSILON
    ? { ...interval, start: interval.start + height, end: interval.end + height }
    : documentTableSoftKeep(interval) && interval.end > at + EPSILON ? { ...interval, end: interval.end + height } : interval),
    ...(interval.firstLineEnd !== undefined && interval.firstLineEnd > at + EPSILON ? { firstLineEnd: interval.firstLineEnd + height } : {}) }))
  const root = measurement.tables[0]!
  measurement.height += height
  measurement.rowHeights = root.rows.map(row => row.height)
  measurement.rowStarts = [...root.rows.map(row => row.y), root.y + root.height]
  measurement.headerHeight = measurement.headerRowCount ? measurement.rowStarts[measurement.headerRowCount]! : 0
  measurement.indivisible.sort((a, b) => a.start - b.start || a.end - b.end)
}
