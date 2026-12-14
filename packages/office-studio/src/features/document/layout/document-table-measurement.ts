import type { DocumentBlock, DocumentCodeConfig } from '../../../domain/model'
import { tableForBlock } from '../model/document-model'
import { documentTableCellTarget, documentTableGrid, type DocumentTableGridCell } from '../model/document-table-grid'
import { documentTableAppearanceSlots } from '../model/document-table-merge-origin'
import { authoredCellBorder, documentTableBorderDefaults, documentTablePageFrameBorders, documentTablePaintBorder, documentTablePaintBorders, documentTableCellFill,
  documentTableHasWidth, documentTableRowProperties, DOCUMENT_TABLE_MIN_ROW_HEIGHT } from '../model/document-table-style'
import type { ParagraphListMarker } from '../model/document-lists'
import type { DocumentTextLayoutDisplay, LayoutCell, LayoutDivider, LayoutImage, LayoutLine, LayoutMeasurer, LayoutRect, LayoutTableRowMetric, LayoutFlowLocation } from './document-layout-types'
import { type DocumentTableRowBox, documentTableGridInsets, documentTableRowHeightInset, documentTableRowBoxes, documentTableCellBox, type DocumentTableCellBox } from './document-table-spacing'
import { appendVerticalTableContent } from './document-table-vertical'
import { measureDocumentTableColumnSteps } from './document-table-intrinsic-widths'
import { completeDocumentLayout, type DocumentPaginationProgress } from './document-layout-types'
import { documentTableCellContentContainers } from '../model/document-table-continuations'
import { measureDocumentBlockCollectionSteps, intersectDocumentRect as intersectTableRect, translateDocumentLine as translateTableLine,
  translateDocumentRect as translateTableRect, type DocumentBlockContentMeasurement, type DocumentCellPageBreak } from './document-block-measurement'
import type { LayoutContainerDecoration } from './document-layout-types'
import type { DocumentTableSourceContinuation } from './document-block-continuation'

export { intersectDocumentRect as intersectTableRect, translateDocumentLine as translateTableLine, translateDocumentRect as translateTableRect } from './document-block-measurement'

interface CellAlignment {
  row: number
  offset: number
  firstLine: number
  lineCount: number
  firstDivider: number
  dividerCount: number
}

export interface TableVerticalInterval {
  cellId?: string
  alignment?: CellAlignment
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
  pageBreaks?: DocumentCellPageBreak[]
  rowBoxes?: DocumentTableRowBox[]
  /** Relative to the row origin, so earlier page gaps do not invalidate them. */
  pendingAlignments?: Map<number, CellAlignment[]>
  independentTextRows?: Map<number, Map<string, number>>
  rowPagination?: { opening: number; finalMinimum: number; resumed: boolean; trailingSpace?: boolean }[]
  width: number; height: number; rowHeights: number[]; rowStarts: number[]; headerHeight: number; headerRowCount: number
  lines: LayoutLine[]; cells: LayoutCell[]; images: LayoutImage[]; dividers: LayoutDivider[]; tables: MeasuredDocumentTable[]; containers: LayoutContainerDecoration[]
  /** Visible lines/images are atomic; row and paragraph keeps may relax when oversized. */
  indivisible: TableVerticalInterval[]
}
interface CellContent extends DocumentBlockContentMeasurement { verticalExtent?: number; terminator: boolean; box: DocumentTableCellBox; owner: DocumentTableGridCell; width: number; x: number }
const EPSILON = 1e-6

const verticalBlock = (block: DocumentBlock) => block.type === 'paragraph' || block.type === 'code'

function verticalCellHeight(part: DocumentBlockContentMeasurement, inline: number): number | undefined {
  if (part.tables.length || part.pageBreaks?.length || part.images.some(image => !image.listMarkerTarget && !image.anchor)
    || part.dividers.some(rule => !rule.paragraphBorderSide) || part.containers.some(frame => frame.kind !== 'code')
    || part.lines.some(line => line.embedded || line.pictureInputAnchorImageId || line.glyphs.some(glyph => glyph.comb))) return
  // Frames and rules span the logical measure, even when their text is
  // shorter. Unwrapped code scrolls inside that measure.
  let height = part.dividers.length || part.containers.length ? inline : 0
  for (const line of part.lines) if (line.height > 0 && !line.codeBlock?.containerId) {
    height = Math.max(height, line.x + line.width + (line.codeBlock ? 8 : 0))
  }
  for (const image of part.images) height = Math.max(height, image.x + image.width)
  return height
}

/** Nested grids have their own row axes. Keep their physical rows and cell
 * identities while placing the surrounding paragraphs in vertical bands. */
function* measureMixedVerticalCell(groups: readonly DocumentBlock[][], width: number, inline: number,
  direction: 'tbRlV' | 'tbLrV' | 'btLr',
  measure: (width: number, groups: DocumentBlock[][], final: boolean) => Generator<DocumentPaginationProgress, DocumentBlockContentMeasurement>) {
  const output: DocumentBlockContentMeasurement = { height: 0, lines: [], images: [], tables: [], cells: [],
    containers: [], dividers: [], indivisible: [] }
  for (const [groupIndex, group] of groups.entries()) {
    for (let start = 0; start < group.length;) {
      const vertical = verticalBlock(group[start]!)
      let end = start + 1
      while (end < group.length && verticalBlock(group[end]!) === vertical) end++
      const range = [group.slice(start, end)], final = end === group.length && groupIndex + 1 === groups.length
      let part = yield* measure(vertical ? inline : width, range, final)
      const top = output.height
      const height = vertical ? verticalCellHeight(part, inline) : undefined
      if (height !== undefined) {
        const clip = { x: 0, y: top, width, height: Math.max(1, height) }
        appendVerticalTableContent(part, output, clip, direction, 0)
        output.height += clip.height
      } else {
        if (vertical) part = yield* measure(width, range, final)
        const shift = <T extends LayoutRect & { clip?: LayoutRect }>(item: T) => ({
          ...translateTableRect(item, 0, top), ...(item.clip ? { clip: translateTableRect(item.clip, 0, top) } : {}),
        })
        for (const line of part.lines) output.lines.push(translateTableLine(line, 0, top))
        for (const image of part.images) output.images.push(shift(image))
        for (const cell of part.cells) output.cells.push(shift(cell))
        for (const divider of part.dividers) output.dividers.push(shift(divider))
        for (const container of part.containers) output.containers.push(shift(container))
        for (const table of part.tables) output.tables.push({ ...shift(table), rows: table.rows.map(row => ({ ...row, y: row.y + top })) })
        for (const entry of part.indivisible) output.indivisible.push({ ...entry,
          start: top + entry.start, end: top + entry.end,
          ...(entry.firstLineEnd === undefined ? {} : { firstLineEnd: top + entry.firstLineEnd }) })
        for (const boundary of part.pageBreaks ?? []) (output.pageBreaks ??= []).push({ ...boundary, at: top + boundary.at })
        output.height += part.height
      }
      start = end
    }
  }
  return output
}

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
  // The marker precedes the vertical text run. A physical strip must carry
  // both, including when the first glyph starts at the next available cut.
  const start = 'glyphs' in item && item.verticalBaseline != null && item.markerStyle
    ? Math.min(0, item.markerStyle.x - item.x) : 0
  const reverse = 'glyphs' in item && item.bottomToTop
  const band = start < 0 ? { ...item, y: item.y + (reverse ? 0 : start), height: item.height - start } : item
  const inner = item.tableInnerClip
  if (!inner || !item.clip) return documentTableVisibleContent(band)
  return documentTableVisibleContent({ ...band, clip: { ...item.clip, x: item.x + inner.left, width: inner.width } })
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

/** For ordinary text, assemble sibling cell pages by ordinal. Shorter
 * sections leave space before the next section. Each boundary retains its
 * block id for a later reflow with a different width. */
function alignCellBreaks(group: CellContent[], maximum: number, resumed: boolean): void {
  if (!group.some(cell => cell.pageBreaks?.length) || group.some(cell => cell.owner.rowSpan > 1
    || cell.tables.length || cell.containers.length || cell.images.length || cell.dividers.length
    || cell.verticalExtent !== undefined || cell.lines.some(line => line.embedded))) return
  const totals: number[] = []
  for (const cell of group) {
    const { margin } = cell.box
    let previous = 0, part = 0
    for (const boundary of cell.pageBreaks ?? []) {
      const extent = boundary.at - previous + (part === 0 && resumed ? 0 : margin.top) + margin.bottom
      if (extent > maximum + EPSILON) return
      totals[part] = Math.max(totals[part] ?? 0, extent)
      previous = boundary.at
      part++
    }
    const tail = cell.height - previous + (part && resumed ? margin.top : 0)
    if (tail <= maximum + EPSILON) totals[part] = Math.max(totals[part] ?? 0, tail)
  }
  const starts = prefix(totals)
  for (const cell of group) {
    const breaks = cell.pageBreaks
    if (!breaks?.length) continue
    const top = resumed ? 0 : cell.box.margin.top
    const shifts = breaks.map((boundary, index) => starts[index + 1]! - boundary.at + cell.box.margin.top - top)
    const shiftAt = (at: number) => {
      let low = 0, high = breaks.length
      while (low < high) {
        const mid = (low + high) >>> 1
        if (breaks[mid]!.at <= at + EPSILON) low = mid + 1
        else high = mid
      }
      return low ? shifts[low - 1]! : 0
    }
    cell.lines = cell.lines.map(line => translateTableLine(line, 0, shiftAt(line.y)))
    cell.indivisible = cell.indivisible.map(interval => {
      const dy = shiftAt(interval.start)
      return { ...interval, start: interval.start + dy, end: interval.end + dy,
        ...(interval.firstLineEnd === undefined ? {} : { firstLineEnd: interval.firstLineEnd + dy }) }
    })
    cell.height += shifts.at(-1)!
    cell.pageBreaks = breaks.map((boundary, index) => ({ ...boundary, at: starts[index + 1]! - top }))
  }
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
    const direction = owner.cell.style.textDirection
    const groups = documentTableCellContentContainers(owner.cell)
    const containers = direction === 'tbRl' ? groups.map(group => group.map(child => {
      if (child.type !== 'paragraph' || child.style.direction === 'ltr' || child.style.direction === 'rtl') return child
      return { ...child, style: { ...child.style, direction: 'rtl' as const } }
    })) : groups
    const rotated = direction === 'tbRlV' || direction === 'tbLrV' || direction === 'btLr'
    const vertical = rotated && containers.every(group => group.every(verticalBlock))
    const mixed = rotated && !vertical && containers.some(group => group.some(verticalBlock))
    const rowExtent = rotated ? properties.slice(owner.row, owner.row + owner.rowSpan)
      .reduce((sum, row) => sum + Math.max(0, row.height ?? 0), 0) : 0
    const inlineExtent = rowExtent > 0 ? Math.max(1, rowExtent - (resumed ? consumed : 0))
      : Number.isFinite(maximumObjectHeight) ? maximumObjectHeight : width
    const measure = (limit: number, groups = containers, final = true) => measureDocumentBlockCollectionSteps(groups, { width: limit, markers, measurer,
      measureTable: measureDocumentTable, measureTableSteps: measureDocumentTableSteps,
      target: paragraphId => documentTableCellTarget(block.id, owner, paragraphId), tableCellId: owner.cell.id,
      hideCellEndMark: final && traditional && owner.cell.style.tcHideMark === true,
      tableDepth: depth + 1, nextTableDepth: depth + 1, maximumObjectHeight,
      maximumImageHeight: maximumObjectHeight - top - margin.bottom, display, code,
      ...(resumed ? { continuation: continuation?.content } : {}) })
    const usable = Math.max(1, inlineExtent - top - margin.bottom)
    let content = mixed
      ? yield* measureMixedVerticalCell(containers, contentWidth, usable, direction, measure)
      : yield* measure(vertical ? usable : contentWidth)
    let verticalExtent: number | undefined
    if (vertical) {
      const height = verticalCellHeight(content, usable)
      if (height === undefined) {
        content = yield* measure(contentWidth)
      } else {
        verticalExtent = content.height
        content = { ...content, height }
      }
    }
    const row = properties[owner.row]!
    const terminator = !resumed && row.heightRule === 'atLeast' && (row.height ?? 0) > 0 && singleCellTerminator(containers, content)
    contents.push({ ...content, verticalExtent, terminator, owner, box, width, x: columns[owner.column]! + insets.left, height: content.height + top + margin.bottom })
    if (tracked) yield { phase: 'table-cells', completed: contents.length, total }
  }
  if (contents.some(content => content.pageBreaks?.length)) {
    const peers = new Map<number, CellContent[]>()
    for (const content of contents) {
      const row = content.owner.row
      if (!peers.has(row)) peers.set(row, [])
      peers.get(row)!.push(content)
    }
    for (const [row, group] of peers) if (properties[row]!.heightRule !== 'exact') {
      alignCellBreaks(group, maximumObjectHeight, row === firstRow && consumed > EPSILON)
    }
  }
  // An already completed cell may exceed a full page solely through
  // space-after. It can relinquish that excess only if a sibling actually
  // needs another fragment. A tall blank paragraph is still content.
  if (traditional && Number.isFinite(maximumObjectHeight) && maximumObjectHeight > EPSILON) {
    const continuedRows = new Set<number>()
    const candidates: CellContent[] = []
    for (const content of contents) {
      const { owner, box: { margin }, trailingParagraphSpace: after } = content
      const row = properties[owner.row]!
      if (owner.rowSpan !== 1 || !row.allowSplit || row.heightRule === 'exact' || content.terminator
        || content.height <= maximumObjectHeight + EPSILON || content.verticalExtent !== undefined) continue
      const last = content.lines.at(-1)
      const bottom = last && last.y + last.height + margin.bottom + (owner.row === firstRow && consumed > EPSILON ? 0 : margin.top)
      if (bottom !== undefined && bottom > maximumObjectHeight + EPSILON) continuedRows.add(owner.row)
      if (after && bottom !== undefined && bottom <= maximumObjectHeight + EPSILON
        && Math.abs(content.height - bottom - after) <= EPSILON && !content.tables.length && !content.images.length
        && !content.containers.length && !content.dividers.length && !content.lines.some(line => line.embedded
          || line.glyphs.some(glyph => glyph.imageAtom || glyph.shapeAtom || glyph.chartAtom))) candidates.push(content)
    }
    for (const content of candidates) if (continuedRows.has(content.owner.row)) content.height = maximumObjectHeight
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
  // A table made entirely of headers has no body to carry a repeat.
  // Keep the declaration in the document so later row edits can reactivate it.
  // Header flags belong to physical rows. A crossing anchor can be clipped
  // at the frame edge, but it cannot make unrelated body cells repeat.
  const headerRowCount = table.headerRowCount === properties.length ? 0 : table.headerRowCount ?? 0
  // A first line must be measurable in every uncovered cell for the
  // precomputed-row shortcut. A continued merge has no new opening line.
  const explicitRows = new Set<number>()
  for (const content of contents) if (content.pageBreaks?.length) {
    for (let row = content.owner.row; row < content.owner.row + content.owner.rowSpan; row++) explicitRows.add(row)
  }
  const independentTextRows = new Map<number, Map<string, number>>()
  if (depth === 0) {
    const mixed = new Set<number>()
    for (const content of contents) {
      const { owner } = content
      if (owner.rowSpan > 1 || content.verticalExtent !== undefined || content.tables.length || content.containers.length
        || content.images.length || content.dividers.length || content.pageBreaks?.length || content.terminator
        || content.lines.some(line => line.embedded || line.hiddenCellEndMark || line.glyphs.some(glyph => glyph.imageAtom || glyph.chartAtom || glyph.shapeAtom))
        || content.indivisible.some(interval => interval.kind !== 'paragraph')) {
        for (let i = 0; i < owner.rowSpan; i++) mixed.add(owner.row + i)
      }
    }
    for (let row = 0; row < properties.length; row++) {
      if (!mixed.has(row) && properties[row]!.allowSplit && properties[row]!.heightRule !== 'exact') independentTextRows.set(row, new Map())
    }
  }
  for (const { owner, height } of contents) {
    independentTextRows.get(owner.row)?.set(owner.cell.id, height)
  }
  const openings = properties.map(() => ({ minimum: Infinity, peer: 0, trailingSpace: false }))
  for (const content of contents) {
    const { owner, box: { margin }, lines } = content
    const opening = openings[owner.row]!, first = lines[0]
    if (content.hasCellTrailingSpace) opening.trailingSpace = true
    if (owner.rowSpan > 1 || content.verticalExtent !== undefined || content.tables.length || content.images.length
      || content.containers.length || !first || first.height <= EPSILON || first.hiddenCellEndMark
      || first.glyphs.some(glyph => glyph.imageAtom || glyph.chartAtom || glyph.shapeAtom)) {
      opening.minimum = 0
      continue
    }
    const inkEnd = margin.top + first.y + first.height
    opening.minimum = Math.min(opening.minimum, inkEnd + margin.bottom)
    // In traditional mode retain siblings if one nonempty cell would lose
    // its entire first fragment. Ignore suppressed structural terminators.
    if (traditional && !content.terminator) opening.peer = Math.max(opening.peer, inkEnd)
  }
  const rowPagination = properties.map((row, index) => {
    const resumed = index === firstRow && consumed > EPSILON
    const { minimum, peer } = openings[index]!
    const opening = !resumed && !explicitRows.has(index) && minimum > 0 && Number.isFinite(minimum) ? Math.max(minimum, peer) : 0
    const finalMinimum = traditional && row.heightRule === 'atLeast' && row.height !== undefined
      ? row.height + resizeInsets[index]! : 0
    return { opening, finalMinimum, resumed, trailingSpace: openings[index]!.trailingSpace }
  })
  const starts = prefix(heights), result: DocumentTableMeasurement = { rowBoxes: rows, width: columns.at(-1)! + insets.left + insets.right, height: starts.at(-1)!,
    rowHeights: heights, rowStarts: starts, headerRowCount, rowPagination, independentTextRows,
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
    const split = resumed || explicitRows.has(owner.row) || height > maximumObjectHeight + EPSILON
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
      const direction = owner.cell.style.textDirection
      const leftToRight = direction === 'btLr' || direction === 'tbLrV'
      const inset = leftToRight ? margin.left : margin.right
      const center = Math.max(0, (content.width - content.verticalExtent) / 2 - inset)
      const offset = split ? 0 : align === 'center' ? center : align === 'bottom' ? space : 0
      appendVerticalTableContent(content, result, clip, leftToRight ? direction : 'tbRlV', offset,
        { x: content.x, y, width: content.width, height })
      if (tracked) yield { phase: 'table-cells', completed: contents.length + index + 1, total }
      continue
    }
    // A short first page can split a row that would fit on an empty page.
    // Keep the unsplit layout until the flow has chosen a physical cut.
    let alignment: CellAlignment | undefined
    const offset = dy - y - top
    if (depth === 0 && offset > EPSILON && owner.rowSpan === 1 && !content.terminator
      && !content.tables.length && !content.images.length && !content.containers.length
      && !content.lines.some(line => line.embedded || line.clip)) {
      alignment = { row: owner.row, offset, firstLine: result.lines.length, lineCount: content.lines.length,
        firstDivider: result.dividers.length, dividerCount: content.dividers.length }
      const pending = result.pendingAlignments ??= new Map<number, CellAlignment[]>()
      const group = pending.get(owner.row) ?? []
      group.push(alignment)
      pending.set(owner.row, group)
    }
    for (const source of content.lines) {
      // A positive minimum can be smaller than the empty caret line. Keep
      // its insertion point inside the visible row without growing the row.
      const line = translateTableLine(source, dx, dy)
      if (owner.cell.style.textDirection === 'lrTbV') line.rotateEastAsian = true
      if (independentTextRows.has(owner.row)) line.tableCellId = owner.cell.id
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
    for (const boundary of content.pageBreaks ?? []) {
      const at = dy + boundary.at
      if (at > clip.y + EPSILON && at < clip.y + clip.height - EPSILON) {
        (result.pageBreaks ??= []).push({ blockId: boundary.blockId, at })
      }
    }
    for (const interval of content.indivisible) {
      const start = Math.max(clip.y, interval.start + dy), end = Math.min(clip.y + clip.height, interval.end + dy)
      if (end > start + EPSILON) result.indivisible.push({ ...interval, start, end, ...(independentTextRows.has(owner.row) ? { cellId: owner.cell.id } : {}), ...(alignment ? { alignment } : {}),
        ...(interval.firstLineEnd === undefined ? {} : { firstLineEnd: Math.min(end, Math.max(start, interval.firstLineEnd + dy)) }) })
    }
    if (tracked) yield { phase: 'table-cells', completed: contents.length + index + 1, total }
  }
  const alignedLines = new Map<number, CellAlignment>()
  for (const group of result.pendingAlignments?.values() ?? []) for (const alignment of group) {
    for (let i = 0; i < alignment.lineCount; i++) alignedLines.set(alignment.firstLine + i, alignment)
  }
  for (const [index, item] of [...result.lines, ...result.images].entries()) {
    const visible = documentTablePaginationContent(item), alignment = alignedLines.get(index)
    if (visible.width > 0 && visible.height > EPSILON) result.indivisible.push({ start: visible.y, end: visible.y + visible.height,
      kind: 'glyphs' in item ? 'line' : 'image', ...(item.tableCellId ? { cellId: item.tableCellId } : {}), ...(alignment ? { alignment } : {}) })
  }
  properties.forEach((row, index) => {
    const start = starts[index]!, end = starts[index + 1]!
    if (!row.allowSplit || row.heightRule === 'exact') result.indivisible.push({ start, end, kind: 'row' })
    if (!traditional || row.heightRule !== 'atLeast' || row.height === undefined) return
    // Protect just the authored opening band. tableCut relaxes this interval
    // when the band exceeds a fresh page, even for a nonsplitting row.
    const minimum = row.height + resizeInsets[index]! - (index === firstRow ? consumed : 0)
    if (minimum > EPSILON && (row.allowSplit || minimum < end - start - EPSILON)) {
      result.indivisible.push({ start, end: Math.min(end, start + minimum), kind: 'row' })
    }
  })
  result.pageBreaks?.sort((left, right) => left.at - right.at)
  result.indivisible.sort((a, b) => a.start - b.start || a.end - b.end)
  return result
}

/** Build a provisional split without moving the cell clips. If a keep moves
 * the entire row, the caller discards this view and retains author alignment. */
export function topAlignDocumentTableRow(source: DocumentTableMeasurement, row: number): DocumentTableMeasurement {
  const group = source.pendingAlignments?.get(row)
  if (!group) return source
  const lines = source.lines.slice(), dividers = source.dividers.slice()
  for (const { firstLine, lineCount, firstDivider, dividerCount, offset } of group) {
    for (let i = firstLine; i < firstLine + lineCount; i++) {
      const line = lines[i]!
      lines[i] = { ...translateTableLine(line, 0, -offset), clip: line.clip }
    }
    for (let i = firstDivider; i < firstDivider + dividerCount; i++) {
      dividers[i] = translateTableRect(dividers[i]!, 0, -offset)
    }
  }
  const indivisible = source.indivisible.map(interval => {
    if (interval.alignment?.row !== row) return interval
    const { alignment: { offset }, ...rest } = interval
    return { ...rest, start: interval.start - offset, end: interval.end - offset,
      ...(interval.firstLineEnd === undefined ? {} : { firstLineEnd: interval.firstLineEnd - offset }) }
  }).sort((a, b) => a.start - b.start || a.end - b.end)
  const pendingAlignments = new Map(source.pendingAlignments)
  pendingAlignments.delete(row)
  return { ...source, pendingAlignments, lines, dividers, indivisible }
}

/**
 * Staggered cell lines need not share a natural page boundary. Insert derived
 * space before all crossing objects, so every line moves whole to the next
 * fragment. Stretch intersected row/cell rectangles and shift later rows;
 * this affects the layout only, never row settings or text in the document.
 */
export function insertDocumentTablePageGap(measurement: DocumentTableMeasurement, at: number, height: number): void {
  if (height <= EPSILON) return
  shiftTableSuffix(measurement, at, height)
}

/** Change the final physical strip, leaving measured contentHeight and the
 * authored row untouched. A nested table ending here keeps its own size. */
export function resizeDocumentTableRowTail(measurement: DocumentTableMeasurement, row: number, delta: number): void {
  if (Math.abs(delta) <= EPSILON) return
  shiftTableSuffix(measurement, measurement.rowStarts[row + 1]!, delta, row)
}

interface CellGap { at: number; height: number }

/** Each cell has its own line breaks. A late line in another cell may still
 * fit even when it starts below the first crossing line in this row. */
export function insertDocumentCellLineGaps(measurement: DocumentTableMeasurement, row: number, end: number,
  crossing: readonly TableVerticalInterval[]): boolean {
  const heights = measurement.independentTextRows?.get(row)
  if (!heights || !crossing.length) return false
  const gaps = new Map<string, CellGap>()
  let at = end
  for (const interval of crossing) {
    if (!interval.cellId || !heights.has(interval.cellId) || interval.kind !== 'line') return false
    at = Math.min(at, interval.start)
    const previous = gaps.get(interval.cellId)
    if (!previous || previous.at > interval.start) gaps.set(interval.cellId, { at: interval.start, height: end - interval.start })
  }
  const origin = measurement.rowStarts[row]!, bottom = measurement.rowStarts[row + 1]!
  const stable = { at: bottom, height: 0 }
  const gapFor = (id: string | undefined, y: number) => id && y >= origin - EPSILON && y < bottom - EPSILON
    ? gaps.get(id) ?? stable : undefined
  // A previous gap or an authored minimum may already leave enough room for
  // a shorter cell. Only the new maximum physical extent grows the frame.
  const next = new Map(heights)
  let extra = 0
  for (const [cellId, gap] of gaps) {
    const height = heights.get(cellId)! + gap.height
    next.set(cellId, height)
    extra = Math.max(extra, origin + height - bottom)
  }
  measurement.independentTextRows = new Map(measurement.independentTextRows).set(row, next)
  shiftTableSuffix(measurement, at, extra, undefined, gapFor)
  return true
}

function shiftTableSuffix(measurement: DocumentTableMeasurement, at: number, height: number, endingRow?: number,
  gapFor?: (id: string | undefined, y: number) => CellGap | undefined): void {
  const source = measurement.tables[0]!
  const shiftedRect = <T extends LayoutRect>(rect: T): T => rect.y >= at - EPSILON ? translateTableRect(rect, 0, height)
    : rect.y + rect.height > at + EPSILON ? { ...rect, height: rect.height + height } : { ...rect }
  const shiftedClip = <T extends LayoutRect & { clip?: LayoutRect }>(item: T): T => ({ ...shiftedRect(item), ...(item.clip ? { clip: shiftedRect(item.clip) } : {}) })
  measurement.lines = measurement.lines.map(line => {
    const anchor = line.hiddenCellEndMark ? documentTableEndMarkAnchor(line) : line.y
    const gap = gapFor?.(line.tableCellId, anchor)
    const shifted = anchor >= (gap?.at ?? at) - EPSILON ? translateTableLine(line, 0, gap?.height ?? height) : { ...line }
    if (line.clip) shifted.clip = shiftedRect(line.clip)
    return shifted
  })
  measurement.containers = measurement.containers.map(shiftedClip)
  measurement.images = measurement.images.map(image => ({ ...image, ...(image.y >= at - EPSILON ? { y: image.y + height } : {}),
    ...(image.clip ? { clip: shiftedRect(image.clip) } : {}) }))
  measurement.cells = measurement.cells.map(cell => {
    const shifted = shiftedClip(cell)
    if (endingRow !== undefined && cell.tableId === source.tableId && cell.row !== undefined
      && cell.row + (cell.rowSpan ?? 1) === endingRow + 1) shifted.height = cell.height + height
    return shifted
  })
  measurement.dividers = measurement.dividers.map(divider => ({
    ...(divider.vertical ? shiftedRect(divider) : divider.y >= at - EPSILON ? translateTableRect(divider, 0, height) : divider),
    ...(divider.clip ? { clip: shiftedRect(divider.clip) } : {}),
  }))
  measurement.tables = measurement.tables.map(table => {
    const extend = endingRow !== undefined && table === source
    const shifted = shiftedClip(table)
    if (extend) shifted.height = table.height + height
    return { ...shifted, rows: table.rows.map(row => extend && row.row === endingRow
      ? { ...row, height: row.height + height } : shiftedRect({ ...row, x: 0, width: 0 })) }
  })
  if (measurement.pageBreaks) measurement.pageBreaks = measurement.pageBreaks.map(boundary => boundary.at > at + EPSILON
    ? { ...boundary, at: boundary.at + height } : boundary)
  measurement.indivisible = measurement.indivisible.map(interval => {
    const gap = gapFor?.(interval.cellId, interval.start), cut = gap?.at ?? at, delta = gap?.height ?? height
    return { ...(interval.start >= cut - EPSILON
      ? { ...interval, start: interval.start + delta, end: interval.end + delta }
      : documentTableSoftKeep(interval) && interval.end > cut + EPSILON ? { ...interval, end: interval.end + delta } : interval),
      ...(interval.firstLineEnd !== undefined && interval.firstLineEnd > cut + EPSILON ? { firstLineEnd: interval.firstLineEnd + delta } : {}) }
  })
  const root = measurement.tables[0]!
  measurement.height += height
  measurement.rowHeights = root.rows.map(row => row.height)
  measurement.rowStarts = [...root.rows.map(row => row.y), root.y + root.height]
  measurement.headerHeight = measurement.headerRowCount ? measurement.rowStarts[measurement.headerRowCount]! : 0
  measurement.indivisible.sort((a, b) => a.start - b.start || a.end - b.end)
}
