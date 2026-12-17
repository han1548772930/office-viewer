import { SheetAxes, type SheetAxis } from '../../domain/sheet-axis-structure.ts'
import { fixedArrayLayoutIndex } from '../../features/sheet-workbench/sheet-fixed-array-index.ts'
import type { ExcelSheetView } from '../../services/excelViewAdapter'
import type { RenderRect } from '../contracts'
import { normalizeSheetFreeze } from '../../domain/sheet-freeze.ts'
import { hiddenSheetRows, hiddenSheetColumns, sheetAxisViewHiddenSpans } from '../../features/sheet-workbench/sheet-row-visibility.ts'
import { isSheetCellCoverable } from '../../features/sheet-workbench/sheet-cell-text-layout.ts'
import { sheetOutlineCanvasLevels, getSheetOutlineViewModels, type SheetOutlineViewModel } from '../../features/sheet-outline/sheet-outline-view.ts'
import { effectiveSheetRowSizes, sheetAxisSpanAt, SparseAxisIndex as AxisIndex } from '../../domain/sheet-axis.ts'
export { SparseAxisIndex as AxisIndex } from '../../domain/sheet-axis.ts'

export type SpreadsheetRenderSheet = ExcelSheetView & {
  columnWidths?: Record<number, number>
  rowHeights?: Record<number, number>
  hiddenRows?: number[]
  hiddenColumns?: number[]
  outlineHiddenColumns?: number[]
  showGridlines?: boolean
}
export interface GridViewport { width: number; height: number; scrollLeft: number; scrollTop: number; zoom: number; headerWidth?: number; headerHeight?: number }
/** A non-cell page shares drawing transforms without inventing a grid selection. */
export interface SpreadsheetPageLayout {
  originX: number; originY: number; paddingX: number; paddingY: number; width: number; height: number
}
export interface GridRange { startRow: number; startColumn: number; endRow: number; endColumn: number; rangeType?: 0 | 1 | 2 | 3 }
export type GridHit = { kind: 'cell'; row: number; column: number; key: string } | { kind: 'fill-handle'; range: GridRange } | { kind: 'row'; row: number } | { kind: 'column'; column: number } | { kind: 'all' } | { kind: 'resize-row'; row: number; size: number } | { kind: 'resize-column'; column: number; size: number } | { kind: 'outline-line'; axis: SheetAxis; groupId: string } | { kind: 'outline-toggle'; axis: SheetAxis; groupId: string; collapsed: boolean } | { kind: 'outline-level'; axis: SheetAxis; level: number }
export interface OutlineControlRect extends RenderRect { axis: SheetAxis; groupId: string; collapsed: boolean }
export interface OutlineLevelControlRect extends RenderRect { axis: SheetAxis; level: number; active: boolean }
export const SHEET_OUTLINE_CONTROL_SIZE = 14
const OUTLINE_LANE_SIZE = 20
const OUTLINE_BUTTON_PADDING = 3
const OUTLINE_LINE_HIT_SIZE = 6

/** Persistent drawing coordinates retain the base header; these fields describe the viewport host. */
export function gridViewportHeaders(viewport: GridViewport): { width: number; height: number } {
  return { width: viewport.headerWidth ?? GRID_HEADER_WIDTH, height: viewport.headerHeight ?? GRID_HEADER_HEIGHT }
}
export const GRID_HEADER_WIDTH = 44
export const GRID_HEADER_HEIGHT = 26

export function sheetOutlineHeaderExtents(outline: SpreadsheetRenderSheet['outline']): { width: number; height: number } {
  const rows = outline ? sheetOutlineCanvasLevels(outline, 'row').length : 0
  const columns = outline ? sheetOutlineCanvasLevels(outline, 'column').length : 0
  return { width: GRID_HEADER_WIDTH + (rows ? rows * OUTLINE_LANE_SIZE : 0),
    height: GRID_HEADER_HEIGHT + (columns ? columns * OUTLINE_LANE_SIZE : 0) }
}

interface MergeEntry { range: GridRange; order: number }
interface MergeBand {
  startRow: number
  endRow: number
  columns: MergeEntry[]
  hasColumnOverlap: boolean
}
interface MergeRowNode {
  center: number
  byStart: MergeBand[]
  byEnd: MergeBand[]
  left?: MergeRowNode
  right?: MergeRowNode
}

function lowerBound(values: readonly number[], value: number): number {
  let low = 0, high = values.length
  while (low < high) {
    const middle = (low + high) >>> 1
    if (values[middle]! < value) low = middle + 1
    else high = middle
  }
  return low
}

function buildMergeRowIndex(bands: MergeBand[]): MergeRowNode | undefined {
  if (!bands.length) return undefined
  const ordered = [...bands].sort((a, b) => a.startRow - b.startRow || a.endRow - b.endRow)
  const center = ordered[Math.floor(ordered.length / 2)]!.startRow
  const crossing: MergeBand[] = [], left: MergeBand[] = [], right: MergeBand[] = []
  for (const band of ordered) {
    if (band.endRow < center) left.push(band)
    else if (band.startRow > center) right.push(band)
    else crossing.push(band)
  }
  return {
    center,
    byStart: crossing.sort((a, b) => a.startRow - b.startRow || a.endRow - b.endRow),
    byEnd: [...crossing].sort((a, b) => b.endRow - a.endRow || a.startRow - b.startRow),
    left: buildMergeRowIndex(left),
    right: buildMergeRowIndex(right),
  }
}

function findBandMerge(band: MergeBand, row: number, column: number): MergeEntry | undefined {
  if (band.hasColumnOverlap) {
    return band.columns.find(({ range }) => column >= range.startColumn && column <= range.endColumn)
  }
  let low = 0, high = band.columns.length
  while (low < high) {
    const middle = (low + high) >>> 1
    if (band.columns[middle]!.range.startColumn <= column) low = middle + 1
    else high = middle
  }
  const candidate = band.columns[low - 1]
  return candidate && column <= candidate.range.endColumn && row >= candidate.range.startRow && row <= candidate.range.endRow
    ? candidate
    : undefined
}

function visitMergeBands(node: MergeRowNode | undefined, row: number, visit: (band: MergeBand) => void): void {
  if (!node) return
  if (row < node.center) {
    for (const band of node.byStart) {
      if (band.startRow > row) break
      visit(band)
    }
    visitMergeBands(node.left, row, visit)
  } else if (row > node.center) {
    for (const band of node.byEnd) {
      if (band.endRow < row) break
      visit(band)
    }
    visitMergeBands(node.right, row, visit)
  } else {
    for (const band of node.byStart) visit(band)
  }
}

export function columnLabel(index: number): string {
  let label = '', cursor = index
  while (cursor >= 0) { label = String.fromCharCode(cursor % 26 + 65) + label; cursor = Math.floor(cursor / 26) - 1 }
  return label
}
export function cellAddress(row: number, column: number): string { return `${columnLabel(column)}${row + 1}` }
export function parseAddress(address: string): { row: number; column: number } | undefined {
  const match = /^([A-Z]+)([1-9]\d*)$/i.exec(address)
  if (!match) return undefined
  let column = 0
  for (const char of match[1].toUpperCase()) column = column * 26 + char.charCodeAt(0) - 64
  return { row: Number(match[2]) - 1, column: column - 1 }
}

export class SpreadsheetGeometry {
  readonly sheet: SpreadsheetRenderSheet
  readonly rows: AxisIndex
  readonly columns: AxisIndex
  readonly merges: GridRange[]
  private readonly mergeRowIndex: MergeRowNode | undefined
  private readonly contentColumns = new Map<number, number[]>()
  private readonly expandedMergeRanges = new Map<string, GridRange>()
  /** Exclusive model indices; the fixed panes start at frozenFirstRow/Column. */
  readonly frozenRows: number
  readonly frozenColumns: number
  readonly frozenFirstRow: number
  readonly frozenFirstColumn: number
  readonly sheetOriginX: number
  readonly sheetOriginY: number
  readonly frozenHeight: number
  readonly frozenWidth: number
  readonly headerWidth: number
  readonly headerHeight: number
  readonly rowOutlineGutterWidth: number
  readonly columnOutlineGutterHeight: number
  readonly page?: SpreadsheetPageLayout
  private readonly outlineViews: Record<'row' | 'column', SheetOutlineViewModel[]>
  private readonly outlineLevels: Record<'row' | 'column', ReturnType<typeof sheetOutlineCanvasLevels>>
  constructor(sheet: SpreadsheetRenderSheet, page?: SpreadsheetPageLayout, firstTableRow?: number) {
    this.sheet = sheet
    this.page = page
    this.outlineViews = { row: !page && sheet.outline ? getSheetOutlineViewModels(sheet.outline, 'row', sheet.rowCount) : [],
      column: !page && sheet.outline ? getSheetOutlineViewModels(sheet.outline, 'column', sheet.columnCount) : [] }
    this.outlineLevels = { row: !page && sheet.outline ? sheetOutlineCanvasLevels(sheet.outline, 'row') : [],
      column: !page && sheet.outline ? sheetOutlineCanvasLevels(sheet.outline, 'column') : [] }
    this.rowOutlineGutterWidth = this.outlineLevels.row.length ? this.outlineLevels.row.length * OUTLINE_LANE_SIZE : 0
    this.columnOutlineGutterHeight = this.outlineLevels.column.length ? this.outlineLevels.column.length * OUTLINE_LANE_SIZE : 0
    this.headerWidth = page?.paddingX ?? GRID_HEADER_WIDTH + this.rowOutlineGutterWidth
    this.headerHeight = page?.paddingY ?? GRID_HEADER_HEIGHT + this.columnOutlineGutterHeight
    // Parsed Office sheets carry their default axis sizes. The workbench keeps
    // its wider first column only for sheets without an explicit default.
    const defaultRowHeight = sheet.defaultRowHeight ?? 26
    const defaultColumnWidth = sheet.defaultColumnWidth ?? 112
    const columnWidths = sheet.defaultColumnWidth === undefined && !sheetAxisSpanAt(sheet.columnWidthSpans, 0)
      ? { 0: 152, ...sheet.columnWidths }
      : sheet.columnWidths
    const rowSizes = effectiveSheetRowSizes(sheet)
    this.rows = new AxisIndex(sheet.rowCount, defaultRowHeight, rowSizes.sizes, [...hiddenSheetRows(sheet)], rowSizes.spans, sheetAxisViewHiddenSpans(sheet, 'row'))
    this.columns = new AxisIndex(sheet.columnCount, defaultColumnWidth, columnWidths, [...hiddenSheetColumns(sheet)], sheet.columnWidthSpans, sheetAxisViewHiddenSpans(sheet, 'column'))
    const freeze = normalizeSheetFreeze(page ? {} : sheet.freeze ?? {}, sheet.rowCount, sheet.columnCount)
    this.frozenFirstRow = freeze.firstRow ?? 0
    this.frozenFirstColumn = freeze.firstColumn ?? 0
    this.frozenRows = this.frozenFirstRow + freeze.rows
    this.frozenColumns = this.frozenFirstColumn + freeze.columns
    this.sheetOriginX = page?.originX ?? this.columns.offset(this.frozenFirstColumn)
    const spaceAboveTable = !page && !this.frozenFirstRow && firstTableRow !== undefined ? this.rows.offset(firstTableRow) : Infinity
    const tableGap = spaceAboveTable < 28 ? 32 - spaceAboveTable : 0
    this.sheetOriginY = page?.originY ?? this.rows.offset(this.frozenFirstRow) - tableGap
    this.frozenHeight = page || !this.frozenRows ? 0 : this.rows.offset(this.frozenRows) - this.sheetOriginY
    this.frozenWidth = page ? 0 : this.columns.offset(this.frozenColumns) - this.sheetOriginX
    this.merges = (sheet.merges ?? []).flatMap(value => { const [a, b] = value.split(':'); const start = parseAddress(a), end = parseAddress(b ?? a); return start && end ? [{ startRow: Math.min(start.row, end.row), startColumn: Math.min(start.column, end.column), endRow: Math.max(start.row, end.row), endColumn: Math.max(start.column, end.column) }] : [] })
    const bands = new Map<string, MergeBand>()
    this.merges.forEach((range, order) => {
      const key = `${range.startRow}:${range.endRow}`
      let band = bands.get(key)
      if (!band) {
        band = { startRow: range.startRow, endRow: range.endRow, columns: [], hasColumnOverlap: false }
        bands.set(key, band)
      }
      band.columns.push({ range, order })
    })
    for (const band of bands.values()) {
      band.columns.sort((a, b) => a.range.startColumn - b.range.startColumn || a.order - b.order)
      for (let index = 1; index < band.columns.length; index += 1) {
        if (band.columns[index - 1]!.range.endColumn >= band.columns[index]!.range.startColumn) {
          band.hasColumnOverlap = true
          band.columns.sort((a, b) => a.order - b.order)
          break
        }
      }
    }
    this.mergeRowIndex = buildMergeRowIndex([...bands.values()])
    const arrays = page ? undefined : fixedArrayLayoutIndex()
    for (const [address, cell] of Object.entries(sheet.cells)) {
      const position = parseAddress(address)
      if (position && cell.formula && cell.metadata) arrays?.add(cell, position.row, position.column)
      if (!position || position.row >= this.rows.count || position.column >= this.columns.count
        || this.rows.size(position.row) <= 0 || this.columns.size(position.column) <= 0 || isSheetCellCoverable(cell)) continue
      const columns = this.contentColumns.get(position.row) ?? []
      columns.push(position.column)
      this.contentColumns.set(position.row, columns)
    }
    arrays?.publish(sheet.cells, parseAddress)
    for (const columns of this.contentColumns.values()) columns.sort((a, b) => a - b)
  }
  mergeAt(row: number, column: number): GridRange | undefined {
    let match: MergeEntry | undefined
    visitMergeBands(this.mergeRowIndex, row, band => {
      const candidate = findBandMerge(band, row, column)
      if (candidate && (!match || candidate.order < match.order)) match = candidate
    })
    return match?.range
  }
  /** Nearest visible content anchors can be outside the viewport; empty styled cells remain coverable. */
  contentColumnBefore(row: number, column: number): number | undefined {
    const columns = this.contentColumns.get(row) ?? []
    return columns[lowerBound(columns, column) - 1]
  }
  contentColumnAfter(row: number, column: number): number | undefined {
    const columns = this.contentColumns.get(row) ?? []
    return columns[lowerBound(columns, column + 1)]
  }
  /** Content, merged ranges and frozen-column boundaries delimit a text overflow lane. */
  overflowColumnBounds(row: number, column: number): { startColumn: number; endColumn: number } {
    const minimum = column < this.frozenColumns ? this.frozenFirstColumn : this.frozenColumns
    const maximum = column < this.frozenColumns ? this.frozenColumns - 1 : this.columns.count - 1
    const left = this.contentColumnBefore(row, column), right = this.contentColumnAfter(row, column)
    let startColumn = Math.max(minimum, left === undefined ? minimum : left + 1)
    let endColumn = Math.min(maximum, right === undefined ? maximum : right - 1)
    const inspect = ({ range }: MergeEntry) => {
      if (this.columns.offset(range.endColumn + 1) <= this.columns.offset(range.startColumn)) return
      if (range.endColumn < column) startColumn = Math.max(startColumn, range.endColumn + 1)
      else if (range.startColumn > column) endColumn = Math.min(endColumn, range.startColumn - 1)
      else { startColumn = column; endColumn = column }
    }
    visitMergeBands(this.mergeRowIndex, row, band => {
      if (band.hasColumnOverlap) { for (const entry of band.columns) inspect(entry); return }
      let low = 0, high = band.columns.length
      while (low < high) {
        const middle = (low + high) >>> 1
        if (band.columns[middle]!.range.startColumn <= column) low = middle + 1
        else high = middle
      }
      for (let index = low - 1; index >= 0; index--) {
        const entry = band.columns[index]!
        if (this.columns.offset(entry.range.endColumn + 1) <= this.columns.offset(entry.range.startColumn)) continue
        inspect(entry); break
      }
      for (let index = low; index < band.columns.length; index++) {
        const entry = band.columns[index]!
        if (this.columns.offset(entry.range.endColumn + 1) <= this.columns.offset(entry.range.startColumn)) continue
        inspect(entry); break
      }
    })
    return { startColumn, endColumn }
  }
  cellRect(row: number, column: number, viewport: GridViewport, merged = true): RenderRect {
    const range = merged ? this.mergeAt(row, column) : undefined
    const startRow = range?.startRow ?? row, startColumn = range?.startColumn ?? column
    const endRow = range?.endRow ?? row, endColumn = range?.endColumn ?? column
    const scale = viewport.zoom
    return {
      x: this.headerWidth + (this.columns.offset(startColumn) - this.sheetOriginX) * scale - (startColumn < this.frozenColumns ? 0 : viewport.scrollLeft),
      y: this.headerHeight + (this.rows.offset(startRow) - this.sheetOriginY) * scale - (startRow < this.frozenRows ? 0 : viewport.scrollTop),
      width: (this.columns.offset(endColumn + 1) - this.columns.offset(startColumn)) * scale,
      height: (this.rows.offset(endRow + 1) - this.rows.offset(startRow)) * scale,
    }
  }
  /** Cell selections include the complete transitive set of intersecting merged cells. */
  expandMergedRange(range: GridRange): GridRange {
    if (range.rangeType === 1 || range.rangeType === 2 || range.rangeType === 3 || !this.merges.length) return { ...range }
    const key = `${range.startRow}:${range.startColumn}:${range.endRow}:${range.endColumn}:${range.rangeType ?? ''}`
    const cached = this.expandedMergeRanges.get(key)
    if (cached) return { ...cached }
    const result = { ...range }
    let expanded = true
    while (expanded) {
      expanded = false
      for (const merge of this.merges) {
        if (merge.startRow > result.endRow || merge.endRow < result.startRow
          || merge.startColumn > result.endColumn || merge.endColumn < result.startColumn) continue
        const startRow = Math.min(result.startRow, merge.startRow), startColumn = Math.min(result.startColumn, merge.startColumn)
        const endRow = Math.max(result.endRow, merge.endRow), endColumn = Math.max(result.endColumn, merge.endColumn)
        if (startRow !== result.startRow || startColumn !== result.startColumn || endRow !== result.endRow || endColumn !== result.endColumn) {
          Object.assign(result, { startRow, startColumn, endRow, endColumn }); expanded = true
        }
      }
    }
    if (this.expandedMergeRanges.size >= 128) this.expandedMergeRanges.clear()
    this.expandedMergeRanges.set(key, { ...result })
    return result
  }
  /** Scroll offsets in CSS pixels, shared by keyboard navigation and the input bridge. */
  scrollForCell(row: number, column: number, viewport: GridViewport): { scrollLeft: number; scrollTop: number } {
    const current = { scrollLeft: viewport.scrollLeft, scrollTop: viewport.scrollTop }
    if (this.page) return current
    if (row < 0 || column < 0 || row >= this.rows.count || column >= this.columns.count || viewport.zoom <= 0 || !Number.isFinite(viewport.zoom)) return current
    const merge = this.mergeAt(row, column)
    const startRow = merge?.startRow ?? row, startColumn = merge?.startColumn ?? column
    const rect = this.cellRect(row, column, viewport)
    const reveal = (offset: number, position: number, size: number, leading: number, trailing: number, maximum: number) => {
      if (trailing <= leading || size <= 0) return offset
      // A wide column/tall row (including a merged range) cannot fit entirely.
      // Reveal its beginning instead of scrolling to the far edge and hiding
      // the active cell's input position behind the frozen panes.
      const next = size >= trailing - leading || position < leading
        ? offset + position - leading
        : position + size > trailing ? offset + position + size - trailing : offset
      return Math.max(0, Math.min(maximum, next))
    }
    return {
      scrollLeft: startColumn < this.frozenColumns ? viewport.scrollLeft : reveal(
        viewport.scrollLeft, rect.x, rect.width,
        this.headerWidth + this.frozenWidth * viewport.zoom, viewport.width,
        Math.max(0, this.headerWidth + (this.columns.offset(this.columns.count) - this.sheetOriginX) * viewport.zoom - viewport.width),
      ),
      scrollTop: startRow < this.frozenRows ? viewport.scrollTop : reveal(
        viewport.scrollTop, rect.y, rect.height,
        this.headerHeight + this.frozenHeight * viewport.zoom, viewport.height,
        Math.max(0, this.headerHeight + (this.rows.offset(this.rows.count) - this.sheetOriginY) * viewport.zoom - viewport.height),
      ),
    }
  }
  hitTest(x: number, y: number, viewport: GridViewport): GridHit | undefined {
    if (this.page) return undefined
    if (x < 0 || y < 0 || x >= viewport.width || y >= viewport.height) return undefined
    if (!this.rows.count || !this.columns.count) return undefined
    for (const control of this.outlineLevelRects()) if (containsPoint(control, x, y)) return { kind: 'outline-level', axis: control.axis, level: control.level }
    for (const control of this.outlineToggleRects(viewport).reverse()) if (containsPoint(control, x, y)) return { kind: 'outline-toggle', axis: control.axis, groupId: control.groupId, collapsed: control.collapsed }
    if (x < this.headerWidth && y < this.headerHeight) {
      return x >= this.rowOutlineGutterWidth && y >= this.columnOutlineGutterHeight ? { kind: 'all' } : undefined
    }
    if (x < this.rowOutlineGutterWidth || y < this.columnOutlineGutterHeight) {
      for (const line of this.outlineBracketLines(viewport).reverse()) {
        const row = line.axis === SheetAxes.Row
        if (row ? line.x1 !== line.x2 : line.y1 !== line.y2) continue
        const distance = row ? x - line.x1 : y - line.y1, along = row ? y : x
        if (Math.abs(distance) <= OUTLINE_LINE_HIT_SIZE / 2 && along >= (row ? line.y1 : line.x1) && along <= (line.hitEnd ?? (row ? line.y2 : line.x2)) && (line.clipEnd === undefined || along < line.clipEnd)) {
          return { kind: 'outline-line', axis: line.axis, groupId: line.groupId }
        }
      }
      return undefined
    }
    const scale = viewport.zoom
    const frozenWidth = this.frozenWidth * scale, frozenHeight = this.frozenHeight * scale
    const columnOffset = this.sheetOriginX + (x - this.headerWidth + (x >= this.headerWidth + frozenWidth ? viewport.scrollLeft : 0)) / scale
    const rowOffset = this.sheetOriginY + (y - this.headerHeight + (y >= this.headerHeight + frozenHeight ? viewport.scrollTop : 0)) / scale
    // AxisIndex.locate deliberately clamps for visible-range queries. A pointer
    // in the unused canvas area must not select that clamped (possibly hidden)
    // final row or column.
    if (x >= this.headerWidth && (!Number.isFinite(columnOffset) || columnOffset < 0 || columnOffset >= this.columns.offset(this.columns.count))) return undefined
    if (y >= this.headerHeight && (!Number.isFinite(rowOffset) || rowOffset < 0 || rowOffset >= this.rows.offset(this.rows.count))) return undefined
    const column = this.columns.locate(columnOffset)
    const row = this.rows.locate(rowOffset)
    if (y < this.headerHeight) {
      const rect = this.cellRect(0, column, viewport, false)
      if (Math.abs(x - rect.x - rect.width) < 4) return { kind: 'resize-column', column, size: this.columns.size(column) }
      return { kind: 'column', column }
    }
    if (x < this.headerWidth) {
      const rect = this.cellRect(row, 0, viewport, false)
      if (Math.abs(y - rect.y - rect.height) < 4) return { kind: 'resize-row', row, size: this.rows.size(row) }
      return { kind: 'row', row }
    }
    const merge = this.mergeAt(row, column)
    const targetRow = merge?.startRow ?? row, targetColumn = merge?.startColumn ?? column
    return { kind: 'cell', row: targetRow, column: targetColumn, key: cellAddress(targetRow, targetColumn) }
  }
  outlineLevelRects(): OutlineLevelControlRect[] {
    return (['row', 'column'] as const).flatMap(axis => this.outlineLevels[axis].map(control => ({
      ...control, x: axis === SheetAxes.Row ? OUTLINE_BUTTON_PADDING + (control.level - 1) * OUTLINE_LANE_SIZE : this.headerWidth - SHEET_OUTLINE_CONTROL_SIZE - OUTLINE_BUTTON_PADDING,
      y: axis === SheetAxes.Row ? this.headerHeight - SHEET_OUTLINE_CONTROL_SIZE - OUTLINE_BUTTON_PADDING : OUTLINE_BUTTON_PADDING + (control.level - 1) * OUTLINE_LANE_SIZE,
      width: SHEET_OUTLINE_CONTROL_SIZE, height: SHEET_OUTLINE_CONTROL_SIZE,
    })))
  }
  outlineToggleRects(viewport: GridViewport): OutlineControlRect[] {
    const rects: OutlineControlRect[] = []
    for (const axis of ['row', 'column'] as const) {
      const index = axis === SheetAxes.Row ? this.rows : this.columns
      const header = axis === SheetAxes.Row ? this.headerHeight : this.headerWidth
      const extent = axis === SheetAxes.Row ? viewport.height : viewport.width
      const frozen = axis === SheetAxes.Row ? this.frozenRows : this.frozenColumns
      const scroll = axis === SheetAxes.Row ? viewport.scrollTop : viewport.scrollLeft
      const origin = axis === SheetAxes.Row ? this.sheetOriginY : this.sheetOriginX
      const first = axis === SheetAxes.Row ? this.frozenFirstRow : this.frozenFirstColumn
      for (const view of this.outlineViews[axis]) {
        if (view.end < first) continue
        let center: number
        if (view.anchor !== null && index.size(view.anchor) > 0) {
          center = header + (index.offset(view.anchor) - origin + index.size(view.anchor) / 2) * viewport.zoom
            - (view.anchor < frozen ? 0 : scroll)
        } else {
          const boundary = header + (index.offset(view.anchorBoundary) - origin) * viewport.zoom
            - (view.anchorBoundary <= frozen ? 0 : scroll)
          center = view.summaryAtStart ? boundary + OUTLINE_BUTTON_PADDING + SHEET_OUTLINE_CONTROL_SIZE / 2
            : boundary - OUTLINE_BUTTON_PADDING - SHEET_OUTLINE_CONTROL_SIZE / 2
          // An outline spanning the whole axis has no adjacent summary cell.
          // Keep its collapsed boundary reachable even when every detail is hidden.
          if (view.collapsed) center = Math.max(header + OUTLINE_BUTTON_PADDING + SHEET_OUTLINE_CONTROL_SIZE / 2, center)
        }
        const position = center - SHEET_OUTLINE_CONTROL_SIZE / 2
        const anchored = view.anchor !== null && index.size(view.anchor) > 0
        const fixed = anchored ? view.anchor! < frozen : view.anchorBoundary <= frozen && frozen > first
        const split = header + (index.offset(frozen) - origin) * viewport.zoom
        if (position < (fixed ? header : split) || position + SHEET_OUTLINE_CONTROL_SIZE > (fixed ? Math.min(split, extent) : extent)) continue
        const lane = OUTLINE_BUTTON_PADDING + (view.depth - 1) * OUTLINE_LANE_SIZE
        rects.push({ axis, groupId: view.id, collapsed: view.collapsed,
          x: axis === SheetAxes.Row ? lane : position, y: axis === SheetAxes.Row ? position : lane,
          width: SHEET_OUTLINE_CONTROL_SIZE, height: SHEET_OUTLINE_CONTROL_SIZE })
      }
    }
    return rects
  }
  outlineBracketLines(viewport: GridViewport): Array<{ axis: SheetAxis; x1: number; y1: number; x2: number; y2: number; groupId: string; hitEnd?: number; clipEnd?: number }> {
    const lines: Array<{ axis: SheetAxis; x1: number; y1: number; x2: number; y2: number; groupId: string; hitEnd?: number; clipEnd?: number }> = []
    for (const axis of ['row', 'column'] as const) {
      const index = axis === SheetAxes.Row ? this.rows : this.columns
      const header = axis === SheetAxes.Row ? this.headerHeight : this.headerWidth
      const extent = axis === SheetAxes.Row ? viewport.height : viewport.width
      const frozen = axis === SheetAxes.Row ? this.frozenRows : this.frozenColumns
      const scroll = axis === SheetAxes.Row ? viewport.scrollTop : viewport.scrollLeft
      const origin = axis === SheetAxes.Row ? this.sheetOriginY : this.sheetOriginX
      const first = axis === SheetAxes.Row ? this.frozenFirstRow : this.frozenFirstColumn
      const frozenEnd = Math.min(extent, header + (index.offset(frozen) - origin) * viewport.zoom)
      for (const view of this.outlineViews[axis]) {
        if (view.collapsed) continue
        const lane = OUTLINE_LANE_SIZE / 2 + (view.depth - 1) * OUTLINE_LANE_SIZE
        const add = (start: number, end: number, offset: number, low: number, high: number) => {
          if (end < start || high <= low) return
          const rawStart = header + (index.offset(start) - origin) * viewport.zoom - offset
          const rawEnd = header + (index.offset(end + 1) - origin) * viewport.zoom - offset
          const first = Math.max(low, rawStart), last = Math.min(high, rawEnd)
          if (last <= first) return
          const line = (a: number, b: number, tick = false) => lines.push({ axis, groupId: view.id,
            ...(!tick ? { hitEnd: Math.max(b, hitOrigin + SHEET_OUTLINE_CONTROL_SIZE), clipEnd: high } : {}),
            x1: axis === SheetAxes.Row ? lane : a, y1: axis === SheetAxes.Row ? a : lane,
            x2: axis === SheetAxes.Row ? lane + (tick ? 8 : 0) : b, y2: axis === SheetAxes.Row ? b : lane + (tick ? 8 : 0) })
          const summary = view.anchor
          const adjacent = summary !== null && (summary < frozen) === (start < frozen) && index.size(summary) > 0
            ? header + (index.offset(summary) - origin + index.size(summary) / 2) * viewport.zoom - offset : undefined
          const before = view.summaryAtStart && view.start === start && adjacent !== undefined ? Math.max(low, adjacent) : first
          const after = !view.summaryAtStart && view.end === end && adjacent !== undefined ? Math.min(high, adjacent) : last
          // Measure before clipping. Scrolling a long line past the seam must
          // not create a second minimum-length hit area at the seam.
          const hitOrigin = view.summaryAtStart && view.start === start && adjacent !== undefined ? adjacent : rawStart
          line(before, after)
          if (!view.summaryAtStart && rawStart >= low && start === view.start) line(first, first, true)
          if (view.summaryAtStart && rawEnd <= high && end === view.end) line(last, last, true)
        }
        add(Math.max(view.start, first), Math.min(view.end, frozen - 1), 0, header, frozenEnd)
        add(Math.max(view.start, frozen), view.end, scroll, frozenEnd, extent)
      }
    }
    return lines
  }
  firstVisibleCell(viewport: GridViewport): { row: number; column: number } {
    return {
      row: this.frozenRows ? this.frozenFirstRow : this.rows.locate(Math.max(0, viewport.scrollTop / viewport.zoom)),
      column: this.frozenColumns ? this.frozenFirstColumn : this.columns.locate(Math.max(0, viewport.scrollLeft / viewport.zoom)),
    }
  }
  panes(viewport: GridViewport): Array<{ rows: number[]; columns: number[]; clip: RenderRect }> {
    if (this.page) {
      const left = this.headerWidth - viewport.scrollLeft, top = this.headerHeight - viewport.scrollTop
      const x = Math.max(0, left), y = Math.max(0, top)
      return [{ rows: [], columns: [], clip: { x, y,
        width: Math.max(0, Math.min(viewport.width, left + this.page.width * viewport.zoom) - x),
        height: Math.max(0, Math.min(viewport.height, top + this.page.height * viewport.zoom) - y) } }]
    }
    const z = viewport.zoom, fw = Math.max(0, Math.min(viewport.width - this.headerWidth, this.frozenWidth * z)), fh = Math.max(0, Math.min(viewport.height - this.headerHeight, this.frozenHeight * z))
    const frozenRows = this.rows.visible(this.sheetOriginY, this.sheetOriginY + fh / z, this.frozenFirstRow, this.frozenRows)
    const frozenColumns = this.columns.visible(this.sheetOriginX, this.sheetOriginX + fw / z, this.frozenFirstColumn, this.frozenColumns)
    const rows = this.rows.visible(this.sheetOriginY + (viewport.scrollTop + fh) / z, this.sheetOriginY + (viewport.scrollTop + viewport.height - this.headerHeight) / z, this.frozenRows)
    const columns = this.columns.visible(this.sheetOriginX + (viewport.scrollLeft + fw) / z, this.sheetOriginX + (viewport.scrollLeft + viewport.width - this.headerWidth) / z, this.frozenColumns)
    return [
      { rows, columns, clip: { x: this.headerWidth + fw, y: this.headerHeight + fh, width: viewport.width - this.headerWidth - fw, height: viewport.height - this.headerHeight - fh } },
      { rows: frozenRows, columns, clip: { x: this.headerWidth + fw, y: this.headerHeight, width: viewport.width - this.headerWidth - fw, height: fh } },
      { rows, columns: frozenColumns, clip: { x: this.headerWidth, y: this.headerHeight + fh, width: fw, height: viewport.height - this.headerHeight - fh } },
      { rows: frozenRows, columns: frozenColumns, clip: { x: this.headerWidth, y: this.headerHeight, width: fw, height: fh } },
    ].map(pane => ({ ...pane, clip: { ...pane.clip, width: Math.max(0, pane.clip.width), height: Math.max(0, pane.clip.height) } }))
  }
}

function containsPoint(rect: RenderRect, x: number, y: number): boolean {
  return x >= rect.x && x < rect.x + rect.width && y >= rect.y && y < rect.y + rect.height
}
