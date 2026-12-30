import type { GridRange, GridViewport, SpreadsheetGeometry } from './layout.ts'
import type { DrawCommand, LineCommand, RectCommand, RenderRect } from '../contracts.ts'
import { resolveSheetFillTarget, sheetFillPointerTarget } from '../../features/sheet-workbench/sheet-fill-target.ts'

export const SHEET_SELECTION_STROKE_WIDTH = 2
export const SHEET_GUIDE_STROKE_WIDTH = 1
export const SHEET_SELECTION_HANDLE_SIZE = 6
const SHEET_SELECTION_HANDLE_HIT_SIZE = 14

type SheetRangePane = ReturnType<SpreadsheetGeometry['panes']>[number]

/** Project the entire range in this pane's coordinate system. The endpoint
 * from a scrolled pane can otherwise appear in the middle of a frozen pane. */
function sheetRangePaneOutline(geometry: SpreadsheetGeometry, range: GridRange, viewport: GridViewport, pane: SheetRangePane) {
  range = geometry.expandMergedRange(range)
  const { clip } = pane
  if (clip.width <= 0 || clip.height <= 0
    || !pane.rows.some(row => row >= range.startRow && row <= range.endRow)
    || !pane.columns.some(column => column >= range.startColumn && column <= range.endColumn)) return
  const frozenRow = pane.rows[0]! < geometry.frozenRows, frozenColumn = pane.columns[0]! < geometry.frozenColumns
  const inset = SHEET_GUIDE_STROKE_WIDTH / 2
  const originX = geometry.headerWidth - geometry.sheetOriginX * viewport.zoom - (frozenColumn ? 0 : viewport.scrollLeft) + inset
  const originY = geometry.headerHeight - geometry.sheetOriginY * viewport.zoom - (frozenRow ? 0 : viewport.scrollTop) + inset
  const left = originX + geometry.columns.offset(range.startColumn) * viewport.zoom
  const right = originX + geometry.columns.offset(range.endColumn + 1) * viewport.zoom
  const top = originY + geometry.rows.offset(range.startRow) * viewport.zoom
  const bottom = originY + geometry.rows.offset(range.endRow + 1) * viewport.zoom
  return { left, top, right, bottom,
    ownsLeft: range.startColumn >= geometry.frozenFirstColumn && (range.startColumn < geometry.frozenColumns) === frozenColumn,
    ownsRight: (range.endColumn < geometry.frozenColumns) === frozenColumn,
    ownsTop: range.startRow >= geometry.frozenFirstRow && (range.startRow < geometry.frozenRows) === frozenRow,
    ownsBottom: (range.endRow < geometry.frozenRows) === frozenRow }
}

export function sheetSelectionOutlineCommand(geometry: SpreadsheetGeometry, range: GridRange, viewport: GridViewport,
  pane: SheetRangePane, color: string, strokeWidth = SHEET_SELECTION_STROKE_WIDTH): RectCommand | undefined {
  const outline = sheetRangePaneOutline(geometry, range, viewport, pane)
  if (!outline) return
  const clip = pane.clip
  // Unowned edges are beyond the clip, even if a hidden/tiny next cell would
  // put a centered stroke across the seam. A single rect also closes corners.
  const x = outline.ownsLeft ? outline.left : Math.min(outline.left, clip.x - strokeWidth)
  const y = outline.ownsTop ? outline.top : Math.min(outline.top, clip.y - strokeWidth)
  const right = outline.ownsRight ? outline.right : Math.max(outline.right, clip.x + clip.width + strokeWidth)
  const bottom = outline.ownsBottom ? outline.bottom : Math.max(outline.bottom, clip.y + clip.height + strokeWidth)
  return { kind: 'rect', x, y, width: right - x, height: bottom - y, fill: 'transparent', stroke: color, strokeWidth, pixelSnap: true, clip }
}

/** Source outlines use the same visible panes as selection and emit only visible dash segments, even for whole-sheet ranges. */
export function sheetRangeDashedOutlineCommands(
  geometry: SpreadsheetGeometry,
  range: GridRange,
  viewport: GridViewport,
  color = '#2C53F1',
): LineCommand[] {
  const commands: LineCommand[] = []
  const width = SHEET_GUIDE_STROKE_WIDTH, inset = width / 2, dash = 4, period = 7
  const addEdge = (start: number, end: number, fixed: number, horizontal: boolean, clip: RenderRect) => {
    const low = horizontal ? clip.x : clip.y
    const high = low + (horizontal ? clip.width : clip.height)
    const crossLow = horizontal ? clip.y : clip.x
    const crossHigh = crossLow + (horizontal ? clip.height : clip.width)
    if (fixed < crossLow - inset || fixed > crossHigh + inset || end <= low || start >= high) return
    const first = Math.max(0, Math.floor((low - start) / period))
    const limit = Math.min(end, high)
    for (let offset = start + first * period; offset < limit; offset += period) {
      const from = Math.max(low, offset), to = Math.min(limit, offset + dash)
      if (to <= from) continue
      commands.push(horizontal
        ? { kind: 'line', x1: from, y1: fixed, x2: to, y2: fixed, color, width, pixelSnap: true, clip }
        : { kind: 'line', x1: fixed, y1: from, x2: fixed, y2: to, color, width, pixelSnap: true, clip })
    }
  }
  for (const pane of geometry.panes(viewport)) {
    const outline = sheetRangePaneOutline(geometry, range, viewport, pane)
    if (!outline) continue
    const { left, right, top, bottom } = outline
    if (outline.ownsTop) addEdge(left, right, top, true, pane.clip)
    if (outline.ownsBottom) addEdge(left, right, bottom, true, pane.clip)
    if (outline.ownsLeft) addEdge(top, bottom, left, false, pane.clip)
    if (outline.ownsRight) addEdge(top, bottom, right, false, pane.clip)
  }
  return commands
}

/** Fixed copy selection: 1.5px primary base and a 3px round white [0,8] overlay. Keep the complete path before pane clipping. */
export function sheetCopyOutlineCommands(geometry: SpreadsheetGeometry, range: GridRange, viewport: GridViewport,
  color: string, offset = 0): DrawCommand[] {
  const commands: DrawCommand[] = []
  const expanded = geometry.expandMergedRange(range)
  for (const pane of geometry.panes(viewport)) {
    const outline = sheetRangePaneOutline(geometry, expanded, viewport, pane)
    if (!outline) continue
    const rect = { x: outline.left, y: outline.top, width: outline.right - outline.left, height: outline.bottom - outline.top }
    commands.push({ kind: 'rect', ...rect, fill: 'rgba(178,178,178,0.10)', stroke: color, strokeWidth: 1.5, pixelSnap: true, clip: pane.clip },
      { kind: 'rect', ...rect, fill: 'transparent', stroke: '#ffffff', strokeWidth: 3, dash: [0, 8], dashOffset: -offset, lineCap: 'round', pixelSnap: true, clip: pane.clip })
  }
  return commands
}

export function fillPreviewRange(
  source: GridRange,
  target: { row: number; column: number },
): GridRange | undefined {
  const range = { startRow: source.startRow, endRow: source.endRow, startCol: source.startColumn, endCol: source.endColumn }
  const selection = sheetFillPointerTarget(range, target.row, target.column)
  if (!resolveSheetFillTarget(range, selection)) return undefined
  return { startRow: selection.startRow, endRow: selection.endRow, startColumn: selection.startCol, endColumn: selection.endCol }
}

export function resolveActiveSelectionIndex(length: number, activeRangeIndex?: number): number {
  return activeRangeIndex !== undefined && activeRangeIndex >= 0 && activeRangeIndex < length ? activeRangeIndex : length - 1
}

export function selectionFillHandleHitRect(
  geometry: SpreadsheetGeometry,
  ranges: readonly GridRange[],
  viewport: GridViewport,
): RenderRect | undefined {
  const input = ranges.at(-1), range = input && geometry.expandMergedRange(input)
  if (!range) return undefined
  const endpointIsFrozenRow = range.endRow < geometry.frozenRows
  const endpointIsFrozenColumn = range.endColumn < geometry.frozenColumns
  const pane = geometry.panes(viewport).find(candidate => candidate.clip.width > 0 && candidate.clip.height > 0
    && candidate.rows.some(row => (row < geometry.frozenRows) === endpointIsFrozenRow)
    && candidate.columns.some(column => (column < geometry.frozenColumns) === endpointIsFrozenColumn))
  if (!pane) return undefined
  const endpoint = geometry.cellRect(range.endRow, range.endColumn, viewport, false)
  const centerX = endpoint.x + endpoint.width, centerY = endpoint.y + endpoint.height
  const size = SHEET_SELECTION_HANDLE_HIT_SIZE, half = size / 2
  const { clip } = pane
  if (centerX < clip.x - half || centerX > clip.x + clip.width + half || centerY < clip.y - half || centerY > clip.y + clip.height + half) return undefined
  const x = Math.max(geometry.headerWidth, centerX - half), y = Math.max(geometry.headerHeight, centerY - half)
  const right = Math.min(clip.x + clip.width + half, centerX + half), bottom = Math.min(clip.y + clip.height + half, centerY + half)
  if (right <= x || bottom <= y) return undefined
  return { x, y, width: right - x, height: bottom - y }
}

export function hitSelectionFillHandle(
  geometry: SpreadsheetGeometry,
  ranges: readonly GridRange[],
  viewport: GridViewport,
  x: number,
  y: number,
): GridRange | undefined {
  const input = ranges.at(-1), range = input && geometry.expandMergedRange(input)
  const rect = selectionFillHandleHitRect(geometry, ranges, viewport)
  if (!range || !rect || x < rect.x || x >= rect.x + rect.width || y < rect.y || y >= rect.y + rect.height) return undefined
  return range
}

export function containsCell(ranges: readonly GridRange[], row: number, column: number): boolean {
  return ranges.some(range => row >= range.startRow && row <= range.endRow && column >= range.startColumn && column <= range.endColumn)
}

/** Returns disjoint rectangles, so whole-sheet selections remain constant sized. */
export function subtractRange(source: GridRange, cut: GridRange): GridRange[] {
  const top = Math.max(source.startRow, cut.startRow), bottom = Math.min(source.endRow, cut.endRow)
  const left = Math.max(source.startColumn, cut.startColumn), right = Math.min(source.endColumn, cut.endColumn)
  if (top > bottom || left > right) return [source]
  const pieces: GridRange[] = []
  // A geometric fragment no longer carries the source's whole-axis selection intent.
  if (source.startRow < top) pieces.push({ startRow: source.startRow, endRow: top - 1, startColumn: source.startColumn, endColumn: source.endColumn })
  if (bottom < source.endRow) pieces.push({ startRow: bottom + 1, endRow: source.endRow, startColumn: source.startColumn, endColumn: source.endColumn })
  if (source.startColumn < left) pieces.push({ startRow: top, endRow: bottom, startColumn: source.startColumn, endColumn: left - 1 })
  if (right < source.endColumn) pieces.push({ startRow: top, endRow: bottom, startColumn: right + 1, endColumn: source.endColumn })
  return pieces
}

export function addRange(ranges: readonly GridRange[], range: GridRange): GridRange[] {
  let additions = [range]
  for (const existing of ranges) additions = additions.flatMap(addition => subtractRange(addition, existing))
  return [...ranges, ...additions]
}

export function selectionCount(ranges: readonly GridRange[]): number {
  const disjoint = ranges.reduce<GridRange[]>((result, range) => addRange(result, range), [])
  return disjoint.reduce((total, range) => total + (range.endRow - range.startRow + 1) * (range.endColumn - range.startColumn + 1), 0)
}

export function selectionBounds(ranges: readonly GridRange[]): GridRange | undefined {
  if (!ranges.length) return undefined
  return ranges.reduce((bounds, range) => ({ startRow: Math.min(bounds.startRow, range.startRow), startColumn: Math.min(bounds.startColumn, range.startColumn), endRow: Math.max(bounds.endRow, range.endRow), endColumn: Math.max(bounds.endColumn, range.endColumn) }))
}
