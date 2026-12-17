import type { DrawCommand, RenderRect } from '../contracts.ts'
import { type GridViewport, type SpreadsheetGeometry } from './layout.ts'
import { SheetAxes, type SheetAxis, type SheetAxisInterval } from '../../domain/sheet-axis-structure.ts'

export interface SheetHeaderDragPreview {
  axis: SheetAxis
  source: SheetAxisInterval
  destination?: number
  allowed: boolean
}
export interface SheetHeaderDragColors { source: string; target: string; invalid: string; preview: string }

/** Header hit coordinates ignore merges and use the same frozen axis transform as the grid. */
export function sheetHeaderAxisIndexAt(geometry: SpreadsheetGeometry, viewport: GridViewport, axis: SheetAxis, coordinate: number): number | undefined {
  if (!Number.isFinite(coordinate) || !Number.isFinite(viewport.zoom) || viewport.zoom <= 0) return undefined
  const index = axis === SheetAxes.Row ? geometry.rows : geometry.columns
  const frozen = axis === SheetAxes.Row ? geometry.frozenRows : geometry.frozenColumns
  const header = axis === SheetAxes.Row ? geometry.headerHeight : geometry.headerWidth
  const scroll = axis === SheetAxes.Row ? viewport.scrollTop : viewport.scrollLeft
  const limit = axis === SheetAxes.Row ? viewport.height : viewport.width
  if (limit <= header) return undefined
  const origin = axis === SheetAxes.Row ? geometry.sheetOriginY : geometry.sheetOriginX
  const pixel = Math.max(header, Math.min(limit - 1, coordinate))
  const offset = origin + (pixel - header + (pixel >= header + (index.offset(frozen) - origin) * viewport.zoom ? scroll : 0)) / viewport.zoom
  const total = index.offset(index.count)
  if (!index.count || total <= 0 || offset < 0) return undefined
  if (offset >= total) return index.nextVisible(index.count - 1, -1)
  const located = index.locate(offset)
  return index.size(located) > 0 ? located : undefined
}

/** Preview commands are CSS coordinates appended after the header scene, on both rendering backends. */
export function sheetHeaderDragCommands(geometry: SpreadsheetGeometry, viewport: GridViewport, preview: SheetHeaderDragPreview | undefined,
  colors: SheetHeaderDragColors): DrawCommand[] {
  if (!preview || viewport.width <= geometry.headerWidth || viewport.height <= geometry.headerHeight) return []
  const { axis, source, destination } = preview, index = axis === SheetAxes.Row ? geometry.rows : geometry.columns
  const frozen = axis === SheetAxes.Row ? geometry.frozenRows : geometry.frozenColumns
  const header = axis === SheetAxes.Row ? geometry.headerHeight : geometry.headerWidth
  const scroll = axis === SheetAxes.Row ? viewport.scrollTop : viewport.scrollLeft
  const extent = axis === SheetAxes.Row ? viewport.height : viewport.width
  const origin = axis === SheetAxes.Row ? geometry.sheetOriginY : geometry.sheetOriginX
  const first = axis === SheetAxes.Row ? geometry.frozenFirstRow : geometry.frozenFirstColumn
  const base = header - origin * viewport.zoom
  const frozenEnd = Math.min(extent, base + index.offset(frozen) * viewport.zoom)
  const commands: DrawCommand[] = []
  const band = (first: number, last: number, origin: number, low: number, high: number) => {
    if (first > last || high <= low) return
    const start = origin + index.offset(first) * viewport.zoom, end = origin + index.offset(last + 1) * viewport.zoom
    const clip: RenderRect = axis === SheetAxes.Row ? { x: 0, y: low, width: viewport.width, height: high - low }
      : { x: low, y: 0, width: high - low, height: viewport.height }
    commands.push(axis === SheetAxes.Row ? { kind: 'rect', x: 0, y: start, width: viewport.width, height: end - start, fill: colors.source, clip }
      : { kind: 'rect', x: start, y: 0, width: end - start, height: viewport.height, fill: colors.source, clip })
  }
  band(Math.max(source.start, first), Math.min(source.end, frozen - 1), base, header, frozenEnd)
  band(Math.max(source.start, frozen), source.end, base - scroll, frozenEnd, extent)
  if (destination === undefined) return commands
  const fixed = frozen > 0 && destination <= frozen, start = base + index.offset(destination) * viewport.zoom - (fixed ? 0 : scroll)
  const low = fixed ? header : frozenEnd, high = fixed ? frozenEnd : extent
  if (start < low - 2 || start > high + 2 || high <= low) return commands
  const clip: RenderRect = axis === SheetAxes.Row ? { x: 0, y: low, width: viewport.width, height: high - low }
    : { x: low, y: 0, width: high - low, height: viewport.height }
  const size = (index.offset(source.end + 1) - index.offset(source.start)) * viewport.zoom
  commands.push(axis === SheetAxes.Row
    ? { kind: 'rect', x: 0, y: start, width: viewport.width, height: size, fill: colors.preview, clip }
    : { kind: 'rect', x: start, y: 0, width: size, height: viewport.height, fill: colors.preview, clip })
  // A drop on the shared freeze edge is a single guide, not half a stroke
  // owned by the frozen pane. The shaded preview stays clipped to its pane.
  const guideClip = fixed && destination === frozen && start === frozenEnd && start < extent ? undefined : clip
  const guide = { kind: 'line' as const, color: preview.allowed ? colors.target : colors.invalid, width: 4, pixelSnap: true, clip: guideClip }
  commands.push(axis === SheetAxes.Row ? { ...guide, x1: 0, y1: start, x2: viewport.width, y2: start }
    : { ...guide, x1: start, y1: 0, x2: start, y2: viewport.height })
  return commands
}
