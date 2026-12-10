import type { DrawCommand, RenderRect } from '../../../rendering/contracts'

// Geometry and defaults reviewed against Univer 1.6.3 / fbd23961232b6704a14c4ff91ab567f20d89023e,
// packages/engine-render/src/shape/scroll-bar.ts (Apache-2.0). Product code is independent
// of the reference runtime; DOM scroll offsets remain the editor's viewport authority.
export type DocumentScrollbarAxis = 'horizontal' | 'vertical'
export interface DocumentScrollbarConfig {
  enableHorizontal?: boolean
  enableVertical?: boolean
  hideTrackWhenUnscrollable?: boolean
  barSize?: number
  barBorder?: number
  thumbMargin?: number
  thumbLengthRatio?: number
  minThumbSizeH?: number
  minThumbSizeV?: number
  thumbBackgroundColor?: string
  thumbHoverBackgroundColor?: string
  thumbActiveBackgroundColor?: string
  trackBackgroundColor?: string
  trackBorderColor?: string
}
export interface DocumentScrollbarMetrics {
  width: number; height: number
  contentWidth: number; contentHeight: number
  scrollLeft: number; scrollTop: number
}
export interface DocumentScrollbarTrack {
  axis: DocumentScrollbarAxis
  track: RenderRect
  thumb?: RenderRect
  travel: number
  scrollLimit: number
}
export interface DocumentScrollbarGeometry {
  horizontal?: DocumentScrollbarTrack
  vertical?: DocumentScrollbarTrack
  corner?: RenderRect
}
export interface DocumentScrollbarTheme {
  track: string; border: string; thumb: string; hover: string; active: string
  tokens?: Readonly<Record<string, string>>
}
export interface DocumentScrollbarHit { axis: DocumentScrollbarAxis; kind: 'thumb' | 'track' }

const TRACK_SIZE = 10, TRACK_BORDER = 1, THUMB_MARGIN = 2, HOVER_MARGIN = 1, MIN_THUMB_SIZE = 17
const clamp = (value: number, limit: number) => Math.max(0, Math.min(value, limit))
function dimension(value: number | undefined, fallback: number): number {
  if (value === undefined) return fallback
  if (!Number.isFinite(value) || value < 0) throw new RangeError('Document scrollbar dimensions must be finite and nonnegative')
  return value
}

export function documentScrollbarGeometry(metrics: DocumentScrollbarMetrics, config: DocumentScrollbarConfig = {}, hover?: DocumentScrollbarAxis): DocumentScrollbarGeometry {
  if (!Object.values(metrics).every(Number.isFinite) || metrics.width <= 0 || metrics.height <= 0
    || metrics.contentWidth < 0 || metrics.contentHeight < 0) return {}
  const horizontal = config.enableHorizontal !== false, vertical = config.enableVertical !== false
  const size = dimension(config.barSize, TRACK_SIZE), border = dimension(config.barBorder, TRACK_BORDER)
  const ratio = dimension(config.thumbLengthRatio, 1), margin = dimension(config.thumbMargin, THUMB_MARGIN)
  const horizontalLength = Math.max(0, metrics.width - (vertical ? size : 0) - border)
  const verticalLength = Math.max(0, metrics.height - (horizontal ? size : 0) - border)
  const geometry: DocumentScrollbarGeometry = {}
  const append = (axis: DocumentScrollbarAxis, length: number, content: number, viewport: number,
    offset: number, minimum: number, initialSize: number) => {
    const scrollLimit = Math.max(0, content - viewport), overflow = scrollLimit > 0
    if (!length || config.hideTrackWhenUnscrollable && !overflow) return
    const track: RenderRect = axis === 'horizontal'
      ? { x: 0, y: Math.max(0, metrics.height - size), width: length, height: Math.max(0, size - border) }
      : { x: Math.max(0, metrics.width - size), y: 0, width: Math.max(0, size - border), height: length }
    const thumbSize = Math.min(length, Math.max(minimum, initialSize)), travel = Math.max(0, length - thumbSize)
    const inset = hover === axis ? HOVER_MARGIN : margin
    const position = scrollLimit ? clamp(offset, scrollLimit) / scrollLimit * travel : 0
    const thumb: RenderRect | undefined = !overflow ? undefined : axis === 'horizontal'
      ? { x: position, y: Math.max(0, metrics.height - size) + inset, width: thumbSize, height: Math.max(0, size - inset * 2) }
      : { x: Math.max(0, metrics.width - size) + inset, y: position, width: Math.max(0, size - inset * 2), height: thumbSize }
    geometry[axis] = { axis, track, thumb, travel, scrollLimit }
  }
  if (horizontal) append('horizontal', horizontalLength, metrics.contentWidth, metrics.width, metrics.scrollLeft,
    dimension(config.minThumbSizeH, MIN_THUMB_SIZE), metrics.contentWidth ? horizontalLength * Math.max(0, horizontalLength - border) / metrics.contentWidth * ratio : 0)
  if (vertical) append('vertical', verticalLength, metrics.contentHeight, metrics.height, metrics.scrollTop,
    dimension(config.minThumbSizeV, MIN_THUMB_SIZE), metrics.contentHeight ? verticalLength * verticalLength / metrics.contentHeight * ratio : 0)
  if (horizontal && vertical && (!config.hideTrackWhenUnscrollable || geometry.horizontal && geometry.vertical)) {
    geometry.corner = { x: Math.max(0, metrics.width - size), y: Math.max(0, metrics.height - size),
      width: Math.max(0, size - border), height: Math.max(0, size - border) }
  }
  return geometry
}

function contains(rect: RenderRect | undefined, point: { x: number; y: number }): boolean {
  return !!rect && rect.width > 0 && rect.height > 0 && point.x >= rect.x && point.y >= rect.y
    && point.x < rect.x + rect.width && point.y < rect.y + rect.height
}
export function documentScrollbarHit(geometry: DocumentScrollbarGeometry, point: { x: number; y: number }): DocumentScrollbarHit | undefined {
  for (const axis of ['horizontal', 'vertical'] as const) if (contains(geometry[axis]?.thumb, point)) return { axis, kind: 'thumb' }
  for (const axis of ['horizontal', 'vertical'] as const) if (contains(geometry[axis]?.track, point)) return { axis, kind: 'track' }
  return undefined
}
export function documentScrollbarContains(geometry: DocumentScrollbarGeometry, point: { x: number; y: number }): boolean {
  return !!documentScrollbarHit(geometry, point) || contains(geometry.corner, point)
}
/** Map a slider start position to the actual DOM scroll range, including a minimum-size thumb. */
export function documentScrollbarOffsetAt(track: DocumentScrollbarTrack, thumbStart: number): number {
  return track.travel > 0 && Number.isFinite(thumbStart) ? clamp(thumbStart, track.travel) / track.travel * track.scrollLimit : 0
}
export function documentScrollbarCommands(geometry: DocumentScrollbarGeometry, theme: DocumentScrollbarTheme,
  config: DocumentScrollbarConfig = {}, hover?: DocumentScrollbarAxis, active?: DocumentScrollbarAxis): DrawCommand[] {
  const commands: DrawCommand[] = [], border = dimension(config.barBorder, TRACK_BORDER)
  const color = (value: string) => theme.tokens?.[value] ?? value
  for (const axis of ['horizontal', 'vertical'] as const) {
    const bar = geometry[axis]
    if (!bar) continue
    commands.push({ kind: 'rect', ...bar.track, fill: color(config.trackBackgroundColor ?? theme.track),
      stroke: color(config.trackBorderColor ?? theme.border), strokeWidth: border })
    if (bar.thumb) commands.push({ kind: 'rect', ...bar.thumb,
      fill: color(active === axis ? config.thumbActiveBackgroundColor ?? theme.active
        : hover === axis ? config.thumbHoverBackgroundColor ?? theme.hover : config.thumbBackgroundColor ?? theme.thumb) })
  }
  if (geometry.corner) commands.push({ kind: 'rect', ...geometry.corner, fill: color(config.trackBackgroundColor ?? theme.track),
    stroke: color(config.trackBorderColor ?? theme.border), strokeWidth: border })
  return commands
}
