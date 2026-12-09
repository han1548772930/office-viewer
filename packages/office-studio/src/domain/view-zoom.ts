export const MIN_ZOOM_RATIO = 0.1
export const MAX_ZOOM_RATIO = 4

export function normalizeViewZoomRatio(value: unknown, fallback = 1): number {
  const ratio = typeof value === 'number' && Number.isFinite(value) ? value : fallback
  return Math.min(MAX_ZOOM_RATIO, Math.max(MIN_ZOOM_RATIO, ratio))
}

/** Interpret pixel/line/page wheel events in percentage-point increments. */
export function viewWheelZoomRatio(current: number, event: Pick<WheelEvent, 'deltaMode' | 'deltaX' | 'deltaY'> & { wheelDelta?: number }): number {
  const ratio = normalizeViewZoomRatio(current)
  const x = Number.isFinite(event.deltaX) ? event.deltaX : 0
  const y = Number.isFinite(event.deltaY) ? event.deltaY : 0
  const wheelDelta = typeof event.wheelDelta === 'number' && Number.isFinite(event.wheelDelta) ? -event.wheelDelta / 3 : 0
  const delta = (Math.abs(y) >= Math.abs(x) ? y : x) || wheelDelta
  if (!delta) return ratio
  const pixels = delta * (event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? 800 : 1)
  const maxStep = ratio < 1 ? 0.07 : 0.14
  const step = Math.max(-maxStep, Math.min(maxStep, -pixels * 0.008))
  return normalizeViewZoomRatio(Math.round((ratio + step) * 100) / 100)
}
