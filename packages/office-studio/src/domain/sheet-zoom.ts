export const SHEET_ZOOM_COMMANDS = {
  change: 'sheet.command.change-zoom-ratio', set: 'sheet.command.set-zoom-ratio',
  fromToolbar: 'sheet.command.set-zoom-ratio-from-toolbar', operation: 'sheet.operation.set-zoom-ratio',
} as const

export const SHEET_MIN_ZOOM_RATIO = 0.1
export const SHEET_MAX_ZOOM_RATIO = 4

export function normalizeSheetZoomRatio(value: unknown, fallback = 1): number {
  const ratio = typeof value === 'number' && Number.isFinite(value) ? value : fallback
  return Math.min(SHEET_MAX_ZOOM_RATIO, Math.max(SHEET_MIN_ZOOM_RATIO, ratio))
}

export function sheetZoomPercent(ratio: number): number { return Math.round(ratio * 100_000_000) / 1_000_000 }

/** Interpret pixel/line/page wheel events in percentage-point increments. */
export function sheetWheelZoomRatio(current: number, event: Pick<WheelEvent, 'deltaMode' | 'deltaX' | 'deltaY'> & { wheelDelta?: number }): number {
  const ratio = normalizeSheetZoomRatio(current)
  const x = Number.isFinite(event.deltaX) ? event.deltaX : 0
  const y = Number.isFinite(event.deltaY) ? event.deltaY : 0
  const wheelDelta = typeof event.wheelDelta === 'number' && Number.isFinite(event.wheelDelta) ? -event.wheelDelta / 3 : 0
  const delta = (Math.abs(y) >= Math.abs(x) ? y : x) || wheelDelta
  if (!delta) return ratio
  const pixels = delta * (event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? 800 : 1)
  const maxStep = ratio < 1 ? 0.07 : 0.14
  const step = Math.max(-maxStep, Math.min(maxStep, -pixels * 0.008))
  return normalizeSheetZoomRatio(Math.round((ratio + step) * 100) / 100)
}
