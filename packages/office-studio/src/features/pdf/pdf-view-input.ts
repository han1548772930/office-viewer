// Univer @univerjs-pro/pdfs-ui 1.5.2: Ml / Nl / Kl / Jl. Percent at the UI boundary.
export const PDF_ZOOM_PRESETS = [50, 80, 100, 130, 150, 200, 250] as const
export const PDF_MIN_VIEW_PERCENT = 35

export function pdfWheelPercent(current: number, event: Pick<WheelEvent, 'deltaY' | 'deltaX' | 'deltaMode'> & { wheelDelta?: number }) {
  let delta = Number.isFinite(event.deltaY) ? event.deltaY : 0
  if (!delta && event.deltaX === 0 && Number.isFinite(event.wheelDelta)) delta = -event.wheelDelta! / 3
  delta *= event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? 800 : 1
  return Math.min(400, Math.max(PDF_MIN_VIEW_PERCENT, (Number.isFinite(current) ? current : 100) * Math.exp(-delta * .008)))
}

export function pdfWheelPage(index: number, count: number, dx: number, dy: number, top: number, height: number, total: number) {
  if (index < 0 || !dy || Math.abs(dy) <= Math.abs(dx)) return
  if (dy < 0 && top <= 0 && index > 0) return index - 1
  if (dy > 0 && Math.ceil(top + height) >= Math.floor(total) && index < count - 1) return index + 1
}

export function pdfInputPageIndex(value: string | number | null, count: number) {
  if (value === null || String(value).trim() === '' || count < 1) return
  const n = Number(value)
  if (Number.isInteger(n)) return Math.min(count, Math.max(1, n)) - 1
}
