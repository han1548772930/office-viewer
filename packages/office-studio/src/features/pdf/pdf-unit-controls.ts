/** Fixed Univer core units: 12700 EMU/pt divided by 9525 EMU/CSS px. */
export const PDF_CSS_PIXELS_PER_POINT = 4 / 3

export function pdfPointsToCssPx(points: number): number {
  if (!Number.isFinite(points)) throw new RangeError('Invalid physical PDF distance.')
  return points * PDF_CSS_PIXELS_PER_POINT
}

export function pdfCssPxToPoints(pixels: number): number {
  if (!Number.isFinite(pixels)) throw new RangeError('Invalid PDF inspector distance.')
  return pixels / PDF_CSS_PIXELS_PER_POINT
}

/** A two-decimal inspector must not round an untouched high-precision author value on blur. */
export function pdfInspectorPointChange(current: number | null | undefined, value: unknown): number | null {
  if (value === null || value === undefined || value === '') return null
  if (typeof value !== 'number' || !Number.isFinite(value)) throw new RangeError('Invalid PDF inspector distance.')
  if (typeof current === 'number' && Number.isFinite(current)
    && Math.round(pdfPointsToCssPx(current) * 100) === Math.round(value * 100)) return current
  return pdfCssPxToPoints(value)
}
