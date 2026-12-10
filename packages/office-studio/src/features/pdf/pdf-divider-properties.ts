import { normalizePdfDividerStyle, pdfDividerStrokeColor, type PdfContentObjectInput } from './pdf-content-object-model.ts'

// Univer 1.6.3 pdfs-ui Cl/ql/Jl/Tl use CSS pixels in the inspector.
// The public PDF model continues to use physical PDF points.
export const PDF_DIVIDER_WIDTH_PRESETS = Object.freeze([.5, 1, 1.5, 2, 3])
const pointsPerCssPixel = 72 / 96
export const PDF_DIVIDER_DEFAULT_WIDTH = pointsPerCssPixel

export function pdfDividerWidthValue(width: number, enabled: boolean): string {
  if (!enabled) return 'none'
  const preset = PDF_DIVIDER_WIDTH_PRESETS.find(value => value * pointsPerCssPixel === width)
  return String(preset ?? width / pointsPerCssPixel)
}

export function pdfDividerWidthOptions(width: number): Array<{ value: string; label: string }> {
  const current = Number(pdfDividerWidthValue(width, true))
  const values = PDF_DIVIDER_WIDTH_PRESETS.includes(current) ? PDF_DIVIDER_WIDTH_PRESETS : [...PDF_DIVIDER_WIDTH_PRESETS, current]
  return [{ value: 'none', label: '—' }, ...values.map(value => ({ value: String(value), label: `${Number(value.toFixed(3))} px` }))]
}

/** Null stroke is content, so the existing object command records one history entry. */
export function pdfDividerWidthPatch(enabled: boolean, value: string): Partial<PdfContentObjectInput> {
  if (value === 'none') return { stroke: null }
  const lineWidth = Number(value) * pointsPerCssPixel
  if (!value.trim() || !Number.isFinite(lineWidth) || lineWidth <= 0 || lineWidth > 72) throw new RangeError('Invalid PDF divider width.')
  return { lineWidth, ...(!enabled ? { stroke: pdfDividerStrokeColor(), dividerStyle: normalizePdfDividerStyle() } : {}) }
}
