import type { PdfParagraphLineHeightMode, PdfParagraphStyle } from './pdf-structured-content.ts'
import { PDF_CSS_PIXELS_PER_POINT, pdfInspectorPointChange, pdfPointsToCssPx } from './pdf-unit-controls.ts'

/** Fixed 1.6.3 inspector uses CSS pixels; the project's durable layout uses physical PDF points. */
export const PDF_PARAGRAPH_CSS_PIXELS_PER_POINT = PDF_CSS_PIXELS_PER_POINT
export const PDF_PARAGRAPH_MAX_POINTS = 14_400
export const PDF_PARAGRAPH_DEFAULT_LINE_MULTIPLE = 1.2

export const PDF_PARAGRAPH_DISTANCE_FIELDS = [
  { key: 'indent', label: '左缩进' },
  { key: 'firstLineIndent', label: '首行缩进' },
  { key: 'rightIndent', label: '右缩进' },
  { key: 'spacingBefore', label: '段前间距' },
  { key: 'spacingAfter', label: '段后间距' },
] as const
export type PdfParagraphDistanceField = typeof PDF_PARAGRAPH_DISTANCE_FIELDS[number]['key']

export function pdfParagraphLineHeightMode(style?: PdfParagraphStyle): PdfParagraphLineHeightMode {
  return style?.lineHeightMode ?? (style?.lineHeight === undefined ? 'multiple' : 'exact')
}

export function pdfParagraphDistanceCssPx(value: number | undefined): number | undefined {
  return value === undefined ? undefined : pdfPointsToCssPx(value)
}

export function pdfParagraphDistancePatch(field: PdfParagraphDistanceField, value: unknown, current?: number): Partial<PdfParagraphStyle> {
  if (value === null || value === undefined || value === '') return { [field]: undefined }
  const points = typeof value === 'number' ? pdfInspectorPointChange(current, value) ?? NaN : NaN
  if (!Number.isFinite(points) || Math.abs(points) > PDF_PARAGRAPH_MAX_POINTS) throw new RangeError('Invalid PDF paragraph distance.')
  return { [field]: points }
}

export function pdfParagraphLineHeightPatch(style: PdfParagraphStyle | undefined, value: unknown): Partial<PdfParagraphStyle> {
  if (value === null || value === undefined || value === '') return { lineHeight: undefined, lineHeightMode: undefined }
  const mode = pdfParagraphLineHeightMode(style)
  if (typeof value !== 'number' || !Number.isFinite(value)
    || (mode === 'multiple' ? value < .5 || value > 4 : value < .001 || value > PDF_PARAGRAPH_MAX_POINTS)) {
    throw new RangeError('Invalid PDF paragraph line height.')
  }
  return { lineHeight: value, lineHeightMode: mode }
}

/** Converts the compatibility rule using the record's initial nominal font, without changing other fields. */
export function changePdfParagraphLineHeightMode(style: PdfParagraphStyle | undefined,
  mode: PdfParagraphLineHeightMode, fontSize: number): Partial<PdfParagraphStyle> {
  if (!['multiple', 'exact'].includes(mode) || !Number.isFinite(fontSize) || fontSize < 1 || fontSize > 288) {
    throw new RangeError('Invalid PDF paragraph line-height mode.')
  }
  const previousMode = pdfParagraphLineHeightMode(style)
  if (previousMode === mode) return {}
  const previous = style?.lineHeight ?? (previousMode === 'multiple'
    ? PDF_PARAGRAPH_DEFAULT_LINE_MULTIPLE : fontSize * PDF_PARAGRAPH_DEFAULT_LINE_MULTIPLE)
  const value = mode === 'multiple' ? previous / fontSize : previous * fontSize
  return pdfParagraphLineHeightPatch({ lineHeightMode: mode }, value)
}
