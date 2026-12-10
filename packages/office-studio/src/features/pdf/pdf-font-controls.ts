import { fontSizeOptions, ribbonFontOptions, type OfficeFontList } from '../../platform/ribbon/ribbon-fonts.ts'
import type { RibbonOption } from '../../platform/ribbon/ribbon-schema.ts'

/** Fixed Univer 1.6.3 FONT_SIZE_LIST, also used by pdfs-ui Iu.je. */
export const PDF_FONT_SIZE_PRESETS: readonly number[] = Object.freeze(fontSizeOptions.map(option => option.value as number))

/** Shared configurable catalog, retaining the existing PDF native font aliases. */
export function pdfFontFamilyOptions(current?: string | null, catalog?: OfficeFontList): RibbonOption[] {
  const fonts = catalog?.override ? catalog : { ...catalog, families: [
    ...['Helvetica', 'Times-Roman', 'Courier', 'SimSun', 'Noto Sans CJK SC'].map(value => ({ value })),
    ...(catalog?.families ?? []),
  ] }
  return ribbonFontOptions(current, fonts)
}

/** Visual signatures share the catalog while retaining their accepted script choices. */
export function pdfSignatureFontFamilyOptions(current?: string | null, catalog?: OfficeFontList): RibbonOption[] {
  return pdfFontFamilyOptions(current, catalog?.override ? catalog : { ...catalog, families: [
    { value: 'Georgia' }, { value: 'Segoe Script' }, ...(catalog?.families ?? []),
  ] })
}

/** Adjacent preset behavior from Iu.je; the last preset is the explicit upper fallback. */
export function stepPdfFontSize(current: number, delta: -1 | 1): number {
  if (!Number.isFinite(current) || current < 1 || current > 288 || delta !== -1 && delta !== 1) {
    throw new RangeError('Invalid PDF font-size step.')
  }
  if (delta === 1) return PDF_FONT_SIZE_PRESETS.find(size => size > current) ?? PDF_FONT_SIZE_PRESETS.at(-1)!
  for (let index = PDF_FONT_SIZE_PRESETS.length - 1; index >= 0; index--) {
    if (PDF_FONT_SIZE_PRESETS[index]! < current) return PDF_FONT_SIZE_PRESETS[index]!
  }
  return PDF_FONT_SIZE_PRESETS[0]!
}
