import { PdfObjectKind } from './pdf-kinds.ts'
import type { PdfAnnotationBounds } from './pdf-annotation-model.ts'
import { rotateContentBounds } from './pdf-content-object-model.ts'
import type { PdfPage } from './pdf-page-plan.ts'

export type PdfElementInsertionPreset = { readonly kind: 'text' | 'paragraph' | 'list' | 'divider' }
  | { readonly kind: 'table'; readonly rows: number; readonly columns: number }

const EMU_PER_POINT = 12_700
const point = (value: number) => Math.round(value * EMU_PER_POINT)
const clamp = (value: number, minimum: number, maximum: number) => Math.max(minimum, Math.min(value, maximum))

/** Fixed PDF 1.6.3 w_/T_/E_/D_/O_/k_: physical page points, with the
 * reference's rounding and one-EMU remainder on small page frames. */
export function pdfDefaultElementInsertionFrame(width: number, height: number, preset: PdfElementInsertionPreset): PdfAnnotationBounds {
  if (![width, height].every(value => Number.isFinite(value) && value > 0 && Number.isSafeInteger(point(value)))) {
    throw new RangeError('Invalid PDF insertion page size.')
  }
  if (preset.kind === PdfObjectKind.TABLE && (![preset.rows, preset.columns].every(value => Number.isSafeInteger(value) && value > 0))) {
    throw new RangeError('Invalid PDF insertion table size.')
  }
  const pageWidth = Math.max(1, point(width)), pageHeight = Math.max(1, point(height))
  const inset = (size: number) => Math.min(point(36), Math.max(0, Math.floor((size - 1) / 2)))
  const marginX = inset(pageWidth), marginY = inset(pageHeight)
  const availableWidth = Math.max(1, pageWidth - marginX * 2)
  let w: number, h: number, y: number
  if (preset.kind === PdfObjectKind.TABLE) {
    y = clamp(Math.round(pageHeight * .28), marginY, pageHeight - marginY - 1)
    w = Math.min(preset.columns * point(72), availableWidth)
    h = Math.min(preset.rows * point(27), Math.max(1, pageHeight - marginY - y))
  } else {
    const requestedWidth = preset.kind === PdfObjectKind.TEXT ? 132 : preset.kind === PdfObjectKind.LIST ? 270 : Infinity
    const requestedHeight = preset.kind === PdfObjectKind.TEXT ? 33 : preset.kind === PdfObjectKind.PARAGRAPH ? 54 : preset.kind === PdfObjectKind.LIST ? 135 : 9
    const position = preset.kind === PdfObjectKind.PARAGRAPH ? .32 : preset.kind === PdfObjectKind.DIVIDER ? .42 : .24
    w = Math.min(point(requestedWidth), availableWidth)
    h = Math.min(point(requestedHeight), Math.max(1, pageHeight - marginY * 2))
    y = clamp(Math.round(pageHeight * position), marginY, pageHeight - marginY - h)
  }
  const x = Math.round((pageWidth - w) / 2)
  return [x / EMU_PER_POINT, y / EMU_PER_POINT, (x + w) / EMU_PER_POINT, (y + h) / EMU_PER_POINT]
}

/** Resolve reference defaults in the project's accepted displayed-point API.
 * Explicit Facade coordinates are applied by the caller after these defaults. */
export function pdfDefaultElementInsertionPlacement(page: Pick<PdfPage, 'width' | 'height' | 'rotation'>, preset: PdfElementInsertionPreset) {
  const [left, top, right, bottom] = pdfDefaultElementInsertionFrame(page.width, page.height, preset)
  const bounds = rotateContentBounds([left / page.width, top / page.height, right / page.width, bottom / page.height], 0, page.rotation)
  const [width, height] = page.rotation % 180 === 0 ? [page.width, page.height] : [page.height, page.width]
  return { left: bounds[0] * width, top: bounds[1] * height, width: (bounds[2] - bounds[0]) * width, height: (bounds[3] - bounds[1]) * height }
}
