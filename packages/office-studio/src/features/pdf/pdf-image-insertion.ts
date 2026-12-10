import type { PdfAnnotationBounds } from './pdf-annotation-model.ts'
import type { PdfPage } from './pdf-page-plan.ts'

export const PDF_IMAGE_MAX_PAGE_RATIO = .6
const POINTS_PER_CSS_PIXEL = .75

export function pdfImageInsertionRatio(value = PDF_IMAGE_MAX_PAGE_RATIO): number {
  if (typeof value !== 'number' || !Number.isFinite(value) || value <= 0 || value > PDF_IMAGE_MAX_PAGE_RATIO) {
    throw new RangeError('PDF image maxPageRatio must be positive, finite and no greater than 0.6.')
  }
  return value
}

/** Univer PDF 1.6.3 pdfs-ui Ls/Kc: intrinsic CSS pixels become physical
 * points, then fit without enlargement at the center of the visible page.
 * The result preserves addImage's relative displayed-page coordinate API. */
export function pdfDefaultImageInsertionBounds(page: Pick<PdfPage, 'width' | 'height' | 'rotation'>,
  image: Readonly<{ width: number; height: number }>, maxPageRatio = PDF_IMAGE_MAX_PAGE_RATIO): PdfAnnotationBounds {
  const ratio = pdfImageInsertionRatio(maxPageRatio)
  if (![page.width, page.height, image.width, image.height].every(value => typeof value === 'number' && Number.isFinite(value) && value > 0)
    || ![0, 90, 180, 270].includes(page.rotation)) throw new RangeError('Invalid PDF image or page dimensions.')
  const [pageWidth, pageHeight] = page.rotation % 180 === 0 ? [page.width, page.height] : [page.height, page.width]
  const imageWidth = image.width * POINTS_PER_CSS_PIXEL, imageHeight = image.height * POINTS_PER_CSS_PIXEL
  const scale = Math.min(1, pageWidth * ratio / imageWidth, pageHeight * ratio / imageHeight)
  const width = imageWidth * scale / pageWidth, height = imageHeight * scale / pageHeight
  return Object.freeze([(1 - width) / 2, (1 - height) / 2, (1 + width) / 2, (1 + height) / 2])
}
