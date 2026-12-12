import type { PdfAnnotationBounds } from './pdf-annotation-model.ts'
import { isValidPdfImageCrop } from './pdf-image-crop.ts'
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

export interface PdfImageCropPoints {
  readonly left: number
  readonly top: number
  readonly right: number
  readonly bottom: number
}

export interface PdfImagePlacement {
  readonly id?: string
  readonly index?: number
  readonly left?: number
  readonly top?: number
  readonly width?: number
  readonly height?: number
  readonly rotation?: number
  readonly flipX?: boolean
  readonly flipY?: boolean
  readonly crop?: PdfImageCropPoints | PdfAnnotationBounds
}

export function pdfImageCropFractions(crop: PdfImageCropPoints | PdfAnnotationBounds, width: number, height: number): PdfAnnotationBounds {
  if (!crop || typeof crop !== 'object') throw new RangeError('Invalid PDF image crop.')
  if ('left' in crop && (![crop.left, crop.top, crop.right, crop.bottom, width, height].every(Number.isFinite) || width <= 0 || height <= 0)) {
    throw new RangeError('Invalid PDF image crop points or frame.')
  }
  const edges = 'left' in crop ? [crop.left / width, crop.top / height, crop.right / width, crop.bottom / height] : crop
  if (!isValidPdfImageCrop(edges)) throw new RangeError('PDF image crop must fit within the image frame.')
  return Object.freeze([...edges] as const)
}

export function pdfImagePlacementBounds(page: PdfPage, options: PdfImagePlacement, bounds?: PdfAnnotationBounds): PdfAnnotationBounds | undefined {
  if ([options.flipX, options.flipY].some(value => value !== undefined && typeof value !== 'boolean')) throw new TypeError('Invalid PDF image reflection.')
  if (options.rotation !== undefined && !Number.isFinite(options.rotation)) throw new RangeError('Invalid PDF image rotation.')
  if ([options.left, options.top, options.width, options.height].every(value => value === undefined)) return bounds
  if (bounds !== undefined) throw new TypeError('Cannot combine point placement and normalized PDF image bounds.')
  const { left = 0, top = 0, width = 288, height = 162 } = options
  if (![left, top, width, height].every(Number.isFinite) || width <= 0 || height <= 0) throw new RangeError('Invalid PDF image frame.')
  const [pw, ph] = page.rotation % 180 === 0 ? [page.width, page.height] : [page.height, page.width]
  return [left / pw, top / ph, (left + width) / pw, (top + height) / ph]
}
