import { PdfObjectKind } from './pdf-kinds.ts'
import type { PdfAnnotationBounds } from './pdf-annotation-model.ts'
import { rotateContentBounds, type PdfContentObject, type PdfContentObjectInput } from './pdf-content-object-model.ts'
import type { PdfPage } from './pdf-page-plan.ts'

export type PdfImageCropHandle = 'move' | 'nw' | 'ne' | 'sw' | 'se'
export const PDF_IMAGE_CROP_RATIOS = Object.freeze(['1:1', '16:9', '9:16', '5:4', '4:5', '4:3', '3:4', '3:2', '2:3'] as const)
export const PDF_FULL_IMAGE: PdfAnnotationBounds = Object.freeze([0, 0, 1, 1] as const)

export interface PdfImageCropCommandParams {
  readonly unitId: string
  readonly pageId: string
  readonly objectId: string
  readonly assetId: string
  readonly crop: PdfAnnotationBounds | null
  readonly revision?: number
}

export function isValidPdfImageCrop(value: unknown): value is PdfAnnotationBounds {
  return Array.isArray(value) && value.length === 4 && value.every(edge => Number.isFinite(edge) && edge >= 0 && edge <= 1)
    && value[2] > value[0] && value[3] > value[1]
}

function checkedCrop(crop: PdfAnnotationBounds): PdfAnnotationBounds {
  if (!isValidPdfImageCrop(crop)) throw new RangeError('Invalid PDF image crop.')
  return crop
}

function validRatio(ratio: number): void {
  if (!Number.isFinite(ratio) || ratio <= 0) throw new RangeError('Invalid PDF image crop ratio.')
}

/** Ratio in normalized source coordinates, i.e. physical ratio divided by full frame aspect. */
export function fitPdfImageCropRatio(crop: PdfAnnotationBounds, ratio: number): PdfAnnotationBounds {
  validRatio(ratio)
  const [left, top, right, bottom] = checkedCrop(crop)
  const width = right - left, height = bottom - top
  if (width / height > ratio) {
    const inset = (width - height * ratio) / 2
    return checkedCrop([left + inset, top, right - inset, bottom])
  }
  const inset = Math.max(0, height - width / ratio) / 2
  return checkedCrop([left, top + inset, right, bottom - inset])
}

export function movePdfImageCrop(crop: PdfAnnotationBounds, handle: PdfImageCropHandle, dx: number, dy: number,
  ratio?: number): PdfAnnotationBounds {
  if (!['move', 'ne', 'nw', 'se', 'sw'].includes(handle)) throw new TypeError('Invalid PDF crop handle.')
  if (!Number.isFinite(dx) || !Number.isFinite(dy)) return crop
  const [left, top, right, bottom] = checkedCrop(crop)
  if (handle === 'move') {
    const x = Math.max(-left, Math.min(1 - right, dx)), y = Math.max(-top, Math.min(1 - bottom, dy))
    return [left + x, top + y, right + x, bottom + y]
  }
  const east = handle === 'ne' || handle === 'se', south = handle === 'se' || handle === 'sw'
  const anchorX = east ? left : right, anchorY = south ? top : bottom
  const roomX = east ? 1 - left : right, roomY = south ? 1 - top : bottom
  const limit = (value: number, available: number) => Math.min(available, Math.max(.01, value))
  let width = right - left + (east ? dx : -dx), height = bottom - top + (south ? dy : -dy)
  if (ratio === undefined) {
    width = limit(width, roomX)
    height = limit(height, roomY)
  } else {
    validRatio(ratio)
    if (Math.abs(dx) < Math.abs(dy) * ratio) width = height * ratio
    width = limit(width, Math.min(roomX, roomY * ratio))
    height = Math.min(roomY, width / ratio)
  }
  return checkedCrop([east ? left : Math.max(0, anchorX - width), south ? top : Math.max(0, anchorY - height),
    east ? Math.min(1, anchorX + width) : right, south ? Math.min(1, anchorY + height) : bottom])
}

/** Recover the uncropped size in authoring points, independent of the current page rotation. */
function sourceFrame(page: PdfPage, object: PdfContentObject) {
  if (object.kind !== PdfObjectKind.IMAGE || !object.image) throw new TypeError('Expected a PDF image.')
  const [x, y, r, b] = rotateContentBounds(object.bounds, page.rotation, object.basisRotation)
  const [left, top, right, bottom] = object.image.crop
  const [pw, ph] = object.basisRotation % 180 ? [page.height, page.width] : [page.width, page.height]
  return { pw, ph, cx: (x + r) / 2, cy: (y + b) / 2,
    width: (r - x) * pw / (right - left), height: (b - y) * ph / (bottom - top) }
}

export function pdfImageFrameAspect(page: PdfPage, object: PdfContentObject): number {
  const { width, height } = sourceFrame(page, object)
  return width / height
}

/** Keep the underlying pixels fixed. Translate the centre in rotated local axes before projecting back to the page. */
export function pdfImageCropPatch(page: PdfPage, object: PdfContentObject, value: PdfAnnotationBounds | null): Partial<PdfContentObjectInput> | null {
  const crop = value === null ? PDF_FULL_IMAGE : value
  if (!isValidPdfImageCrop(crop)) throw new RangeError('Invalid PDF image crop.')
  const image = object.image
  if (!image || object.kind !== PdfObjectKind.IMAGE) throw new TypeError('Expected a PDF image.')
  const old = image.crop
  if (crop.every((edge, i) => edge === old[i])) return null
  const frame = sourceFrame(page, object)
  const dx = ((crop[0] - old[0]) + (crop[2] - old[2])) * frame.width / 2 * (object.flipX ? -1 : 1)
  const dy = ((crop[1] - old[1]) + (crop[3] - old[3])) * frame.height / 2 * (object.flipY ? -1 : 1)
  const angle = object.angle * Math.PI / 180
  const cx = frame.cx + (dx * Math.cos(angle) - dy * Math.sin(angle)) / frame.pw
  const cy = frame.cy + (dx * Math.sin(angle) + dy * Math.cos(angle)) / frame.ph
  const w = (crop[2] - crop[0]) * frame.width / (2 * frame.pw)
  const h = (crop[3] - crop[1]) * frame.height / (2 * frame.ph)
  return { bounds: rotateContentBounds([cx - w, cy - h, cx + w, cy + h], object.basisRotation, page.rotation), image: { ...image, crop } }
}
