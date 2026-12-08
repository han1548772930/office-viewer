import { DOCUMENT_SIGNATURE_HEIGHT, DOCUMENT_SIGNATURE_WIDTH, paintDocumentSignatureArtwork } from '../../platform/dom/document-signature-artwork.ts'
import type { DocumentSignatureArtwork } from '../../features/document/services/document-signature-artwork.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { PdfAnnotationBounds, PdfPoint } from '../../features/pdf/pdf-annotation-model.ts'
import type { PdfVisualSignatureMethod } from '../../features/pdf/pdf-content-object-model.ts'

export const PDF_SIGNATURE_PREVIEW_WIDTH = DOCUMENT_SIGNATURE_WIDTH * 2
export const PDF_SIGNATURE_PREVIEW_HEIGHT = DOCUMENT_SIGNATURE_HEIGHT * 2

export interface PdfSignatureImage {
  readonly method: PdfVisualSignatureMethod
  readonly file: Blob
  readonly width: number
  readonly height: number
}

export async function encodePdfSignatureArtwork(owner: Document, artwork: DocumentSignatureArtwork, signal: AbortSignal): Promise<PdfSignatureImage> {
  signal.throwIfAborted()
  const canvas = owner.createElement('canvas')
  try {
    paintDocumentSignatureArtwork(canvas, artwork)
    const file = await new Promise<Blob | null>(resolve => canvas.toBlob(resolve, 'image/png'))
    signal.throwIfAborted()
    if (!file?.size) throw new Error('无法生成签名图片。')
    return { method: artwork.kind === 'draw' ? 'drawn' : 'typed', file, width: canvas.width, height: canvas.height }
  } finally { canvas.width = 0; canvas.height = 0 }
}

export function pdfSignatureBounds([x, y]: PdfPoint, image: Pick<PdfSignatureImage, 'width' | 'height'>, page: PdfPage): PdfAnnotationBounds {
  const turned = page.rotation % 180 !== 0
  const pageWidth = turned ? page.height : page.width, pageHeight = turned ? page.width : page.height
  if (![image.width, image.height, pageWidth, pageHeight].every(value => Number.isFinite(value) && value > 0)) {
    throw new RangeError('签名或 PDF 页面尺寸无效。')
  }
  const scale = Math.min(180 / image.width, 72 / image.height, .95 * pageWidth / image.width, .95 * pageHeight / image.height)
  const width = image.width * scale / pageWidth, height = image.height * scale / pageHeight
  const left = Math.max(0, Math.min(1 - width, x - width / 2)), top = Math.max(0, Math.min(1 - height, y - height / 2))
  return [left, top, Math.min(1, left + width), Math.min(1, top + height)]
}
