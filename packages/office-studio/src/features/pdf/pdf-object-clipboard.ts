import type { PdfAnnotationBounds } from './pdf-annotation-model.ts'
import { MAX_PDF_IMAGE_BYTES, normalizeContentObject, type PdfContentObjectInput } from './pdf-content-object-model.ts'

export interface PdfObjectClipboardData {
  readonly object: Readonly<PdfContentObjectInput>
  readonly image?: Blob
}

export function normalizePdfObjectClipboard(data: PdfObjectClipboardData): PdfObjectClipboardData {
  const object = normalizeContentObject(data?.object)
  const image = data.image
  if (object.kind === 'image') {
    if (!(image instanceof Blob) || image.size === 0 || image.size > MAX_PDF_IMAGE_BYTES) {
      throw new TypeError('PDF clipboard image data is missing or exceeds the image budget.')
    }
    return Object.freeze({ object, image })
  }
  if (image !== undefined) throw new TypeError('Only a PDF image can contain clipboard image data.')
  return Object.freeze({ object })
}

export function pdfClipboardObjectBounds(bounds: PdfAnnotationBounds, x: number, y: number): PdfAnnotationBounds {
  const width = bounds[2] - bounds[0], height = bounds[3] - bounds[1]
  const left = Math.max(0, Math.min(1 - width, x - width / 2))
  const top = Math.max(0, Math.min(1 - height, y - height / 2))
  return [left, top, left + width, top + height]
}

export function pdfClipboardObjectText(object: Readonly<PdfContentObjectInput>): string {
  const body = object.body
  if (body?.kind === 'paragraph') return body.blocks.map(block => block.text).join('\n')
  if (body?.kind === 'list') return body.items.map(block => block.text).join('\n')
  if (body?.kind === 'table') {
    const rows: string[] = []
    for (let row = 0; row < body.rowCount; row++) {
      const cells = body.cells.slice(row * body.columnCount, (row + 1) * body.columnCount)
      rows.push(cells.map(cell => cell.text).join('\t'))
    }
    return rows.join('\n')
  }
  return object.text || ''
}
