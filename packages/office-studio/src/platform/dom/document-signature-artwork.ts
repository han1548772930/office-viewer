import { validateDocumentSignatureArtwork, type DocumentSignatureArtwork } from '../../features/document/services/document-signature-artwork'
import type { DocumentImage } from '../../features/document/model/document-model'

export const DOCUMENT_SIGNATURE_WIDTH = 600
export const DOCUMENT_SIGNATURE_HEIGHT = 180

/** A bounded Canvas input surface. Signed form artwork is saved as a real PNG
 * asset so text/font choices retain their appearance when reopened in Office. */
export function paintDocumentSignatureArtwork(canvas: HTMLCanvasElement, artwork: DocumentSignatureArtwork): void {
  validateDocumentSignatureArtwork(artwork)
  canvas.width = DOCUMENT_SIGNATURE_WIDTH * 2; canvas.height = DOCUMENT_SIGNATURE_HEIGHT * 2
  const context = canvas.getContext('2d')
  if (!context) throw new Error('无法创建签名画布。')
  context.scale(2, 2)
  if (artwork.kind === 'type') {
    const font = artwork.font.replaceAll('\\', '\\\\').replaceAll('"', '\\"')
    context.font = `${artwork.italic ? 'italic ' : ''}${artwork.bold ? 'bold ' : ''}72px "${font}"`
    const measured = context.measureText(artwork.text), size = Math.min(72, 72 * 560 / Math.max(measured.width, 1))
    context.font = `${artwork.italic ? 'italic ' : ''}${artwork.bold ? 'bold ' : ''}${size}px "${font}"`
    context.fillStyle = artwork.color; context.textAlign = 'center'; context.textBaseline = 'middle'
    context.fillText(artwork.text, DOCUMENT_SIGNATURE_WIDTH / 2, DOCUMENT_SIGNATURE_HEIGHT / 2)
  } else for (const stroke of artwork.strokes) {
    context.strokeStyle = stroke.color; context.fillStyle = stroke.color; context.lineWidth = stroke.width
    context.lineCap = 'round'; context.lineJoin = 'round'; context.beginPath()
    const first = stroke.points[0]!
    if (stroke.points.length === 1) {
      context.arc(first.x * DOCUMENT_SIGNATURE_WIDTH, first.y * DOCUMENT_SIGNATURE_HEIGHT, stroke.width / 2, 0, Math.PI * 2); context.fill()
    } else {
      context.moveTo(first.x * DOCUMENT_SIGNATURE_WIDTH, first.y * DOCUMENT_SIGNATURE_HEIGHT)
      for (const point of stroke.points.slice(1)) context.lineTo(point.x * DOCUMENT_SIGNATURE_WIDTH, point.y * DOCUMENT_SIGNATURE_HEIGHT)
      context.stroke()
    }
  }
}

export function documentSignatureArtworkImage(artwork: DocumentSignatureArtwork): DocumentImage {
  const canvas = document.createElement('canvas')
  try {
    paintDocumentSignatureArtwork(canvas, artwork)
    return { src: canvas.toDataURL('image/png'), alt: artwork.kind === 'type' ? artwork.text : '手写签名', width: 300, height: 90,
      intrinsicWidth: canvas.width, intrinsicHeight: canvas.height, mimeType: 'image/png', wrappingStyle: 'inline', keepAspectRatio: true }
  } finally { canvas.width = 0; canvas.height = 0 }
}
