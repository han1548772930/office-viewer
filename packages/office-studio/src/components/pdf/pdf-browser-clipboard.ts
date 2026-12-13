import { MAX_PDF_CONTENT_TEXT, MAX_PDF_IMAGE_BYTES } from '../../features/pdf/pdf-content-object-model.ts'
import { PDF_IMAGE_MIME_TYPES } from '../../features/pdf/pdf-image-bytes.ts'
import { normalizePdfObjectClipboard, pdfClipboardObjectText, type PdfObjectClipboardData } from '../../features/pdf/pdf-object-clipboard.ts'

export interface PdfBrowserClipboardContent {
  readonly text: string
  readonly html: string
  readonly image?: Blob
}

const objectAttribute = /\bdata-office-pdf-object="([^"]*)"/i
const imageAttribute = /\bdata-office-pdf-image="([\w+/=]+)"/i
const maxImageEncoding = Math.ceil(MAX_PDF_IMAGE_BYTES / 3) * 4
const maxObjectEncoding = MAX_PDF_CONTENT_TEXT * 12
const imageMime = (value: string) => PDF_IMAGE_MIME_TYPES.some(mime => mime === value)

function imageBase64(image: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader()
    reader.onload = () => resolve(String(reader.result).split(',', 2)[1] ?? '')
    reader.onerror = () => reject(reader.error)
    reader.readAsDataURL(image)
  })
}

export function pdfClipboardMarker(html: string): string | undefined {
  return /\bdata-office-pdf-session="([0-9a-f-]+)"/i.exec(html)?.[1]
}

export async function pdfClipboardHtml(data: PdfObjectClipboardData, marker?: string): Promise<string> {
  const { object, image } = normalizePdfObjectClipboard(data)
  const metadata = encodeURIComponent(JSON.stringify({ version: 1, object }))
  const binary = image ? ` data-office-pdf-image="${await imageBase64(image)}"` : ''
  const plain = pdfClipboardObjectText(object).replace(/[&<>]/g, character => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[character]!)
  const session = marker && /^[0-9a-f-]+$/i.test(marker) ? ` data-office-pdf-session="${marker}"` : ''
  return `<div${session} data-office-pdf-object="${metadata}"${binary}>${plain || '&#8203;'}</div>`
}

export function pdfObjectFromClipboardHtml(html: string): PdfObjectClipboardData | undefined {
  if (html.length > maxObjectEncoding + maxImageEncoding + MAX_PDF_CONTENT_TEXT * 5) return
  const metadata = objectAttribute.exec(html)?.[1]
  if (metadata === undefined) return
  if (metadata.length > maxObjectEncoding) throw new RangeError('PDF clipboard object exceeds its text budget.')
  const decoded = JSON.parse(decodeURIComponent(metadata))
  if (decoded?.version !== 1) throw new TypeError('Unsupported PDF clipboard format.')
  const encodedImage = imageAttribute.exec(html)?.[1]
  if (encodedImage && encodedImage.length > maxImageEncoding) throw new RangeError('PDF clipboard image exceeds its byte budget.')
  const image = encodedImage ? new Blob([Uint8Array.from(atob(encodedImage), character => character.charCodeAt(0))]) : undefined
  return normalizePdfObjectClipboard({ object: decoded.object, image })
}

export async function writePdfObjectClipboard(clipboard: Clipboard, data: Promise<PdfObjectClipboardData | readonly PdfObjectClipboardData[]>, plain: string, current: () => boolean, marker?: string): Promise<void> {
  // The browser may reject write immediately or request representations later.
  // Do not release either representation before asynchronous image encoding and
  // the final ownership/permission check have completed.
  const ready = data.then(payload => {
    if ('object' in payload) return pdfClipboardHtml(payload, marker)
    if (payload.length === 1) return pdfClipboardHtml(payload[0]!, marker)
    // Never expose a misleading single-object fragment for a group. Its resources
    // stay in the authorized session; external applications get the plain text.
    if (!marker || !/^[0-9a-f-]+$/i.test(marker)) throw new TypeError('Invalid PDF clipboard session.')
    const escaped = plain.replace(/[&<>]/g, key => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[key]!)
    return `<div data-office-pdf-session="${marker}">${escaped || '&#8203;'}</div>`
  }).then(html => {
    if (!current()) throw new DOMException('PDF clipboard selection changed.', 'AbortError')
    return html
  })
  const bodies: Record<string, Promise<Blob>> = { 'text/html': ready.then(html => new Blob([html], { type: 'text/html' })) }
  if (plain) bodies['text/plain'] = ready.then(() => new Blob([plain], { type: 'text/plain' }))
  for (const body of Object.values(bodies)) void body.catch(() => {})
  await clipboard.write([new ClipboardItem(bodies)])
}

export function pdfClipboardEventContent(data: DataTransfer): PdfBrowserClipboardContent {
  const image = Array.from(data.files).find(file => imageMime(file.type))
  return { text: data.getData('text/plain'), html: data.getData('text/html'), image }
}

export async function readPdfClipboard(clipboard: Clipboard | undefined): Promise<PdfBrowserClipboardContent | undefined> {
  if (clipboard?.read) {
    try {
      const items = await clipboard.read()
      const item = items.find(candidate => candidate.types.some(type => type === 'text/plain' || type === 'text/html' || imageMime(type)))
      if (!item) return
      const read = async (type: string) => item.types.includes(type) ? (await item.getType(type)).text() : ''
      const imageType = item.types.find(imageMime)
      const [text, html, image] = await Promise.all([read('text/plain'), read('text/html'), imageType && item.getType(imageType)])
      return { text, html, image: image || undefined }
    } catch (reason) {
      if (!clipboard.readText) throw reason
    }
  }
  if (clipboard?.readText) return { text: await clipboard.readText(), html: '' }
}
