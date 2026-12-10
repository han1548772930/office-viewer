import type { PdfContentImageFormat } from './pdf-content-object-model.ts'
import { detectPdfImageFormat, requirePdfImageDimensions, type PdfImageEncodedDimensions } from './pdf-image-bytes.ts'

/** Keep the accepted visual-signature source budget separate from ordinary images. */
export const PDF_SIGNATURE_MAX_FILE_BYTES = 8 * 1024 * 1024
export type PdfSignatureImageInspector = (file: Blob, signal: AbortSignal) => Promise<PdfImageEncodedDimensions>

/** Inspect through the existing native PDF Worker before allocating a preview. */
export async function inspectPdfSignatureImage(file: Blob,
  inspect: (source: Blob, format: PdfContentImageFormat, signal: AbortSignal) => Promise<PdfImageEncodedDimensions>,
  signal: AbortSignal): Promise<PdfImageEncodedDimensions> {
  signal.throwIfAborted()
  if (!(file instanceof Blob) || !file.size || file.size > PDF_SIGNATURE_MAX_FILE_BYTES) {
    throw new RangeError('签名图片须非空且不超过 8 MiB。')
  }
  const bytes = new Uint8Array(await file.slice(0, 256).arrayBuffer())
  signal.throwIfAborted()
  const format = detectPdfImageFormat(bytes)
  if (!format) throw new TypeError('请选择 AVIF、BMP、GIF、JPEG、PNG 或 WebP 签名图片。')
  const dimensions = await inspect(file, format, signal)
  signal.throwIfAborted()
  return requirePdfImageDimensions(dimensions.width, dimensions.height)
}

export interface PdfSignatureImagePreview extends PdfImageEncodedDimensions {
  readonly image: CanvasImageSource
  dispose(): void
}

/** Fixed pdfs-ui Mc uses browser-default decoding; keep the HTML image fallback. */
export async function decodePdfSignatureImagePreview(owner: Document, file: Blob, encoded: PdfImageEncodedDimensions,
  signal: AbortSignal): Promise<PdfSignatureImagePreview> {
  signal.throwIfAborted()
  requirePdfImageDimensions(encoded.width, encoded.height)
  const check = (width: number, height: number) => {
    signal.throwIfAborted()
    requirePdfImageDimensions(width, height)
    if (!(width === encoded.width && height === encoded.height || width === encoded.height && height === encoded.width)) {
      throw new TypeError('签名图片预览与原生尺寸不一致。')
    }
  }
  if (typeof globalThis.createImageBitmap === 'function') {
    const image = await globalThis.createImageBitmap(file)
    try { check(image.width, image.height) }
    catch (reason) { image.close(); throw reason }
    let disposed = false
    return { image, width: image.width, height: image.height, dispose() { if (!disposed) { disposed = true; image.close() } } }
  }
  const image = owner.createElement('img'), url = URL.createObjectURL(file)
  let abort: (() => void) | undefined
  try {
    await new Promise<void>((resolve, reject) => {
      abort = () => reject(signal.reason ?? new DOMException('签名图片预览已取消。', 'AbortError'))
      signal.addEventListener('abort', abort, { once: true })
      image.onload = () => resolve()
      image.onerror = () => reject(new TypeError('无法解码签名图片。'))
      image.src = url
      if (signal.aborted) abort()
    })
    check(image.naturalWidth, image.naturalHeight)
    return { image, width: image.naturalWidth, height: image.naturalHeight, dispose() { image.src = '' } }
  } catch (reason) { image.src = ''; throw reason }
  finally {
    if (abort) signal.removeEventListener('abort', abort)
    image.onload = null; image.onerror = null
    URL.revokeObjectURL(url)
  }
}
