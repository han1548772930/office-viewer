import type { PdfContentImageFormat } from './pdf-content-object-model.ts'

export const PDF_IMAGE_MAX_PIXELS = 8_000_000
export const PDF_IMAGE_MAX_SIDE = 16_384
export const PDF_IMAGE_MIME_TYPES = ['image/avif', 'image/bmp', 'image/gif', 'image/jpeg', 'image/png', 'image/webp'] as const
export const PDF_IMAGE_FILE_ACCEPT = '.avif,.bmp,.gif,.jpg,.jpeg,.png,.webp,' + PDF_IMAGE_MIME_TYPES.join(',')
export interface PdfImageEncodedDimensions { width: number; height: number }

const matches = (bytes: Uint8Array, offset: number, values: readonly number[]) => values.every((value, index) => bytes[offset + index] === value)
const tag = (bytes: Uint8Array, offset: number, value: string) => value.length === 4 && [...value].every((character, index) => bytes[offset + index] === character.charCodeAt(0))

/** Content signatures are authoritative; a File's suffix and supplied MIME are not. */
export function detectPdfImageFormat(bytes: Uint8Array): PdfContentImageFormat | null {
  if (matches(bytes, 0, [255, 216])) return 'jpeg'
  if (matches(bytes, 0, [137, 80, 78, 71, 13, 10, 26, 10])) return 'png'
  if (matches(bytes, 0, [71, 73, 70, 56, 55, 97]) || matches(bytes, 0, [71, 73, 70, 56, 57, 97])) return 'gif'
  if (matches(bytes, 0, [66, 77])) return 'bmp'
  if (tag(bytes, 0, 'RIFF') && tag(bytes, 8, 'WEBP')) return 'webp'
  if (bytes.length >= 16 && tag(bytes, 4, 'ftyp')) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
    const size = view.getUint32(0)
    const payload = size === 1 ? 16 : 8
    const end = size === 0 || size === 1 ? bytes.length : Math.min(size, bytes.length)
    if (end >= payload + 8) {
      if (tag(bytes, payload, 'avif') || tag(bytes, payload, 'avis')) return 'avif'
      for (let offset = payload + 8; offset + 4 <= end; offset += 4) if (tag(bytes, offset, 'avif') || tag(bytes, offset, 'avis')) return 'avif'
    }
  }
  return null
}

/** Reject a dimension bomb before asking the browser to allocate an image. */
export function requirePdfImageDimensions(width: number, height: number, maxPixels = PDF_IMAGE_MAX_PIXELS): PdfImageEncodedDimensions {
  if (!Number.isSafeInteger(width) || !Number.isSafeInteger(height) || width <= 0 || height <= 0) throw new TypeError('PDF image has invalid dimensions.')
  if (Math.max(width, height) > PDF_IMAGE_MAX_SIDE || width * height > maxPixels) throw new RangeError('PDF image dimensions exceed the decode budget.')
  return { width, height }
}

function webpDimensions(bytes: Uint8Array, view: DataView): PdfImageEncodedDimensions {
  if (bytes.length < 20) throw new TypeError('Incomplete WebP image.')
  const end = view.getUint32(4, true) + 8
  if (end > bytes.length || end < 20) throw new TypeError('Invalid WebP image length.')
  const uint24 = (offset: number) => bytes[offset]! | bytes[offset + 1]! << 8 | bytes[offset + 2]! << 16
  for (let offset = 12; offset + 8 <= end;) {
    const size = view.getUint32(offset + 4, true), start = offset + 8, next = start + size + (size & 1)
    if (next > end || next <= offset) throw new TypeError('Invalid WebP image chunk.')
    if (tag(bytes, offset, 'VP8X') && size >= 10) return { width: uint24(start + 4) + 1, height: uint24(start + 7) + 1 }
    if (tag(bytes, offset, 'VP8 ') && size >= 10 && matches(bytes, start + 3, [157, 1, 42])) {
      return { width: view.getUint16(start + 6, true) & 0x3fff, height: view.getUint16(start + 8, true) & 0x3fff }
    }
    if (tag(bytes, offset, 'VP8L') && size >= 5 && bytes[start] === 0x2f) {
      return { width: 1 + (bytes[start + 1]! | (bytes[start + 2]! & 0x3f) << 8),
        height: 1 + (bytes[start + 2]! >> 6 | bytes[start + 3]! << 2 | (bytes[start + 4]! & 15) << 10) }
    }
    offset = next
  }
  throw new TypeError('WebP image dimensions are missing.')
}

/**
 * AVIF image properties (including a derived grid) and sequence sample entries
 * establish a conservative allocation envelope. Do not choose an unrelated
 * first ispe as the primary image's size; the browser supplies the actual size.
 */
function avifDimensions(bytes: Uint8Array, view: DataView): PdfImageEncodedDimensions {
  let width = 0, height = 0, boxes = 0
  const retain = (nextWidth: number, nextHeight: number) => {
    requirePdfImageDimensions(nextWidth, nextHeight)
    width = Math.max(width, nextWidth); height = Math.max(height, nextHeight)
  }
  const walk = (start: number, end: number, depth: number): void => {
    if (depth > 12) throw new RangeError('AVIF image metadata exceeds the depth budget.')
    for (let offset = start; offset < end;) {
      if (++boxes > 4096) throw new RangeError('AVIF image metadata exceeds the box budget.')
      if (offset + 8 > end) throw new TypeError('Incomplete AVIF image box.')
      let size = view.getUint32(offset), header = 8
      if (size === 1) {
        if (offset + 16 > end) throw new TypeError('Incomplete AVIF extended box.')
        const high = view.getUint32(offset + 8), low = view.getUint32(offset + 12)
        size = high * 0x1_0000_0000 + low; header = 16
      } else if (size === 0) size = end - offset
      if (!Number.isSafeInteger(size) || size < header || size > end - offset) throw new TypeError('Invalid AVIF image box length.')
      const payload = offset + header, next = offset + size
      if (tag(bytes, offset + 4, 'ispe')) {
        if (next - payload !== 12 || view.getUint32(payload) !== 0) throw new TypeError('Invalid AVIF image spatial property.')
        retain(view.getUint32(payload + 4), view.getUint32(payload + 8))
      } else if (tag(bytes, offset + 4, 'meta')) {
        if (next - payload < 4 || view.getUint32(payload) !== 0) throw new TypeError('Invalid AVIF image metadata.')
        walk(payload + 4, next, depth + 1)
      } else if (['iprp', 'ipco', 'moov', 'trak', 'mdia', 'minf', 'stbl'].some(value => tag(bytes, offset + 4, value))) {
        walk(payload, next, depth + 1)
      } else if (tag(bytes, offset + 4, 'stsd')) {
        if (next - payload < 8 || view.getUint32(payload) !== 0) throw new TypeError('Invalid AVIF sequence sample description.')
        walk(payload + 8, next, depth + 1)
      } else if (tag(bytes, offset + 4, 'av01')) {
        if (next - payload < 78) throw new TypeError('Incomplete AVIF sequence sample entry.')
        retain(view.getUint16(payload + 24), view.getUint16(payload + 26))
        walk(payload + 78, next, depth + 1)
      }
      offset = next
    }
  }
  walk(0, bytes.length, 0)
  if (!width || !height) throw new TypeError('AVIF image dimensions are missing.')
  return { width, height }
}

/** JPEG/PNG keep their existing native decoder. These formats use a bounded browser decode in the PDF Worker. */
export function inspectPdfBrowserImageBytes(bytes: Uint8Array, format: PdfContentImageFormat, maxPixels = PDF_IMAGE_MAX_PIXELS): PdfImageEncodedDimensions {
  if (detectPdfImageFormat(bytes) !== format) throw new TypeError('PDF image format does not match its content.')
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  let dimensions: PdfImageEncodedDimensions
  if (format === 'gif') {
    if (bytes.length < 13) throw new TypeError('Incomplete GIF image.')
    dimensions = { width: view.getUint16(6, true), height: view.getUint16(8, true) }
  } else if (format === 'bmp') {
    if (bytes.length < 26) throw new TypeError('Incomplete BMP image.')
    const dib = view.getUint32(14, true)
    if (dib === 12) dimensions = { width: view.getUint16(18, true), height: view.getUint16(20, true) }
    else if (dib === 16 || dib === 64) {
      if (bytes.length < 14 + dib) throw new TypeError('Incomplete BMP image header.')
      dimensions = { width: view.getUint32(18, true), height: view.getUint32(22, true) }
    } else if ([40, 52, 56, 108, 124].includes(dib)) {
      if (bytes.length < 14 + dib) throw new TypeError('Incomplete BMP image header.')
      dimensions = { width: view.getInt32(18, true), height: Math.abs(view.getInt32(22, true)) }
    } else throw new TypeError('Unsupported BMP image header.')
  } else if (format === 'webp') dimensions = webpDimensions(bytes, view)
  else if (format === 'avif') dimensions = avifDimensions(bytes, view)
  else throw new TypeError('This PDF image format uses the native decoder.')
  return requirePdfImageDimensions(dimensions.width, dimensions.height, maxPixels)
}
