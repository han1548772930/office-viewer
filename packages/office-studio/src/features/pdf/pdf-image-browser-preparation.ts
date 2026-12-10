import type { WasmImagePreparationMetrics, WasmTaskBudget } from '../../platform/wasm/task-protocol.ts'
import { MAX_PDF_IMAGE_BYTES, type PdfContentImageFormat } from './pdf-content-object-model.ts'
import { inspectPdfBrowserImageBytes, PDF_IMAGE_MAX_PIXELS, requirePdfImageDimensions } from './pdf-image-bytes.ts'

export interface PreparedPdfNativeImage {
  readonly blob: Blob
  readonly format: 'jpeg' | 'png'
  readonly width?: number
  readonly height?: number
}

export function createPdfImagePreparationMetrics(): WasmImagePreparationMetrics {
  return { browserDecodes: 0, browserDecodeInputBytes: 0, sourceBufferReads: 0, sourceBufferReadBytes: 0, nativeBufferReads: 0, nativeBufferReadBytes: 0,
    normalizedImages: 0, normalizedBytes: 0, decodedPixels: 0, maxLogicalRasterBytes: 0 }
}

/**
 * The model retains the original Blob. Only the PDF native boundary receives a
 * PNG adaptation of extra browser image formats. Browser codec allocations are
 * not measurable here; raster bytes are a logical estimate, not peak memory.
 */
export async function preparePdfNativeImage(source: Blob, format: PdfContentImageFormat, budget: WasmTaskBudget,
  metrics: WasmImagePreparationMetrics): Promise<PreparedPdfNativeImage> {
  const inputLimit = Math.min(MAX_PDF_IMAGE_BYTES, budget.maxInputBytes, Math.floor(budget.maxWorkingBytes / 8))
  if (!source.size || source.size > inputLimit) throw new RangeError('PDF image source exceeds the preparation budget.')
  if (format === 'jpeg' || format === 'png') return { blob: source, format }
  const bytes = new Uint8Array(await source.arrayBuffer())
  metrics.sourceBufferReads++; metrics.sourceBufferReadBytes += bytes.byteLength
  if (bytes.byteLength !== source.size) throw new TypeError('PDF image source length changed.')
  const maxPixels = Math.min(PDF_IMAGE_MAX_PIXELS, Math.floor(Math.max(0, budget.maxWorkingBytes - source.size * 2) / 48))
  const encoded = inspectPdfBrowserImageBytes(bytes, format, maxPixels)
  if (typeof globalThis.createImageBitmap !== 'function' || typeof globalThis.OffscreenCanvas !== 'function') {
    throw new Error('This browser cannot decode this image format in the PDF Worker.')
  }
  // Match the fixed release's browser-default decode; no custom orientation,
  // alpha, colour conversion or animation option is invented here.
  metrics.browserDecodes++; metrics.browserDecodeInputBytes += source.size
  const bitmap = await globalThis.createImageBitmap(source)
  let canvas: OffscreenCanvas | undefined
  try {
    const { width, height } = requirePdfImageDimensions(bitmap.width, bitmap.height, maxPixels)
    if (!(width <= encoded.width && height <= encoded.height || width <= encoded.height && height <= encoded.width)) {
      throw new TypeError('Decoded PDF image exceeds its encoded dimensions.')
    }
    metrics.decodedPixels += width * height
    metrics.maxLogicalRasterBytes = Math.max(metrics.maxLogicalRasterBytes, width * height * 8)
    canvas = new OffscreenCanvas(width, height)
    const context = canvas.getContext('2d')
    if (!context) throw new Error('PDF image preparation requires a Worker Canvas2D context.')
    context.drawImage(bitmap, 0, 0)
    const blob = await canvas.convertToBlob({ type: 'image/png' })
    if (blob.type !== 'image/png' || !blob.size) throw new TypeError('PDF image preparation did not produce a PNG image.')
    if (blob.size > inputLimit || source.size * 2 + blob.size * 8 + width * height * 8 > budget.maxWorkingBytes) {
      throw new RangeError('Normalized PDF image exceeds the preparation budget.')
    }
    metrics.normalizedImages++; metrics.normalizedBytes += blob.size
    return { blob, format: 'png', width, height }
  } finally {
    bitmap.close()
    if (canvas) { canvas.width = 0; canvas.height = 0 }
  }
}
