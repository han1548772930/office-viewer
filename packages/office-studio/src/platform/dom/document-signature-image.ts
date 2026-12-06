import type { DocumentImage } from '../../features/document/model/document-model'
import { applyDrawingMLEffectRaster, type DrawingMLEffectRasterMetrics } from '../../features/sheet-shapes/drawingml-effect-raster'
import { estimateDrawingMLEffectMemory } from '../../compute/drawingml-effect-tasks'
import type { DrawingMLEffectParams } from '../../compute/drawingml-effect-protocol'

export interface DocumentSignatureImageMetrics extends DrawingMLEffectRasterMetrics {
  decodedSourceBytes: number; rasterBytes: number; encodedUnits: number; downscaled: boolean
}

/** Upload preparation from ONLYOFFICE sdkjs/word/sdk-all-min.js Qkg,
 * 99dbe255893b82fba46b82b337c571eb7d41f668: fit within 4096 per side,
 * then apply the retained Rust luminance/alpha transform. The original image
 * stays available so unchecking the option restores its exact source. */
export async function removeDocumentSignatureImageBackground(source: HTMLImageElement, image: DocumentImage,
  options: { signal: AbortSignal; isCurrent(): boolean; memoryBudgetBytes?: number; onMetrics?(metrics: DocumentSignatureImageMetrics): void;
    computeClientFactory?: import('../../features/sheet-shapes/drawingml-effect-raster').DrawingMLEffectRasterOptions['computeClientFactory'] }): Promise<DocumentImage> {
  const check = () => { options.signal.throwIfAborted(); if (!options.isCurrent()) throw new DOMException('签名图片所属内容区已变化。', 'AbortError') }
  check()
  if (!Number.isSafeInteger(source.naturalWidth) || !Number.isSafeInteger(source.naturalHeight) || !source.naturalWidth || !source.naturalHeight) throw new TypeError('签名图片尚未正确解码。')
  const scale = Math.min(1, 4096 / source.naturalWidth, 4096 / source.naturalHeight)
  const width = Math.max(1, Math.round(source.naturalWidth * scale)), height = Math.max(1, Math.round(source.naturalHeight * scale))
  const rasterBytes = width * height * 4, decodedSourceBytes = source.naturalWidth * source.naturalHeight * 4
  const budget = Math.min(options.memoryBudgetBytes ?? 256 * 1024 * 1024, 256 * 1024 * 1024) - decodedSourceBytes - rasterBytes
  const params: DrawingMLEffectParams = { schemaVersion: 1, width, height, shapeWidth: width, shapeHeight: height, originX: 0, originY: 0,
    ratioX: 1, ratioY: 1, layerCount: 1, sources: { owner: 0 }, fills: {}, sourceTransform: 'signatureWhiteRemoval',
    graph: { kind: 'cont', attributes: { type: 'tree' }, children: [] } }
  // Admit the source decode, Canvas surface, readback/transport, WASM working
  // set and result before creating another bitmap. Serialization is measured
  // separately; this is not a claim about the browser's total heap peak.
  if (!Number.isSafeInteger(budget) || budget < estimateDrawingMLEffectMemory(params).estimatedPeakBytes) throw new RangeError('签名白底移除超过图片处理内存预算。')
  const canvas = source.ownerDocument.createElement('canvas')
  let metrics: DrawingMLEffectRasterMetrics | undefined
  try {
    canvas.width = width; canvas.height = height
    const context = canvas.getContext('2d'); if (!context) throw new Error('无法创建签名图片处理画布。')
    context.drawImage(source, 0, 0, width, height)
    await applyDrawingMLEffectRaster(canvas, params.graph, { computeClientFactory: options.computeClientFactory, width, height, originX: 0, originY: 0, ratioX: 1, ratioY: 1,
      sourceTransform: params.sourceTransform, budget, signal: options.signal, isCurrent: options.isCurrent, onMetrics: value => { metrics = value } })
    check()
    const src = canvas.toDataURL('image/png')
    if (metrics) options.onMetrics?.({ ...metrics, decodedSourceBytes, rasterBytes, encodedUnits: src.length, downscaled: scale < 1 })
    check()
    return { src, width: image.width, height: image.height, alt: image.alt, mimeType: 'image/png', intrinsicWidth: width, intrinsicHeight: height,
      wrappingStyle: 'inline', keepAspectRatio: true }
  } finally { canvas.width = 0; canvas.height = 0 }
}
