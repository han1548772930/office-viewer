import type { SheetWatermarkModel } from '../../domain/sheet-watermark.ts'
import { normalizeSheetWatermark } from './sheet-watermark-model.ts'
import { prepareSheetImageResources, prepareSheetImageUrl } from '../sheet-images/sheet-image-io.ts'

export interface SheetWatermarkPreparationOptions { signal?: AbortSignal; current?: () => boolean }
/** Resolve actual image bytes in a detached author DTO for UI or Office export.
 * The synchronous public facade may retain a linked URL until this boundary. */
export async function prepareSheetWatermarkImage(model: SheetWatermarkModel, options: SheetWatermarkPreparationOptions = {}): Promise<SheetWatermarkModel> {
  const next = normalizeSheetWatermark(model), image = next.config.image
  const assertCurrent = () => { if (options.signal?.aborted || options.current && !options.current()) throw new DOMException('水印图片准备已取消。', 'AbortError') }
  assertCurrent()
  if (next.type === 'image' && image?.url) {
    const originalUrl = /^https?:\/\//i.test(image.url) ? image.url : image.resource?.metadata?.originalSourceUrl
    const resource = image.resource ? (await prepareSheetImageResources([image.resource], options))[0]!
      : await prepareSheetImageUrl(image.url, { signal: options.signal, name: 'watermark' })
    if (typeof originalUrl === 'string') resource.metadata = { ...resource.metadata, originalSourceUrl: originalUrl }
    assertCurrent(); image.url = resource.source; image.resource = resource
  }
  assertCurrent()
  return normalizeSheetWatermark(next)
}
