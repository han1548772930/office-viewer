import type { SheetImageResource } from '../../domain/sheet-images.ts'
import { normalizeSheetImageResource } from './sheet-image-model.ts'
import { decodeSheetImageDataUrl } from './sheet-image-bytes.ts'

/** Native drawing extents describe a frame, while media dimensions belong to
 * the actual encoded resource. Hydrate that distinction before normalization. */
export function hydrateOfficeImageResource(value: unknown): SheetImageResource {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('Office 图片资源无效。')
  const resource = { ...value } as Record<string, unknown>
  if (typeof resource.source === 'string' && /^data:/i.test(resource.source)) {
    const media = decodeSheetImageDataUrl(resource.source)
    resource.width = media.header.width; resource.height = media.header.height
    resource.mimeType = media.header.mimeType; resource.byteLength = media.bytes.byteLength
  }
  return normalizeSheetImageResource(resource)
}
