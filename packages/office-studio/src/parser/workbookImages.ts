import type { SpreadsheetSheet } from '../domain/model.ts'
import { assertSheetShapeJson } from '../features/sheet-shapes/sheet-shape-model.ts'
import { normalizeSheetFloatingImage, normalizeSheetBackgroundImage, normalizeSheetImageResource, SHEET_IMAGE_MAX_COUNT } from '../features/sheet-images/sheet-image-model.ts'
import { decodeSheetImageDataUrl } from '../features/sheet-images/sheet-image-bytes.ts'

function intrinsic(value: unknown): unknown {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('Office 图片资源无效。')
  const resource = { ...value } as Record<string, unknown>
  if (typeof resource.source === 'string' && /^data:/i.test(resource.source)) {
    const media = decodeSheetImageDataUrl(resource.source)
    resource.width = media.header.width; resource.height = media.header.height
    resource.mimeType = media.header.mimeType; resource.byteLength = media.bytes.byteLength
  }
  return normalizeSheetImageResource(resource)
}
/** The Rust reader proves real drawing/media identity. Intrinsic dimensions
 * come from the same bounded byte decoder used by image insertion. */
export function applyImportedWorkbookImages(sheet: SpreadsheetSheet, images: unknown, background: unknown): void {
  if (images !== undefined && images !== null) {
    assertSheetShapeJson(images)
    if (!Array.isArray(images) || images.length > SHEET_IMAGE_MAX_COUNT) throw new RangeError('Office 工作表图片数量超过预算。')
    const ids = new Set<string>()
    sheet.images = images.map(value => {
      if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('Office 图片作者无效。')
      const image = JSON.parse(JSON.stringify(value)) as Record<string, unknown>
      image.resource = intrinsic(image.resource)
      const metadata = image.metadata as Record<string, unknown> | undefined, source = metadata?.officeImageSource as Record<string, unknown> | undefined
      if (source?.version === 1 && source.baseline && typeof source.baseline === 'object' && !Array.isArray(source.baseline)) {
        Reflect.set(source.baseline, 'resource', JSON.parse(JSON.stringify(image.resource)))
      }
      const normalized = normalizeSheetFloatingImage(image)
      if (ids.has(normalized.id)) throw new TypeError('Office 图片标识重复。')
      ids.add(normalized.id); return normalized
    })
  }
  if (background !== undefined && background !== null) {
    assertSheetShapeJson(background)
    if (!background || typeof background !== 'object' || Array.isArray(background)) throw new TypeError('Office 背景图片无效。')
    const value = JSON.parse(JSON.stringify(background)) as Record<string, unknown>
    if (value.resource !== undefined) value.resource = intrinsic(value.resource)
    sheet.backgroundImage = normalizeSheetBackgroundImage(value)
  }
}
