import type { SpreadsheetCell, SpreadsheetSheet } from '../domain/model.ts'
import { assertSheetShapeJson } from '../features/sheet-shapes/sheet-shape-model.ts'
import { normalizeSheetCellImage, normalizeSheetFloatingImage, normalizeSheetBackgroundImage, SHEET_IMAGE_MAX_COUNT } from '../features/sheet-images/sheet-image-model.ts'
import { applySheetPublicCellBody } from '../features/sheet-images/sheet-image-public.ts'
import { hydrateOfficeImageResource } from '../features/sheet-images/sheet-image-native-resource.ts'
import { synchronizeSheetCellBodyTextStyles } from '../features/sheet-images/sheet-cell-body-style.ts'
export function applyImportedWorkbookCellImages(cell: SpreadsheetCell, raw: Record<string, unknown>): void {
  if (raw.metadata !== undefined) {
    assertSheetShapeJson(raw.metadata)
    if (!raw.metadata || typeof raw.metadata !== 'object' || Array.isArray(raw.metadata)) throw new TypeError('Office 单元格图片正文来源无效。')
    const metadata = JSON.parse(JSON.stringify(raw.metadata)) as Record<string, unknown>
    cell.metadata = { ...cell.metadata, ...metadata }
    if (metadata.publicBody !== undefined) {
      const nativeRuns = cell.richText
      applySheetPublicCellBody(cell, metadata.publicBody)
      if (metadata.officeCellBodySource && typeof metadata.officeCellBodySource === 'object') {
        cell.richText = nativeRuns
        const body = cell.metadata?.publicBody
        if (body && typeof body === 'object' && !Array.isArray(body)) synchronizeSheetCellBodyTextStyles(body as Record<string, unknown>,
          nativeRuns?.length ? nativeRuns : typeof cell.value === 'string' && cell.value ? [{ text: cell.value, ...(cell.hyperlink ? { hyperlink: cell.hyperlink } : {}) }] : undefined)
      }
    }
  }
  if (raw.image !== undefined && raw.image !== null) {
    assertSheetShapeJson(raw.image)
    if (!raw.image || typeof raw.image !== 'object' || Array.isArray(raw.image)) throw new TypeError('Office 单元格图片无效。')
    const image = JSON.parse(JSON.stringify(raw.image)) as Record<string, unknown>
    image.resource = hydrateOfficeImageResource(image.resource)
    cell.image = normalizeSheetCellImage(image)
  }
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
      image.resource = hydrateOfficeImageResource(image.resource)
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
    if (value.resource !== undefined) value.resource = hydrateOfficeImageResource(value.resource)
    sheet.backgroundImage = normalizeSheetBackgroundImage(value)
  }
}
