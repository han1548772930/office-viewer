import type { SheetWatermarkModel } from '../../domain/sheet-watermark.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { normalizeSheetWatermark, SHEET_WATERMARK_IMAGE_DEFAULTS, SHEET_WATERMARK_TEXT_DEFAULTS, SHEET_WATERMARK_USER_DEFAULTS } from './sheet-watermark-model.ts'

const defaults = { text: SHEET_WATERMARK_TEXT_DEFAULTS, image: SHEET_WATERMARK_IMAGE_DEFAULTS, userInfo: SHEET_WATERMARK_USER_DEFAULTS }
/** Inactive temporary form controls must not turn an unchanged dialog into a content edit. */
export function createSheetWatermarkEditorDraft(source?: SheetWatermarkModel): SheetWatermarkModel {
  const author = source ? normalizeSheetWatermark(source) : undefined
  return { version: 1, type: author?.type ?? 'text', config: {
    text: { ...SHEET_WATERMARK_TEXT_DEFAULTS, ...cloneModel(author?.config.text ?? {}) },
    image: { ...SHEET_WATERMARK_IMAGE_DEFAULTS, ...cloneModel(author?.config.image ?? {}) },
    userInfo: { ...SHEET_WATERMARK_USER_DEFAULTS, ...cloneModel(author?.config.userInfo ?? {}) },
  } }
}
export function sheetWatermarkEditorValue(draft: SheetWatermarkModel, source?: SheetWatermarkModel): SheetWatermarkModel {
  const value = normalizeSheetWatermark(draft)
  for (const type of ['text', 'image', 'userInfo'] as const) {
    if (type !== value.type && source?.config[type] === undefined && JSON.stringify(value.config[type]) === JSON.stringify(defaults[type])) delete value.config[type]
  }
  return value
}
