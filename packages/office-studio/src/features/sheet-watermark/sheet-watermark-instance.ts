import { defineStore } from 'pinia'
import { cloneModel } from '../../domain/serialization.ts'
import type { SheetWatermarkModel, SheetWatermarkTextConfig, SheetWatermarkImageConfig, SheetWatermarkUserInfoConfig } from '../../domain/sheet-watermark.ts'
import { createSheetWatermark, normalizeSheetWatermark } from './sheet-watermark-model.ts'

export const SHEET_INSTANCE_WATERMARK_COMMANDS = Object.freeze({ set: 'sheet.operation.set-instance-watermark',
  remove: 'sheet.operation.delete-instance-watermark', reset: 'sheet.operation.use-workbook-watermark' })
export const SHEET_INSTANCE_WATERMARK_STORAGE_KEY = 'office-studio:watermark:1'
export interface SheetWatermarkInstanceOptions {
  userWatermarkSettings?: Partial<SheetWatermarkUserInfoConfig>
  textWatermarkSettings?: Partial<SheetWatermarkTextConfig>
  imageWatermarkSettings?: Partial<SheetWatermarkImageConfig>
}

export function initialSheetWatermark(config: SheetWatermarkInstanceOptions = {}): SheetWatermarkModel | undefined {
  if (!config || typeof config !== 'object' || Array.isArray(config) || ![Object.prototype, null].includes(Object.getPrototypeOf(config))
    || Object.getOwnPropertySymbols(config).length || Object.values(Object.getOwnPropertyDescriptors(config)).some(property => !property.enumerable || !('value' in property))
    || Object.keys(config).some(key => !['userWatermarkSettings', 'textWatermarkSettings', 'imageWatermarkSettings'].includes(key))) throw new TypeError('实例水印初始配置无效。')
  // The fixed plugin chooses user, then text, then image settings.
  if (config.userWatermarkSettings !== undefined) return createSheetWatermark('userInfo', config.userWatermarkSettings)
  if (config.textWatermarkSettings !== undefined) return createSheetWatermark('text', config.textWatermarkSettings)
  if (config.imageWatermarkSettings !== undefined) return createSheetWatermark('image', config.imageWatermarkSettings)
  return undefined
}

/** Validate descriptors before reading/serializing extension-supplied params. */
export function sheetInstanceWatermarkCommandInput(commandId: string, raw: unknown): SheetWatermarkModel | null | undefined {
  const set = commandId === SHEET_INSTANCE_WATERMARK_COMMANDS.set
  if (!Object.values(SHEET_INSTANCE_WATERMARK_COMMANDS).some(id => id === commandId)) throw new TypeError('实例水印命令无效。')
  if (raw === undefined && !set) return commandId === SHEET_INSTANCE_WATERMARK_COMMANDS.remove ? null : undefined
  if (!raw || typeof raw !== 'object' || Array.isArray(raw) || ![Object.prototype, null].includes(Object.getPrototypeOf(raw))
    || Object.getOwnPropertySymbols(raw).length || Object.values(Object.getOwnPropertyDescriptors(raw)).some(property => !property.enumerable || !('value' in property))) throw new TypeError('实例水印参数必须是普通数据。')
  if (set) {
    if (Object.keys(raw).length !== 1 || !Object.hasOwn(raw, 'watermark')) throw new TypeError('实例水印参数无效。')
    return normalizeSheetWatermark((raw as Record<string, unknown>).watermark)
  }
  if (Object.keys(raw).length) throw new TypeError('实例水印操作不接受额外参数。')
  return commandId === SHEET_INSTANCE_WATERMARK_COMMANDS.remove ? null : undefined
}
type WatermarkStorage = Pick<Storage, 'getItem' | 'setItem' | 'removeItem'>

function browserStorage(): WatermarkStorage | undefined {
  try { return typeof localStorage === 'undefined' ? undefined : localStorage }
  catch { return undefined }
}

/** Instance configuration is separate from document author content/history.
 * Undefined delegates to each document; null explicitly hides the overlay. */
export const useSheetWatermarkInstance = defineStore('office-sheet-watermark-instance', {
  state: () => ({ override: undefined as SheetWatermarkModel | null | undefined, generation: 0, storageError: undefined as string | undefined }),
  actions: {
    initialize(config: SheetWatermarkInstanceOptions = {}, storage: WatermarkStorage | undefined = browserStorage()): void {
      const initial = initialSheetWatermark(config)
      this.load(storage)
      if (initial) this.set(initial, storage)
      // Match fixed startup: user watermarks are supplied by the current host,
      // rather than silently enabling a previous host's userInfo settings.
      else if (this.override?.type === 'userInfo') this.set(undefined, storage)
    },
    load(storage: WatermarkStorage | undefined = browserStorage()): void {
      if (!storage) return
      try {
        const text = storage.getItem(SHEET_INSTANCE_WATERMARK_STORAGE_KEY)
        if (text === null) return
        if (text.length > 16 * 1024 * 1024) throw new RangeError('SHEET_WATERMARK_LIMIT: 已保存的水印配置超过16MiB。')
        const raw: unknown = JSON.parse(text)
        this.override = raw === null ? null : normalizeSheetWatermark(raw)
        this.generation++; this.storageError = undefined
      } catch (error) { this.storageError = error instanceof Error ? error.message : String(error) }
    },
    set(value: SheetWatermarkModel | null | undefined, storage: WatermarkStorage | undefined = browserStorage()): void {
      const next = value == null ? value : normalizeSheetWatermark(value)
      if (JSON.stringify(next) === JSON.stringify(this.override)) return
      this.override = next; this.generation++; this.storageError = undefined
      if (!storage) return
      try {
        if (next === undefined) storage.removeItem(SHEET_INSTANCE_WATERMARK_STORAGE_KEY)
        else storage.setItem(SHEET_INSTANCE_WATERMARK_STORAGE_KEY, JSON.stringify(next))
      } catch (error) { this.storageError = error instanceof Error ? error.message : String(error) }
    },
    snapshot(): SheetWatermarkModel | null | undefined { return this.override == null ? this.override : cloneModel(this.override) },
  },
})
