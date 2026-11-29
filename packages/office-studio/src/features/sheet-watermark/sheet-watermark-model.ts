import type { SheetWatermarkGeneralConfig, SheetWatermarkImageConfig, SheetWatermarkModel, SheetWatermarkTextConfig, SheetWatermarkType, SheetWatermarkUser, SheetWatermarkUserInfoConfig } from '../../domain/sheet-watermark.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { normalizeSheetImageResource } from '../sheet-images/sheet-image-model.ts'

const general: SheetWatermarkGeneralConfig = { x: 60, y: 36, repeat: true, spacingX: 200, spacingY: 100, rotate: 0, opacity: .15 }
const font = { fontSize: 16, color: 'rgb(0,0,0)', bold: false, italic: false, direction: 'ltr' as const }
export const SHEET_WATERMARK_TEXT_DEFAULTS: Readonly<SheetWatermarkTextConfig> = Object.freeze({ ...general, ...font, content: '' })
export const SHEET_WATERMARK_IMAGE_DEFAULTS: Readonly<SheetWatermarkImageConfig> = Object.freeze({ ...general, url: '', width: 100, height: 100, maintainAspectRatio: true, originRatio: 1 })
export const SHEET_WATERMARK_USER_DEFAULTS: Readonly<SheetWatermarkUserInfoConfig> = Object.freeze({ ...general, ...font, y: 60, rotate: -30, name: true, email: false, phone: false, uid: false })
const generalKeys = Object.keys(general), fontKeys = Object.keys(font)
const record = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value)
function invalid(message = '水印配置无效。'): never { throw new TypeError(`SHEET_WATERMARK_INVALID: ${message}`) }
function fields(value: unknown, allowed: readonly string[]): asserts value is Record<string, unknown> {
  if (!record(value) || Object.keys(value).some(key => !allowed.includes(key))) invalid()
}
function number(value: unknown, min: number, max: number): number {
  if (typeof value !== 'number' || !Number.isFinite(value) || value < min || value > max) invalid('水印数字超出可表示范围。')
  return value
}
function boolean(value: unknown): boolean { if (typeof value !== 'boolean') invalid(); return value }
function text(value: unknown, max: number): string { if (typeof value !== 'string' || value.length > max) invalid(); return value }
function finiteJson(value: unknown): void {
  const visiting = new Set<object>(); let nodes = 0
  const visit = (item: unknown, depth: number): void => {
    if (++nodes > 100_000 || depth > 32) throw new RangeError('SHEET_WATERMARK_LIMIT: 水印超过结构预算。')
    if (typeof item === 'string') {
      for (const character of item) { const code = character.codePointAt(0)!; if (code >= 0xd800 && code <= 0xdfff) invalid('水印文本必须是有效UTF-16。') }
      return
    }
    if (item === null || typeof item === 'boolean' || typeof item === 'number' && Number.isFinite(item)) return
    if (typeof item !== 'object' || item === null || visiting.has(item) || Object.getOwnPropertySymbols(item).length
      || !Array.isArray(item) && ![Object.prototype, null].includes(Object.getPrototypeOf(item))) invalid('水印必须是有限、无环普通JSON。')
    const properties = Object.getOwnPropertyDescriptors(item)
    if (Object.entries(properties).some(([key, descriptor]) => !(Array.isArray(item) && key === 'length') && (!descriptor.enumerable || !('value' in descriptor)))) invalid()
    if (Array.isArray(item) && (Object.keys(item).length !== item.length || Object.keys(item).some(key => !/^(?:0|[1-9]\d*)$/.test(key) || Number(key) >= item.length))) invalid()
    visiting.add(item)
    for (const [key, child] of Object.entries(item)) { visit(key, depth + 1); visit(child, depth + 1) }
    visiting.delete(item)
  }
  visit(value, 0)
  if (new TextEncoder().encode(JSON.stringify(value)).byteLength > 16 * 1024 * 1024) throw new RangeError('SHEET_WATERMARK_LIMIT: 水印配置与媒体超过16MiB。')
}
function normalizeGeneral(raw: Record<string, unknown>): SheetWatermarkGeneralConfig {
  return { x: number(raw.x, -100_000, 100_000), y: number(raw.y, -100_000, 100_000), repeat: boolean(raw.repeat),
    spacingX: number(raw.spacingX, 0, 100_000), spacingY: number(raw.spacingY, 0, 100_000), rotate: number(raw.rotate, -360_000, 360_000), opacity: number(raw.opacity, 0, 1) }
}
function normalizeFont(raw: Record<string, unknown>): Pick<SheetWatermarkTextConfig, 'fontSize' | 'color' | 'bold' | 'italic' | 'direction'> {
  const direction = raw.direction
  if (direction !== 'ltr' && direction !== 'rtl' && direction !== 'inherit') invalid()
  const color = text(raw.color, 128)
  if (!color.trim() || /[\u0000-\u001f]/.test(color)) invalid('水印颜色无效。')
  return { fontSize: number(raw.fontSize, 1, 512), color, bold: boolean(raw.bold), italic: boolean(raw.italic), direction }
}
/** Validate author data before cloning; decoded bitmaps and browser handles
 * stay with the renderer. Inactive profiles may coexist, as in the fixed DTO. */
export function normalizeSheetWatermark(value: unknown): SheetWatermarkModel {
  finiteJson(value); fields(value, ['version', 'type', 'config'])
  if (value.version !== 1 || !['text', 'image', 'userInfo'].includes(value.type as string)) invalid()
  fields(value.config, ['text', 'image', 'userInfo'])
  const type = value.type as SheetWatermarkType, config: SheetWatermarkModel['config'] = {}
  if (value.config[type] === undefined) invalid('缺少当前水印类型的配置。')
  for (const key of ['text', 'image', 'userInfo'] as const) {
    const raw = value.config[key]
    if (raw === undefined) continue
    const keys = key === 'image' ? ['url', 'width', 'height', 'maintainAspectRatio', 'originRatio', 'resource'] : [...fontKeys, ...(key === 'text' ? ['content'] : ['name', 'email', 'phone', 'uid'])]
    fields(raw, [...generalKeys, ...keys])
    const common = normalizeGeneral(raw)
    if (key === 'image') {
      const url = text(raw.url, 8 * 1024 * 1024), width = number(raw.width, 1, 100_000), height = number(raw.height, 1, 100_000), ratio = number(raw.originRatio, .000001, 1_000_000)
      if (url && !/^(?:https?:\/\/|data:image\/(?:png|jpeg|jpg|gif|bmp|webp);base64,)/i.test(url)) invalid('图片水印来源无效。')
      const maintainAspectRatio = boolean(raw.maintainAspectRatio)
      if (maintainAspectRatio) number(width / ratio, .001, 100_000)
      const resource = raw.resource === undefined ? undefined : normalizeSheetImageResource(raw.resource)
      if (resource && resource.source !== url) invalid('图片水印URL与实际媒体来源不一致。')
      config.image = { ...common, url, width, height, maintainAspectRatio, originRatio: ratio, ...(resource ? { resource } : {}) }
    } else {
      const style = { ...common, ...normalizeFont(raw) }
      if (key === 'text') config.text = { ...style, content: raw.content === undefined ? '' : text(raw.content, 32_768) }
      else config.userInfo = { ...style, name: boolean(raw.name), email: boolean(raw.email), phone: boolean(raw.phone), uid: boolean(raw.uid) }
    }
  }
  return { version: 1, type, config }
}
/** Public addWatermark uses a single profile and the fixed defaults. */
export function createSheetWatermark(type: SheetWatermarkType, config: unknown): SheetWatermarkModel {
  if (!['text', 'image', 'userInfo'].includes(type) || !record(config)) invalid()
  finiteJson(config)
  const defaults = type === 'text' ? SHEET_WATERMARK_TEXT_DEFAULTS : type === 'image' ? SHEET_WATERMARK_IMAGE_DEFAULTS : SHEET_WATERMARK_USER_DEFAULTS
  const profile = { ...defaults, ...cloneModel(config) }
  if (type === 'image' && config.url === undefined && record(config.resource)) Object.assign(profile, { url: config.resource.source })
  return normalizeSheetWatermark({ version: 1, type, config: { [type]: profile } })
}

/** User data is runtime context, never persisted into the author's watermark. */
export function normalizeSheetWatermarkUser(value: unknown): SheetWatermarkUser {
  finiteJson(value); fields(value, ['name', 'email', 'phone', 'uid'])
  const user: SheetWatermarkUser = {}
  for (const key of ['name', 'email', 'phone', 'uid'] as const) if (value[key] !== undefined) user[key] = text(value[key], 32_768)
  return user
}
