import type { DocumentWatermarkModel, DocumentWatermarkRule, DocumentWatermarkScope } from '../../../domain/document-watermark'
import { normalizeSheetWatermark } from '../../sheet-watermark/sheet-watermark-model'
import { normalizeDocumentWatermarkPlacement } from './document-watermark-placement'

export const DOCUMENT_WATERMARK_MAX_RULES = 256
export const DOCUMENT_WATERMARK_MAX_SOURCE_BYTES = 16 * 1024 * 1024
export const DOCUMENT_WATERMARK_MAX_PAGE = 40_000

/** Inspect descriptors before reading extension-supplied values. Undefined is
 * allowed only for optional command-envelope fields, never authored JSON. */
export function assertDocumentWatermarkJson(value: unknown, allowUndefined = false, maximumBytes = DOCUMENT_WATERMARK_MAX_SOURCE_BYTES): void {
  const stack: Array<{ value: unknown; depth: number; exit?: object }> = [{ value, depth: 0 }], active = new WeakSet<object>()
  let bytes = 0
  while (stack.length) {
    const item = stack.pop()!
    if (item.exit) { active.delete(item.exit); continue }
    const current = item.value
    if (item.depth > 64) throw new RangeError('文档水印数据嵌套超过预算。')
    if (typeof current === 'string') {
      if (current.length > maximumBytes - bytes) throw new RangeError('文档水印数据超过来源预算。')
      bytes += new TextEncoder().encode(current).byteLength + 2
    } else if (current === null || typeof current === 'boolean' || typeof current === 'number' && Number.isFinite(current)) bytes += 24
    else if (current === undefined && allowUndefined) bytes += 4
    else if (current && typeof current === 'object') {
      const array = Array.isArray(current), prototype = Object.getPrototypeOf(current), properties = Object.getOwnPropertyDescriptors(current)
      if (Object.getOwnPropertySymbols(current).length || active.has(current)
        || !(array ? prototype === Array.prototype : prototype === Object.prototype || prototype === null)) throw new TypeError('文档水印必须是无循环的普通JSON数据。')
      const names = Object.keys(properties)
      if (array && (names.length !== current.length + 1 || names.some((key, index) => index < current.length ? key !== String(index) : key !== 'length'))) throw new TypeError('文档水印数组不能包含空洞或额外字段。')
      active.add(current); stack.push({ value: undefined, depth: item.depth, exit: current })
      for (const name of names) {
        const property = properties[name]!
        if (!('value' in property) || !property.enumerable && !(array && name === 'length')) throw new TypeError('文档水印不能包含访问器或隐藏字段。')
        if (array && name === 'length') continue
        bytes += name.length + 4
        stack.push({ value: property.value, depth: item.depth + 1 })
      }
    } else throw new TypeError('文档水印不能包含非有限数值、undefined或非JSON值。')
    if (bytes > maximumBytes) throw new RangeError('文档水印数据超过来源预算。')
  }
}

function object(value: unknown, keys: readonly string[]): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value) || ![Object.prototype, null].includes(Object.getPrototypeOf(value))
    || Object.getOwnPropertySymbols(value).length || Object.values(Object.getOwnPropertyDescriptors(value)).some(property => !property.enumerable || !('value' in property))
    || Object.keys(value).some(key => !keys.includes(key))) throw new TypeError('文档水印配置必须是规定字段的普通数据。')
  return value as Record<string, unknown>
}
function identity(value: unknown): string {
  if (typeof value !== 'string' || !value.trim() || value.length > 512 || /[\u0000-\u001f\u007f]/.test(value)) throw new TypeError('文档水印来源标识无效。')
  return value
}
export function normalizeDocumentWatermarkScope(value: unknown): DocumentWatermarkScope {
  const raw = object(value, ['kind', 'sectionId', 'startPage', 'endPage'])
  if (raw.kind === 'document' && Object.keys(raw).length === 1) return { kind: 'document' }
  if (raw.kind === 'section' && Object.keys(raw).length === 2) return { kind: 'section', sectionId: identity(raw.sectionId) }
  if (raw.kind === 'pages' && Object.keys(raw).length === 3 && typeof raw.startPage === 'number' && typeof raw.endPage === 'number'
    && Number.isSafeInteger(raw.startPage) && Number.isSafeInteger(raw.endPage) && raw.startPage >= 1
    && raw.endPage >= raw.startPage && raw.endPage <= DOCUMENT_WATERMARK_MAX_PAGE) return { kind: 'pages', startPage: raw.startPage, endPage: raw.endPage }
  throw new TypeError('文档水印范围无效。')
}
export function normalizeDocumentWatermark(value: unknown): DocumentWatermarkModel {
  assertDocumentWatermarkJson(value)
  const raw = object(value, ['version', 'rules'])
  if (raw.version !== 1 || !Array.isArray(raw.rules) || raw.rules.length > DOCUMENT_WATERMARK_MAX_RULES) throw new RangeError('文档水印版本或对象数量无效。')
  if (Object.getOwnPropertySymbols(raw.rules).length || Object.getOwnPropertyNames(raw.rules).length !== raw.rules.length + 1 || Object.keys(raw.rules).length !== raw.rules.length
    || Object.keys(raw.rules).some((key, index) => key !== String(index))
    || Object.values(Object.getOwnPropertyDescriptors(raw.rules)).some(property => !('value' in property))) throw new TypeError('文档水印对象列表必须是连续的普通数据。')
  const ids = new Set<string>()
  let bytes = 24
  const rules = raw.rules.map((item): DocumentWatermarkRule => {
    const rule = object(item, ['id', 'scope', 'layer', 'watermark', 'headerStories', 'placement']), id = identity(rule.id)
    if (ids.has(id)) throw new TypeError('文档水印对象标识重复。')
    ids.add(id)
    if (rule.layer !== 'behindText' && rule.layer !== 'inFrontOfText') throw new TypeError('文档水印层级无效。')
    let headerStories: DocumentWatermarkRule['headerStories']
    if (rule.headerStories !== undefined) {
      if (!Array.isArray(rule.headerStories) || !rule.headerStories.length || rule.headerStories.length > 3
        || rule.headerStories.some(story => !['header', 'firstPageHeader', 'evenPageHeader'].includes(story))
        || new Set(rule.headerStories).size !== rule.headerStories.length) throw new TypeError('原生水印页眉类型无效。')
      headerStories = [...rule.headerStories] as NonNullable<DocumentWatermarkRule['headerStories']>
    }
    const result: DocumentWatermarkRule = { id, scope: normalizeDocumentWatermarkScope(rule.scope), layer: rule.layer, watermark: normalizeSheetWatermark(rule.watermark),
      ...(headerStories ? { headerStories } : {}), ...(rule.placement === undefined ? {} : { placement: normalizeDocumentWatermarkPlacement(rule.placement) }) }
    bytes += new TextEncoder().encode(JSON.stringify(result)).byteLength + 1
    if (bytes > DOCUMENT_WATERMARK_MAX_SOURCE_BYTES) throw new RangeError('文档水印来源超过16MiB预算。')
    return result
  })
  const result: DocumentWatermarkModel = { version: 1, rules }
  if (new TextEncoder().encode(JSON.stringify(result)).byteLength > DOCUMENT_WATERMARK_MAX_SOURCE_BYTES) throw new RangeError('文档水印来源超过16MiB预算。')
  return result
}
export function assertDocumentWatermarkSections(value: DocumentWatermarkModel, sectionIds: readonly string[]): void {
  const sections = new Set(sectionIds)
  if (value.rules.some(rule => rule.scope.kind === 'section' && !sections.has(rule.scope.sectionId))) throw new RangeError('文档水印所属节不存在。')
}
