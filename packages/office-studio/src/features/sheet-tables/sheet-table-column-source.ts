import type { SheetTableColumnPublicSource } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'

const dataTypes = ['none', 'string', 'number', 'date', 'bool', 'checkbox', 'list'] as const
const object = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value)
const wellFormed = (value: string): boolean => {
  for (const character of value) { const code = character.codePointAt(0)!; if (code >= 0xd800 && code <= 0xdfff) return false }
  return true
}

/** Fixed public column metadata is JSON, with the same Office sidecar budget.
 * A data type stays separate from cells' actual typed values and formulas. */
export function normalizeSheetTableColumnPublicSource(value: unknown): SheetTableColumnPublicSource {
  const properties = (item: object): void => {
    const prototype = Object.getPrototypeOf(item)
    if (Array.isArray(item) ? prototype !== Array.prototype : prototype !== Object.prototype && prototype !== null) throw new TypeError('表列公开来源必须使用普通JSON原型。')
    if (Object.getOwnPropertySymbols(item).length) throw new TypeError('表列公开来源不能含符号属性。')
    for (const [key, descriptor] of Object.entries(Object.getOwnPropertyDescriptors(item))) {
      if (Array.isArray(item) && key === 'length') continue
      if (!descriptor.enumerable || !('value' in descriptor)) throw new TypeError('表列公开来源只能含可枚举的数据属性。')
    }
  }
  if (object(value)) properties(value)
  if (!object(value) || Object.keys(value).some(key => !['dataType', 'meta', 'style'].includes(key))) throw new TypeError('表列公开来源字段无效。')
  const dataType = dataTypes.find(type => type === value.dataType)
  if (dataType === undefined || !object(value.meta) || !object(value.style)) throw new TypeError('表列公开来源类型、meta或style无效。')
  for (const record of [value, value.meta, value.style]) if ((Object.getPrototypeOf(record) !== Object.prototype && Object.getPrototypeOf(record) !== null)
    || Object.getOwnPropertySymbols(record).length || Object.keys(record).some(key => !wellFormed(key))) throw new TypeError('表列公开来源必须是有效UTF-16的普通JSON对象。')
  const visiting = new Set<object>()
  let work = 0
  const visit = (item: unknown, depth: number): void => {
    if (++work > 100_000 || depth > 32) throw new RangeError('表列公开来源超过结构预算。')
    if (typeof item === 'string') { if (!wellFormed(item)) throw new TypeError('表列公开来源文本必须是有效UTF-16。'); return }
    if (item === null || typeof item === 'boolean' || typeof item === 'number' && Number.isFinite(item)) return
    if (typeof item !== 'object' || item === null || visiting.has(item)
      || !Array.isArray(item) && Object.getPrototypeOf(item) !== Object.prototype && Object.getPrototypeOf(item) !== null) throw new TypeError('表列公开来源必须是有限、无环JSON。')
    properties(item)
    if (Array.isArray(item) && Object.getPrototypeOf(item) !== Array.prototype) throw new TypeError('表列公开来源数组必须使用普通JSON原型。')
    if (Object.getOwnPropertySymbols(item).length || Object.keys(item).some(key => !wellFormed(key))) throw new TypeError('表列公开来源属性名必须是有效UTF-16。')
    if (Array.isArray(item) && (item.length > 100_000 || Object.keys(item).length !== item.length
      || Object.keys(item).some(key => !/^(?:0|[1-9]\d*)$/.test(key) || Number(key) >= item.length))) throw new TypeError('表列公开来源数组必须稠密且不含额外属性。')
    visiting.add(item)
    for (const child of Object.values(item)) visit(child, depth + 1)
    visiting.delete(item)
  }
  // The shared source wrapper is not part of the arbitrary JSON depth.
  properties(value.meta); properties(value.style)
  for (const item of Object.values(value.meta).concat(Object.values(value.style))) visit(item, 0)
  if (new TextEncoder().encode(JSON.stringify(value)).byteLength > 1024 * 1024) throw new RangeError('表列公开来源超过字节预算。')
  return { dataType, meta: cloneModel(value.meta), style: cloneModel(value.style) }
}
