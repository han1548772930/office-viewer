import type { CellRange } from './model.ts'
import { normalizeOfficeProtectionCredential, type OfficeProtectionCredential } from './workbook-native-protection.ts'

/** SpreadsheetML protection exceptions, not account/ACL rules. */
export interface NativeSheetEditableRange {
  name: string
  ranges: CellRange[]
  /** Office 2010 x14:protectedRange, preserved on XLSX write. */
  extended?: boolean
  credential?: OfficeProtectionCredential
  securityDescriptors?: string[]
  sourceXml?: string
}

const invalid = () => new TypeError('原生可编辑区域数据无效。')
export const nativeEditableRangeName = (name: string) => name.toLowerCase()

function record(value: unknown, keys: string[]): Record<string, unknown> {
  if (!value || typeof value !== 'object' || ![Object.prototype, null].includes(Object.getPrototypeOf(value))
    || Object.getOwnPropertySymbols(value).length || Object.entries(Object.getOwnPropertyDescriptors(value))
      .some(([key, field]) => !keys.includes(key) || !field.enumerable || !('value' in field))) throw invalid()
  return value as Record<string, unknown>
}

function entries(value: unknown, max: number): unknown[] {
  if (!Array.isArray(value) || value.length > max || Object.getOwnPropertySymbols(value).length) throw invalid()
  const fields = Object.getOwnPropertyDescriptors(value)
  if (Object.keys(fields).length !== value.length + 1) throw invalid()
  return Array.from({ length: value.length }, (_, index) => {
    const item = Object.getOwnPropertyDescriptor(value, index)
    if (!item?.enumerable || !('value' in item)) throw invalid()
    return item.value
  })
}

export function normalizeNativeEditableRanges(value: unknown): NativeSheetEditableRange[] {
  const names = new Set<string>()
  let retainedText = 0
  return entries(value, 1024).map(raw => {
    const item = record(raw, ['name', 'ranges', 'extended', 'credential', 'securityDescriptors', 'sourceXml'])
    const { name, extended, sourceXml } = item
    if (typeof name !== 'string' || !name.trim() || name.length > 255 || /[\u0000-\u001f\u007f]/u.test(name)
      || extended !== undefined && typeof extended !== 'boolean'
      || sourceXml !== undefined && (typeof sourceXml !== 'string' || !sourceXml || sourceXml.length > 65_536)) throw invalid()
    const key = `${extended === true}:${nativeEditableRangeName(name)}`
    if (names.has(key)) throw invalid()
    names.add(key)
    const ranges = entries(item.ranges, 128).map(value => {
      const rect = record(value, ['startRow', 'endRow', 'startCol', 'endCol'])
      const { startRow, endRow, startCol, endCol } = rect as unknown as CellRange
      if (![startRow, endRow, startCol, endCol].every(Number.isSafeInteger) || startRow < 0 || startCol < 0
        || endRow < startRow || endCol < startCol || endRow >= 1_048_576 || endCol >= 16_384) throw invalid()
      return { startRow, endRow, startCol, endCol }
    })
    if (!ranges.length) throw invalid()
    const securityDescriptors = item.securityDescriptors === undefined ? [] : entries(item.securityDescriptors, extended ? 1 : 64).map(value => {
      if (typeof value !== 'string' || value.length > 65_536) throw invalid()
      return value
    })
    const descriptorLength = securityDescriptors.reduce((sum, descriptor) => sum + descriptor.length, 0)
    retainedText += descriptorLength + (sourceXml?.length ?? 0)
    if (descriptorLength > 65_536 || retainedText > 4 * 1024 * 1024) throw invalid()
    return { name, ranges, ...(extended ? { extended } : {}), ...(sourceXml !== undefined ? { sourceXml } : {}),
      ...(securityDescriptors.length ? { securityDescriptors } : {}),
      ...(item.credential === undefined ? {} : { credential: normalizeOfficeProtectionCredential(item.credential) }) }
  })
}

/** A same-name compatibility record must never override the x14 credential. */
export function effectiveNativeEditableRanges(ranges: readonly NativeSheetEditableRange[] = []): NativeSheetEditableRange[] {
  const extendedNames = new Set(ranges.filter(range => range.extended).map(range => nativeEditableRangeName(range.name)))
  return ranges.filter(range => range.extended || !extendedNames.has(nativeEditableRangeName(range.name)))
}

export function hasEditableRangePassword(range: NativeSheetEditableRange): boolean {
  const credential = range.credential
  return !!credential && Object.values(credential).some(value => value !== undefined)
}
