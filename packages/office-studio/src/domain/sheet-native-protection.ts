import { cloneModel } from './serialization.ts'

export const NATIVE_SHEET_PROTECTION_FLAGS = ['sheet', 'objects', 'scenarios', 'formatCells', 'formatColumns', 'formatRows',
  'insertColumns', 'insertRows', 'insertHyperlinks', 'deleteColumns', 'deleteRows', 'selectLockedCells', 'sort', 'autoFilter',
  'pivotTables', 'selectUnlockedCells', 'content'] as const
export type NativeSheetProtectionFlag = typeof NATIVE_SHEET_PROTECTION_FLAGS[number]
export interface NativeSheetProtection {
  version: 1
  flags: Partial<Record<NativeSheetProtectionFlag, boolean>>
  legacyPasswordHash?: string
  algorithmName?: string
  hashValue?: string
  saltValue?: string
  spinCount?: number
  sourceXml?: string
}

/** Preserve the file's protection credential without treating it as an ACL.
 * No defaults are authored by normalizing an imported absent attribute. */
export function normalizeNativeSheetProtection(value: unknown): NativeSheetProtection {
  const plain = (input: unknown): input is Record<string, unknown> => !!input && typeof input === 'object' && !Array.isArray(input)
    && [Object.prototype, null].includes(Object.getPrototypeOf(input)) && !Object.getOwnPropertySymbols(input).length
    && Object.values(Object.getOwnPropertyDescriptors(input)).every(field => field.enumerable && 'value' in field)
  const invalid = () => new TypeError('原生工作表保护数据无效。')
  if (!plain(value) || value.version !== 1 || !plain(value.flags)
    || Object.keys(value).some(key => !['version', 'flags', 'legacyPasswordHash', 'algorithmName', 'hashValue', 'saltValue', 'spinCount', 'sourceXml'].includes(key))
    || Object.entries(value.flags).some(([key, flag]) => !NATIVE_SHEET_PROTECTION_FLAGS.includes(key as NativeSheetProtectionFlag) || typeof flag !== 'boolean')) throw invalid()
  if (value.legacyPasswordHash !== undefined && (typeof value.legacyPasswordHash !== 'string' || !/^[0-9a-f]{1,4}$/iu.test(value.legacyPasswordHash))) throw invalid()
  if (value.algorithmName !== undefined && (typeof value.algorithmName !== 'string' || !value.algorithmName || value.algorithmName.length > 64 || /[\u0000-\u001f\u007f]/u.test(value.algorithmName))) throw invalid()
  for (const [key, limit] of [['hashValue', 128], ['saltValue', 256]] as const) {
    const text = value[key]
    if (text !== undefined && (typeof text !== 'string' || !text || text.length > limit * 2
      || !/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/u.test(text)
      || text.length / 4 * 3 - (text.endsWith('==') ? 2 : text.endsWith('=') ? 1 : 0) > limit)) throw invalid()
  }
  if (value.spinCount !== undefined && (typeof value.spinCount !== 'number' || !Number.isSafeInteger(value.spinCount) || value.spinCount < 0 || value.spinCount > 10_000_000)) throw invalid()
  if (value.sourceXml !== undefined && (typeof value.sourceXml !== 'string' || !value.sourceXml || value.sourceXml.length > 65536)) throw invalid()
  return cloneModel(value) as unknown as NativeSheetProtection
}

/** ECMA worksheet booleans express restrictions; selection/objects/scenarios
 * default false, formatting and structural operations default true. */
export function nativeSheetRestriction(protection: NativeSheetProtection | undefined, flag: NativeSheetProtectionFlag): boolean {
  if (!protection || protection.flags.sheet !== true) return false
  return protection.flags[flag] ?? !['objects', 'scenarios', 'selectLockedCells', 'selectUnlockedCells', 'content'].includes(flag)
}
