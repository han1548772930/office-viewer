import { normalizeNativeSheetProtection, type NativeSheetProtection } from './sheet-native-protection.ts'

export type OfficeProtectionCredential = Pick<NativeSheetProtection, 'legacyPasswordHash' | 'algorithmName' | 'hashValue' | 'saltValue' | 'spinCount'>
export type NativeWorkbookProtectionTarget = 'structure' | 'windows' | 'revisions'
export interface NativeWorkbookProtection {
  version: 1
  flags: { structure?: boolean; windows?: boolean; revisions?: boolean }
  workbook?: OfficeProtectionCredential
  revisions?: OfficeProtectionCredential
  sourceXml?: string
}
function record(value: unknown): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value) || ![Object.prototype, null].includes(Object.getPrototypeOf(value))
    || Object.getOwnPropertySymbols(value).length || Object.values(Object.getOwnPropertyDescriptors(value)).some(field => !field.enumerable || !('value' in field))) throw new TypeError('工作簿保护必须是普通数据对象。')
  return value as Record<string, unknown>
}
export function normalizeOfficeProtectionCredential(input: unknown): OfficeProtectionCredential {
  const value = record(input)
  if (Object.keys(value).some(key => !['legacyPasswordHash', 'algorithmName', 'hashValue', 'saltValue', 'spinCount'].includes(key))) throw new TypeError('工作簿密码字段无效。')
  const { version: _, flags: __, ...credential } = normalizeNativeSheetProtection({ version: 1, flags: {}, ...value })
  return credential
}
export function normalizeNativeWorkbookProtection(input: unknown): NativeWorkbookProtection {
  const value = record(input), flags = record(value.flags)
  if (value.version !== 1 || Object.keys(value).some(key => !['version', 'flags', 'workbook', 'revisions', 'sourceXml'].includes(key))
    || Object.entries(flags).some(([key, flag]) => !['structure', 'windows', 'revisions'].includes(key) || typeof flag !== 'boolean')) throw new TypeError('工作簿保护标志无效。')
  if (value.sourceXml !== undefined && (typeof value.sourceXml !== 'string' || !value.sourceXml || value.sourceXml.length > 65536)) throw new TypeError('工作簿保护来源无效。')
  return { version: 1, flags: { ...flags }, ...(value.workbook === undefined ? {} : { workbook: normalizeOfficeProtectionCredential(value.workbook) }),
    ...(value.revisions === undefined ? {} : { revisions: normalizeOfficeProtectionCredential(value.revisions) }),
    ...(value.sourceXml === undefined ? {} : { sourceXml: value.sourceXml as string }) }
}
