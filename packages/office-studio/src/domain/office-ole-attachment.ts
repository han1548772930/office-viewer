/** Original attachment bytes are independent of an editable embedded Unit. */
export const OFFICE_OLE_RESOURCE = 'officeOleAttachments'
export const OFFICE_OLE_PUBLIC_RESOURCE = 'UNIVER_OLE_ATTACHMENT_PLUGIN'
export const OFFICE_OLE_DRAWING = 'officeOleAttachment'
export const OFFICE_OLE_DRAWING_TYPE = 12
export const OFFICE_OLE_MAX_BYTES = 50 * 1024 * 1024
export const OFFICE_NATIVE_EMBED_SOURCE_KEY = 'officeNativeEmbeddedSource'

/** Do not grow the regular-expression stack with multi-megabyte binary parts. */
export function officeOleBase64Size(data: string): number {
  if (data.length % 4 !== 0) return -1
  const padding = data.endsWith('==') ? 2 : data.endsWith('=') ? 1 : 0
  if (/[^A-Za-z0-9+/]/u.test(data.slice(0, data.length - padding))) return -1
  return data.length / 4 * 3 - padding
}

export interface OfficeOleAttachmentRef {
  unitId: string
  mediaId: string
  size: number
  sha256: string
}
export interface OfficeOleFile {
  name: string
  mimeType: string
  size: number
  sha256: string
  dataBase64?: string
  attachment?: OfficeOleAttachmentRef
}
export interface OfficeOleOnlineUnit { unitId: string; type: 1 | 2 }
export interface OfficeOleOccurrence {
  version: 1
  attachmentId?: string
  fileName?: string
  onlineUnit?: OfficeOleOnlineUnit
  status: 'ready' | 'opaque' | 'external-unavailable'
}
export interface OfficeOleResource { version: 1; files: Record<string, OfficeOleFile> }
export type OfficeOleStage = 'reading' | 'uploading' | 'converting' | 'creating' | 'saving'
export class OfficeOleError extends Error {
  readonly code: string
  constructor(code: string, message: string) { super(message); this.code = code; this.name = 'OfficeOleError' }
}
export function oleRecord(value: unknown): Record<string, unknown> | undefined {
  return value !== null && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : undefined
}
function identity(value: unknown): string {
  if (typeof value !== 'string' || !value || value.length > 4096 || /[\u0000-\u001f\u007f]/u.test(value)) {
    throw new OfficeOleError('OLE_INVALID_ID', '附件标识无效。')
  }
  return value
}
export function normalizeOfficeOleFile(value: unknown, expectedId?: string, defaultUnitId?: string): OfficeOleFile {
  const input = oleRecord(value)
  if (!input || typeof input.name !== 'string' || input.name.length > 4096 || typeof input.mimeType !== 'string'
    || !input.mimeType || input.mimeType.length > 256 || /[\u0000-\u001f\u007f]/u.test(input.mimeType)
    || typeof input.sha256 !== 'string' || !/^[a-f0-9]{64}$/u.test(input.sha256)
    || expectedId !== undefined && expectedId !== input.sha256 || !Number.isSafeInteger(input.size)
    || Number(input.size) < 0 || Number(input.size) > OFFICE_OLE_MAX_BYTES) {
    throw new OfficeOleError('OLE_INVALID_FILE', '附件文件记录无效。')
  }
  const file: OfficeOleFile = { name: input.name, mimeType: input.mimeType, sha256: input.sha256, size: Number(input.size) }
  const data = input.dataBase64 ?? input.data
  if (data !== undefined) {
    if (typeof data !== 'string' || data.length !== Math.ceil(file.size / 3) * 4 || officeOleBase64Size(data) !== file.size) {
      throw new OfficeOleError('OLE_INVALID_BYTES', '附件 Base64 或字节长度无效。')
    }
    file.dataBase64 = data
  }
  if (input.attachment !== undefined) {
    const ref = oleRecord(input.attachment)
    const publicRef = ref?.sourceType === 'UUID' && typeof ref.source === 'string'
    if (!ref || (!publicRef && ref.sha256 !== file.sha256) || ref.sha256 !== undefined && ref.sha256 !== file.sha256 || ref.size !== file.size)
      throw new OfficeOleError('OLE_INVALID_REFERENCE', '附件存储引用与文件不一致。')
    file.attachment = { unitId: identity(ref.unitId ?? (publicRef ? defaultUnitId : undefined)),
      mediaId: identity(ref.mediaId ?? (publicRef ? ref.source : undefined)), sha256: file.sha256, size: file.size }
  }
  if (file.dataBase64 === undefined && !file.attachment) throw new OfficeOleError('OLE_MISSING_BYTES', '附件缺少原文件或持久存储引用。')
  return file
}
/** Validated Base64 contains only ASCII characters that JSON does not escape. */
export function officeOleDirectoryEntryBytes(id: string, file: OfficeOleFile): number {
  const header = file.dataBase64 === undefined ? file : { ...file, dataBase64: '' }
  return new TextEncoder().encode(JSON.stringify([id, header])).byteLength + (file.dataBase64?.length ?? 0)
}
export function normalizeOfficeOleResource(value: unknown, defaultUnitId?: string): OfficeOleResource {
  const input = oleRecord(value), raw = input && oleRecord(input.files)
  if (!input || input.version !== undefined && input.version !== 1 || !raw || Object.keys(raw).length > 10000) {
    throw new OfficeOleError('OLE_INVALID_RESOURCE', '附件资源版本或文件目录无效。')
  }
  const files: Record<string, OfficeOleFile> = Object.create(null)
  let bytes = 0, encoded = 24
  for (const [id, value] of Object.entries(raw)) {
    const file = normalizeOfficeOleFile(value, id, defaultUnitId)
    bytes += file.size
    encoded += officeOleDirectoryEntryBytes(id, file)
    if (bytes > OFFICE_OLE_MAX_BYTES || encoded > OFFICE_OLE_MAX_BYTES) throw new OfficeOleError('OLE_RESOURCE_LIMIT', '附件资源超过 50 MiB（含 JSON/Base64）。')
    files[id] = file
  }
  return { version: 1, files }
}
export function readOfficeOleOccurrence(metadata: unknown): OfficeOleOccurrence | undefined {
  const input = oleRecord(oleRecord(metadata)?.[OFFICE_OLE_DRAWING])
  if (!input) return
  if (input.version !== 1 || !['ready', 'opaque', 'external-unavailable'].includes(String(input.status))) {
    throw new OfficeOleError('OLE_INVALID_DRAWING', '附件对象记录无效。')
  }
  const result: OfficeOleOccurrence = { version: 1, status: input.status as OfficeOleOccurrence['status'] }
  if (input.attachmentId !== undefined) {
    if (typeof input.attachmentId !== 'string' || !/^[a-f0-9]{64}$/u.test(input.attachmentId)) throw new OfficeOleError('OLE_INVALID_FILE', '附件文件标识无效。')
    result.attachmentId = input.attachmentId
  }
  if (input.fileName !== undefined) {
    if (typeof input.fileName !== 'string' || input.fileName.length > 4096) throw new OfficeOleError('OLE_INVALID_NAME', '附件名称无效。')
    result.fileName = input.fileName
  }
  if (input.onlineUnit !== undefined) result.onlineUnit = normalizeOfficeOleOnlineUnit(input.onlineUnit)
  return result
}
export function normalizeOfficeOleOnlineUnit(value: unknown): OfficeOleOnlineUnit {
  const input = oleRecord(value)
  if (!input || input.type !== 1 && input.type !== 2) throw new OfficeOleError('OLE_INVALID_UNIT', '转换结果的文档类型无效。')
  return { unitId: identity(input.unitId), type: input.type }
}
export function officeOleOfficeType(mimeType: string): 1 | 2 | undefined {
  if (['application/msword', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', 'application/vnd.ms-word.document.macroenabled.12'].includes(mimeType)) return 1
  if (['application/vnd.ms-excel', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'application/vnd.ms-excel.sheet.macroenabled.12'].includes(mimeType)) return 2
}
export function officeOleNameParts(name: string): { base: string; extension: string } {
  const basename = name.split(/[\\/]/u).at(-1) ?? name, dot = basename.lastIndexOf('.')
  return dot > 0 ? { base: basename.slice(0, dot), extension: basename.slice(dot) } : { base: basename, extension: '' }
}
export function officeOleRename(base: string, extension: string): string {
  const name = base + extension
  if (!base.trim() || Array.from(name).length > 255 || /[\u0000-\u001f\u007f-\u009f\\/:*?"<>|]/u.test(name)
    || name.trimEnd().endsWith('.')) throw new OfficeOleError('OLE_INVALID_NAME', '名称须为 1–255 个字符，不能含控制或路径字符，也不能以点结尾。')
  return name
}
