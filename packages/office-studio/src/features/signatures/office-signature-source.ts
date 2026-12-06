import type { DocumentModel, WorkbookModel } from '../../domain/model.ts'
import { OfficeSignatureError } from './office-signature-types.ts'

export interface OfficeNativeSignatureInfo {
  version: 1
  partNames: string[]
  graphErrors: string[]
}
/** Public, versioned file provenance. It contains no key, CryptoKey, Worker,
 * verification cache or trusted-model assertion. Export reparses the package. */
export interface OfficeSignedPackageSource extends OfficeNativeSignatureInfo {
  format: 'docx' | 'xlsx' | 'xlsb'
  packageBase64: string
  packageSha256: string
}
export const OFFICE_SIGNATURE_SOURCE_BYTE_LIMIT = 128 * 1024 * 1024
const record = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)
const partName = (value: unknown): value is string => typeof value === 'string' && value.length > 0 && value.length <= 4096
  && !/[\\:?#\u0000-\u001f\u007f]/.test(value) && !value.startsWith('/') && !value.endsWith('/')
  && value.split('/').every(segment => segment && segment !== '.' && segment !== '..')
export function normalizeOfficeNativeSignatureInfo(value: unknown): OfficeNativeSignatureInfo {
  if (!record(value) || value.version !== 1 || !Array.isArray(value.partNames) || value.partNames.length > 32
    || !value.partNames.every(partName) || new Set(value.partNames).size !== value.partNames.length
    || !Array.isArray(value.graphErrors) || value.graphErrors.length > 65536
    || !value.graphErrors.every(error => typeof error === 'string' && error.length <= 8192)) {
    throw new OfficeSignatureError('SIGNATURE_INVALID_SOURCE', 'Office 原生签名来源结构无效。')
  }
  return { version: 1, partNames: [...value.partNames], graphErrors: [...value.graphErrors] }
}
export function normalizeOfficeSignedPackageSource(value: unknown, maximum = OFFICE_SIGNATURE_SOURCE_BYTE_LIMIT): OfficeSignedPackageSource {
  const info = normalizeOfficeNativeSignatureInfo(value)
  if (!record(value) || !['docx', 'xlsx', 'xlsb'].includes(String(value.format))
    || typeof value.packageSha256 !== 'string' || !/^[0-9a-f]{64}$/.test(value.packageSha256)
    || typeof value.packageBase64 !== 'string' || !value.packageBase64.length
    || value.packageBase64.length > Math.ceil(maximum / 3) * 4 || value.packageBase64.length % 4
    || !/^[A-Za-z0-9+/]*={0,2}$/.test(value.packageBase64)) {
    throw new OfficeSignatureError('SIGNATURE_INVALID_SOURCE', 'Office 签名原包缺失、损坏或超过预算。')
  }
  return { ...info, format: value.format as OfficeSignedPackageSource['format'], packageBase64: value.packageBase64, packageSha256: value.packageSha256 }
}
export function hasOfficeSignatures(model: WorkbookModel | DocumentModel): boolean {
  return !!model.nativeSignature && (model.nativeSignature.partNames.length > 0 || model.nativeSignature.graphErrors.length > 0)
}
export function officeSignatureSourcesEqual(left: OfficeSignedPackageSource | undefined, right: OfficeSignedPackageSource | undefined): boolean {
  return left === right || !!left && !!right && left.version === right.version && left.format === right.format
    && left.packageSha256 === right.packageSha256 && left.packageBase64 === right.packageBase64
    && JSON.stringify(left.partNames) === JSON.stringify(right.partNames) && JSON.stringify(left.graphErrors) === JSON.stringify(right.graphErrors)
}
export function officePackageBase64(bytes: Uint8Array): string {
  const chunks: string[] = []
  for (let offset = 0; offset < bytes.byteLength; offset += 24576) {
    const end = Math.min(bytes.byteLength, offset + 24576), characters: string[] = []
    for (let index = offset; index < end; index++) characters.push(String.fromCharCode(bytes[index]!))
    chunks.push(btoa(characters.join('')))
  }
  return chunks.join('')
}
export function officePackageBytes(raw: OfficeSignedPackageSource, maximum = OFFICE_SIGNATURE_SOURCE_BYTE_LIMIT): Uint8Array<ArrayBuffer> {
  const source = normalizeOfficeSignedPackageSource(raw, maximum), encoded = source.packageBase64
  const padding = encoded.endsWith('==') ? 2 : encoded.endsWith('=') ? 1 : 0
  const size = encoded.length / 4 * 3 - padding
  if (size <= 0 || size > maximum) throw new OfficeSignatureError('SIGNATURE_MEMORY_LIMIT', 'Office 签名原包超过文件预算。')
  const bytes = new Uint8Array(size)
  for (let offset = 0, output = 0; offset < encoded.length; offset += 32768) {
    const decoded = atob(encoded.slice(offset, offset + 32768))
    for (let index = 0; index < decoded.length; index++) bytes[output++] = decoded.charCodeAt(index)
  }
  return bytes
}
export async function officePackageSha256(bytes: Uint8Array): Promise<string> {
  if (!globalThis.crypto?.subtle) throw new OfficeSignatureError('SIGNATURE_PLATFORM_UNAVAILABLE', '此环境无法检查 Office 签名原包摘要。')
  const digest = new Uint8Array(await crypto.subtle.digest('SHA-256', new Uint8Array(bytes.buffer as ArrayBuffer, bytes.byteOffset, bytes.byteLength)))
  return Array.from(digest, byte => byte.toString(16).padStart(2, '0')).join('')
}
export async function retainOfficeSignedPackage(model: WorkbookModel | DocumentModel, bytes: Uint8Array, format: string, info: OfficeNativeSignatureInfo,
  maximum = OFFICE_SIGNATURE_SOURCE_BYTE_LIMIT): Promise<void> {
  if (!['docx', 'xlsx', 'xlsb'].includes(format) || bytes.byteLength > maximum) throw new OfficeSignatureError('SIGNATURE_MEMORY_LIMIT', 'Office 签名原包格式或预算无效。')
  model.nativeSignature = normalizeOfficeSignedPackageSource({ ...info, format, packageBase64: officePackageBase64(bytes),
    packageSha256: await officePackageSha256(bytes) }, maximum)
}

/** These are derived/session values already separated from author input by the
 * workbook formula and document layout contracts. No source XML, style,
 * permission, relationship, custom author metadata or formula is discarded. */
export function officeSignatureAuthorData(model: WorkbookModel | DocumentModel): string {
  const visit = (value: unknown, path: string[]): unknown => {
    if (Array.isArray(value)) return value.map(item => visit(item, path))
    if (!record(value)) return value
    const output: Record<string, unknown> = {}
    const cell = path.length === 3 && path[0] === 'sheets' && path[1] === 'cells'
    const formula = cell && typeof value.formula === 'string' && value.formula.length > 0
    for (const key of Object.keys(value).sort()) {
      if (!path.length && ['nativeSignature', 'id', 'name', 'modified', 'diagnostics', 'wordCount', 'activeSheetId'].includes(key)) continue
      // Collaboration gives empty comment collections an explicit wire owner.
      if (path.length === 1 && path[0] === 'sheets' && key === 'cellThreads' && Array.isArray(value[key]) && !value[key].length) continue
      if (model.kind === 'document' && path.length === 1 && path[0] === 'metadata' && key === 'documentZoomRatio') continue
      if (formula && ['value', 'display', 'cachedDataType', 'dataType'].includes(key)) continue
      output[key] = visit(value[key], [...path, key])
    }
    return model.kind === 'document' && path.length === 1 && path[0] === 'metadata' && !Object.keys(output).length ? undefined : output
  }
  return JSON.stringify(visit(model, []))
}
export function officeSignatureContentEquivalent(left: WorkbookModel | DocumentModel, right: WorkbookModel | DocumentModel): boolean {
  return left.kind === right.kind && officeSignatureAuthorData(left) === officeSignatureAuthorData(right)
}
