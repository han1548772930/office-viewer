import { isWasmRecord } from '../../platform/wasm/task-protocol.ts'
import { OfficeSignatureError } from './office-signature-types.ts'

export const OFFICE_EXTERNAL_REFERENCE_COUNT_LIMIT = 32
export const OFFICE_EXTERNAL_REFERENCE_BYTE_LIMIT = 16 * 1024 * 1024
const OFFICE_EXTERNAL_REFERENCE_URI_LIMIT = 4096

export function officeExternalReferenceBytes(value: unknown, representation: 'view' | 'buffer'): number {
  if (value === undefined) return 0
  if (!Array.isArray(value) || value.length > OFFICE_EXTERNAL_REFERENCE_COUNT_LIMIT) {
    throw new OfficeSignatureError('SIGNATURE_INVALID_INPUT', '包外签名引用数量无效。')
  }
  const seen = new Set<string>()
  const encoder = new TextEncoder()
  let size = 0
  for (const entry of value) {
    if (!isWasmRecord(entry)) throw new OfficeSignatureError('SIGNATURE_INVALID_INPUT', '包外签名引用缺少文件。')
    const { uri, bytes } = entry
    if (typeof uri !== 'string' || !uri || uri.length > OFFICE_EXTERNAL_REFERENCE_URI_LIMIT
      || uri.startsWith('/') && !uri.startsWith('//') || /[#\\\p{White_Space}\p{Cc}]/u.test(uri)
      || encoder.encode(uri).byteLength > OFFICE_EXTERNAL_REFERENCE_URI_LIMIT || seen.has(uri)) {
      throw new OfficeSignatureError('SIGNATURE_INVALID_INPUT', '包外签名引用的 URI 无效或重复。')
    }
    seen.add(uri)
    if (representation === 'view' ? !(bytes instanceof Uint8Array && bytes.buffer instanceof ArrayBuffer) : !(bytes instanceof ArrayBuffer)) {
      throw new OfficeSignatureError('SIGNATURE_INVALID_INPUT', '包外签名引用缺少有效文件。')
    }
    size += (bytes as Uint8Array | ArrayBuffer).byteLength
    if (size > OFFICE_EXTERNAL_REFERENCE_BYTE_LIMIT) {
      throw new OfficeSignatureError('SIGNATURE_MEMORY_LIMIT', '包外签名引用文件超过字节预算。')
    }
  }
  return size
}
