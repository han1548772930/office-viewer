import { OfficeSignatureError } from './office-signature-types.ts'

export const OFFICE_SIGNATURE_KEY_BYTE_LIMIT = 8 * 1024 * 1024
/** Decode a locally selected PKCS8 key. Caller owns and clears both buffers;
 * PEM framing never changes the declared cryptographic key format. */
export function officeSignaturePrivateKeyBytes(input: Uint8Array): Uint8Array {
  if (!input.byteLength || input.byteLength > OFFICE_SIGNATURE_KEY_BYTE_LIMIT)
    throw new OfficeSignatureError('SIGNATURE_INVALID_KEY', '私钥文件为空或超过 8 MiB。')
  if (input[0] === 0x30) return input
  const text = new TextDecoder('utf-8', { fatal: true }).decode(input).trim()
  const match = /^-----BEGIN (ENCRYPTED PRIVATE KEY|PRIVATE KEY)-----\s+([A-Za-z0-9+/=\s]+)\s+-----END \1-----$/.exec(text)
  if (!match) throw new OfficeSignatureError('SIGNATURE_INVALID_KEY', '请选择 PKCS8 格式的私钥文件。')
  const encoded = match[2]!.replace(/\s/g, '')
  if (!/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/.test(encoded))
    throw new OfficeSignatureError('SIGNATURE_INVALID_KEY', '私钥 PEM 编码无效。')
  const decoded = atob(encoded), bytes = new Uint8Array(decoded.length)
  for (let index = 0; index < decoded.length; index++) bytes[index] = decoded.charCodeAt(index)
  return bytes
}
