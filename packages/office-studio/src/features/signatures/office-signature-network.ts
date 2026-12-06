import { OfficeSignatureError } from './office-signature-types.ts'

type SignatureNetworkService = 'OCSP' | 'TIMESTAMP'

export function officeSignatureServiceUrl(value: string, service: SignatureNetworkService): string {
  if (typeof value === 'string' && value.length <= 2048) {
    try {
      const url = new URL(value)
      if ((url.protocol === 'https:' || url.protocol === 'http:') && !url.username && !url.password && !url.hash
        && url.href.length <= 2048) return url.href
    } catch { /* Invalid or relative URL. */ }
  }
  throw new OfficeSignatureError(`SIGNATURE_${service}_URL`, service === 'OCSP' ? '请输入有效的 OCSP 响应地址。' : '请输入有效的时间戳服务地址。')
}

export async function readOfficeSignatureResponse(response: Response, maximum: number,
  mediaTypes: readonly string[], service: SignatureNetworkService): Promise<{ bytes: Uint8Array<ArrayBuffer>; copies: number }> {
  const type = response.headers.get('Content-Type')?.split(';', 1)[0]?.trim().toLowerCase()
  const label = service === 'OCSP' ? 'OCSP 回执' : '时间戳回执'
  if (!response.ok || !response.body || type && !mediaTypes.includes(type)) {
    await response.body?.cancel().catch(() => undefined)
    throw new OfficeSignatureError(`SIGNATURE_${service}_RESPONSE`, `${label}无效（HTTP ${response.status}）。`)
  }
  const reader = response.body.getReader()
  try {
    if (Number(response.headers.get('Content-Length') ?? 0) > maximum) {
      throw new OfficeSignatureError(`SIGNATURE_${service}_BUDGET`, `${label}超过字节预算。`)
    }
    const chunks: Uint8Array[] = []
    let length = 0
    while (true) {
      const part = await reader.read()
      if (part.done) break
      length += part.value.byteLength
      if (length > maximum || chunks.length >= 4096) {
        throw new OfficeSignatureError(`SIGNATURE_${service}_BUDGET`, `${label}超过字节预算。`)
      }
      if (part.value.byteLength) chunks.push(part.value)
    }
    if (!length) throw new OfficeSignatureError(`SIGNATURE_${service}_RESPONSE`, `${label}为空。`)
    const bytes = new Uint8Array(length)
    let offset = 0
    for (const chunk of chunks) {
      bytes.set(chunk, offset)
      offset += chunk.byteLength
    }
    return { bytes, copies: chunks.length }
  } catch (error) {
    await reader.cancel().catch(() => undefined)
    throw error
  } finally { reader.releaseLock() }
}
