import { OFFICE_TIMESTAMP_BYTE_LIMIT, OfficeSignatureError } from './office-signature-types.ts'

export const OFFICE_TIMESTAMP_RESPONSE_LIMIT = OFFICE_TIMESTAMP_BYTE_LIMIT + 8 * 1024

export function officeTimestampAuthorityUrl(value: string): string {
  if (typeof value === 'string' && value.length <= 2048) {
    try {
      const url = new URL(value)
      if ((url.protocol === 'https:' || url.protocol === 'http:') && !url.username && !url.password && !url.hash) return url.href
    } catch { /* Invalid or relative URL. */ }
  }
  throw new OfficeSignatureError('SIGNATURE_TIMESTAMP_URL', '请输入有效的时间戳服务地址。')
}

export async function requestOfficeTimestamp(address: string, query: Uint8Array<ArrayBuffer>, budget: number,
  fetchResponse: typeof fetch = fetch): Promise<{ bytes: Uint8Array<ArrayBuffer>; copies: number }> {
  const url = officeTimestampAuthorityUrl(address)
  let response: Response
  try {
    response = await fetchResponse(url, {
      method: 'POST', mode: 'cors', credentials: 'omit', cache: 'no-store', redirect: 'error', referrerPolicy: 'no-referrer',
      headers: { 'Content-Type': 'application/timestamp-query', Accept: 'application/timestamp-reply' },
      body: query,
    })
  } catch {
    throw new OfficeSignatureError('SIGNATURE_TIMESTAMP_NETWORK', '无法访问配置的时间戳服务。')
  }
  const maximum = Math.min(OFFICE_TIMESTAMP_RESPONSE_LIMIT, budget)
  const type = response.headers.get('Content-Type')?.split(';', 1)[0]?.trim().toLowerCase()
  if (!response.ok || !response.body || type && !['application/timestamp-reply', 'application/timestamp-response', 'application/octet-stream'].includes(type)) {
    await response.body?.cancel().catch(() => undefined)
    throw new OfficeSignatureError('SIGNATURE_TIMESTAMP_RESPONSE', `时间戳服务未返回有效回执（HTTP ${response.status}）。`)
  }
  const reader = response.body.getReader()
  try {
    if (Number(response.headers.get('Content-Length') ?? 0) > maximum) {
      throw new OfficeSignatureError('SIGNATURE_TIMESTAMP_BUDGET', '时间戳回执超过字节预算。')
    }
    const chunks: Uint8Array[] = []
    let length = 0
    while (true) {
      const part = await reader.read()
      if (part.done) break
      length += part.value.byteLength
      if (length > maximum || chunks.length >= 4096) throw new OfficeSignatureError('SIGNATURE_TIMESTAMP_BUDGET', '时间戳回执超过字节预算。')
      if (part.value.byteLength) chunks.push(part.value)
    }
    if (!length) throw new OfficeSignatureError('SIGNATURE_TIMESTAMP_RESPONSE', '时间戳服务返回空回执。')
    const bytes = new Uint8Array(length)
    let offset = 0
    for (const part of chunks) { bytes.set(part, offset); offset += part.byteLength }
    return { bytes, copies: chunks.length }
  } catch (error) {
    await reader.cancel().catch(() => undefined)
    throw error
  } finally { reader.releaseLock() }
}
