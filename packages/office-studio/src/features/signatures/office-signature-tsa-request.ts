import { OFFICE_TIMESTAMP_BYTE_LIMIT, OfficeSignatureError } from './office-signature-types.ts'
import type { OfficeSignatureArchiveRequest } from './office-signature-types.ts'
import { officeSignatureServiceUrl, readOfficeSignatureResponse } from './office-signature-network.ts'

export const OFFICE_TIMESTAMP_RESPONSE_LIMIT = OFFICE_TIMESTAMP_BYTE_LIMIT + 8 * 1024

export function officeTimestampAuthorityUrl(value: string): string {
  return officeSignatureServiceUrl(value, 'TIMESTAMP')
}

export function normalizeOfficeArchiveRequest(request: OfficeSignatureArchiveRequest): OfficeSignatureArchiveRequest {
  if (!request || typeof request.partName !== 'string' || !request.partName || request.partName.length > 4096) {
    throw new OfficeSignatureError('SIGNATURE_INVALID_INPUT', '请选择一个现有的 Office 签名。')
  }
  return { partName: request.partName, timestampAuthorityUrl: officeTimestampAuthorityUrl(request.timestampAuthorityUrl) }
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
  return readOfficeSignatureResponse(response, Math.min(OFFICE_TIMESTAMP_RESPONSE_LIMIT, budget),
    ['application/timestamp-reply', 'application/timestamp-response', 'application/octet-stream'], 'TIMESTAMP')
}
