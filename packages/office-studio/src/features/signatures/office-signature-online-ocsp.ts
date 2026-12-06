import { isSignatureWasmInspection } from '../../parser/wasm-modules.ts'
import type { LoadedWasmModule, WriterWasmModule } from '../../parser/wasm-modules.ts'
import { requireIndependentOutput } from '../../platform/wasm/task-protocol.ts'
import type { WasmTaskControl } from '../../platform/wasm/task-protocol.ts'
import type { LocatedOfficeCertificate } from './office-signature-crypto.ts'
import { readOcspEvidence } from './office-signature-evidence.ts'
import type { EvidenceWorkBudget } from './office-signature-evidence.ts'
import { signatureOcspQueryMetadata } from './office-signature-material.ts'
import { officeSignatureServiceUrl, readOfficeSignatureResponse } from './office-signature-network.ts'
import type { LocatedOcspResponse } from './office-signature-ocsp.ts'
import { officeCertificateSerialKey } from './office-signature-revocation.ts'
import { OFFICE_OCSP_COUNT_LIMIT, OFFICE_OCSP_RESPONSE_LIMIT, OfficeSignatureError } from './office-signature-types.ts'
import type { OfficeSignatureEvidenceMetadata } from './office-signature-types.ts'

export const officeOcspResponderUrl = (address: string): string => officeSignatureServiceUrl(address, 'OCSP')

export async function requestOfficeOcsp(address: string, query: Uint8Array<ArrayBuffer>, maximum: number,
  signal: AbortSignal, fetchResponse: typeof fetch = fetch): Promise<{ bytes: Uint8Array<ArrayBuffer>; copies: number }> {
  const url = officeOcspResponderUrl(address)
  signal.throwIfAborted()
  let response: Response
  try {
    response = await fetchResponse(url, {
      method: 'POST', mode: 'cors', credentials: 'omit', cache: 'no-store', redirect: 'error', referrerPolicy: 'no-referrer', signal,
      headers: { 'Content-Type': 'application/ocsp-request', Accept: 'application/ocsp-response' },
      body: query,
    })
  } catch {
    if (signal.aborted) throw new OfficeSignatureError('SIGNATURE_OCSP_TIMEOUT', 'OCSP 查询已超时。')
    throw new OfficeSignatureError('SIGNATURE_OCSP_NETWORK', '无法访问配置的 OCSP 服务。')
  }
  return readOfficeSignatureResponse(response, Math.min(maximum, OFFICE_OCSP_RESPONSE_LIMIT),
    ['application/ocsp-response', 'application/octet-stream'], 'OCSP')
}

export interface OnlineOcspResponse { response: LocatedOcspResponse; receivedAt: number }
interface OcspAssembly { copies: number; bytes: number }

export function loadOnlineOfficeOcsp(writer: LoadedWasmModule<WriterWasmModule>, address: string, context: WasmTaskControl,
  workBudget: EvidenceWorkBudget, account: (metadata: OfficeSignatureEvidenceMetadata) => void, assembly: OcspAssembly) {
  const requests = new Map<string, Promise<OnlineOcspResponse | string>>()
  return (child: LocatedOfficeCertificate, issuer: LocatedOfficeCertificate, retained: number): Promise<OnlineOcspResponse | string> => {
    const issuerNameHash = child.material.info.ocspIdentity?.issuerNames[0]
    const issuerKeyHash = issuer.material.info.ocspIdentity?.publicKeys[0]
    const serialNumber = officeCertificateSerialKey(child.material.info.serialNumber)
    if (!issuerNameHash || !issuerKeyHash || !/^(?:[0-9a-f]{2}){1,20}$/.test(serialNumber)) {
      return Promise.resolve('SIGNATURE_OCSP_IDENTITY: 无法构造证书的 OCSP 查询。')
    }
    const key = `${issuerNameHash}/${issuerKeyHash}/${serialNumber}`
    const existing = requests.get(key)
    if (existing) return existing
    if (requests.size >= OFFICE_OCSP_COUNT_LIMIT) return Promise.resolve('SIGNATURE_OCSP_BUDGET: 已达到单次验证的 OCSP 查询数量上限。')
    const result = (async () => {
      const available = context.budget.maxWorkingBytes - retained - workBudget.cachedBytes
      const maximum = Math.min(context.budget.maxInputBytes, Math.floor((available - 65536 - 1024) / 28), workBudget.remainingBytes, OFFICE_OCSP_RESPONSE_LIMIT)
      if (maximum <= 0) return 'SIGNATURE_OCSP_BUDGET: OCSP 查询没有可用的工作内存。'
      const random = crypto.getRandomValues(new Uint8Array(32))
      const nonce = Array.from(random, byte => byte.toString(16).padStart(2, '0')).join('')
      const queryContext = { ...context, budget: { ...context.budget, maxWorkingBytes: available } }
      const owner = writer.module.create_signature_ocsp_query(queryContext, { issuerNameHash, issuerKeyHash, serialNumber, nonce })
      if (!isSignatureWasmInspection(owner)) throw new OfficeSignatureError('WASM_API_MISSING', 'OCSP 请求缺少所有权接口。')
      let query: Uint8Array<ArrayBuffer>
      try {
        const bytes = owner.copy_material()
        requireIndependentOutput(bytes, writer.memory)
        account(signatureOcspQueryMetadata(owner.metadata(), queryContext, bytes))
        query = new Uint8Array(bytes.buffer as ArrayBuffer, bytes.byteOffset, bytes.byteLength)
      } finally { owner.free() }

      let reply: Awaited<ReturnType<typeof requestOfficeOcsp>>
      try { reply = await requestOfficeOcsp(address, query, maximum, AbortSignal.timeout(10_000)) }
      catch (error) { return error instanceof OfficeSignatureError ? `${error.code}: ${error.message}` : 'SIGNATURE_OCSP_NETWORK: OCSP 回执读取失败。' }
      const receivedAt = Date.now() / 1000
      assembly.copies += reply.copies
      assembly.bytes += reply.bytes.byteLength
      const evidence = await readOcspEvidence(writer, [reply.bytes], context, retained + query.byteLength, account, workBudget)
      const response = evidence.responses[0]
      if (!response) return evidence.problems[0] ?? 'SIGNATURE_INVALID_OCSP: 无法解析 OCSP 回执。'
      const returnedNonce = response.material.info.nonce
      if (returnedNonce !== null && returnedNonce !== nonce) return 'SIGNATURE_OCSP_NONCE: OCSP 回执与本次请求不匹配。'
      workBudget.cachedBytes += evidence.retainedBytes + reply.bytes.byteLength
      return { response, receivedAt }
    })()
    requests.set(key, result)
    return result
  }
}
