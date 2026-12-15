import type { PdfNativeSignatureReport } from './pdf-signature-verification.ts'

/** Host retains the key. Return one DER detached CMS envelope including the signer certificate. */
export type PdfSigner = (request: Readonly<{
  unitId: string
  revision: number
  fileName: string
  content: Blob
  capacity: number
  signal: AbortSignal
}>) => Promise<Readonly<{ cms: Uint8Array; fingerprintSha256: string }>>

export interface PreparedPdfSignature {
  readonly bytes: Uint8Array<ArrayBuffer>
  readonly start: number
}

const capacity = 65_536
const hex = '0123456789ABCDEF'

// Only check the outer DER envelope here. The native verifier checks its contents.
function completeEnvelope(cms: Uint8Array): boolean {
  if (cms[0] !== 0x30 || cms.length < 3) return false
  const length = cms[1]!
  if (length < 128) return length === cms.length - 2
  if (length === 0x81) return cms[2]! >= 128 && cms[2] === cms.length - 3
  // A longer length field cannot fit in the 64 KiB reservation.
  return length === 0x82 && cms.length >= 4 && cms[2] !== 0 && cms[2]! * 256 + cms[3]! === cms.length - 4
}

export function preparedPdfSignature(bytes: Uint8Array<ArrayBuffer>, start: unknown): PreparedPdfSignature {
  if (typeof start !== 'number' || !Number.isSafeInteger(start) || start < 16 || start + capacity * 2 + 2 >= bytes.length
    || bytes[start] !== 60 || bytes[start + capacity * 2 + 1] !== 62
    || !bytes.subarray(start + 1, start + capacity * 2 + 1).every(byte => byte === 48)) {
    throw new TypeError('Invalid PDF signature reservation.')
  }
  return { bytes, start }
}

export async function signPdfReservation({ bytes, start }: PreparedPdfSignature, signer: PdfSigner,
  request: Pick<Parameters<PdfSigner>[0], 'unitId' | 'revision' | 'fileName' | 'signal'>, check: () => void) {
  const end = start + capacity * 2 + 2
  const content = new Blob([bytes.subarray(0, start), bytes.subarray(end)])
  check()
  const { signal } = request
  signal.throwIfAborted()
  const provider = new Promise<Awaited<ReturnType<PdfSigner>>>((resolve, reject) => {
    // A remote signer may not implement cancellation. Always observe its late
    // result, but never let it modify the reservation after ownership is lost.
    const abort = () => reject(signal.reason)
    signal.addEventListener('abort', abort, { once: true })
    try {
      Promise.resolve(signer(Object.freeze({ ...request, content, capacity }))).then(resolve, reject)
        .finally(() => signal.removeEventListener('abort', abort))
    } catch (error) { signal.removeEventListener('abort', abort); reject(error) }
  })
  const { cms, fingerprintSha256 } = await provider
  signal.throwIfAborted()
  check()
  if (!(cms instanceof Uint8Array) || !(cms.buffer instanceof ArrayBuffer) || cms.length < 2 || cms.length > capacity
    || !completeEnvelope(cms) || typeof fingerprintSha256 !== 'string' || !/^[a-f0-9]{64}$/i.test(fingerprintSha256)) {
    throw new TypeError('签署服务必须返回符合长度限制的 DER CMS 和签署证书 SHA-256 指纹。')
  }
  let cursor = start + 1
  for (const byte of new Uint8Array(cms)) {
    bytes[cursor++] = hex.charCodeAt(byte >>> 4)
    bytes[cursor++] = hex.charCodeAt(byte & 15)
  }
  return { file: new File([bytes], request.fileName, { type: 'application/pdf' }), signedBytes: content.size,
    fingerprint: fingerprintSha256.toLowerCase() }
}

export function assertSignedPdf(reports: readonly PdfNativeSignatureReport[], expected: { signedBytes: number; fingerprint: string },
  requirePin: boolean, now = Math.floor(Date.now() / 1000)): void {
  const [report] = reports, cert = report?.certificate
  if (reports.length !== 1 || !report || report.status !== 'valid' || report.fieldName !== 'OfficeSignature'
    || report.subFilter !== 'adbe.pkcs7.detached' || report.signedBytes !== expected.signedBytes
    || !report.currentRevision || !report.digestValid || !report.cryptographicValid || !cert
    || cert.fingerprintSha256 !== expected.fingerprint || !cert.digitalSignatureAllowed || !cert.supportedConstraints
    || report.trust === 'blocked' || report.revocation !== undefined && report.revocation !== 'good'
    || report.authorityRevocation !== undefined && report.authorityRevocation !== 'good'
    || report.timestamp === 'unknown'
    || report.trust === 'authorityPinned' && report.revocation !== undefined && report.authorityRevocation !== 'good'
    || now < cert.notBefore || now > cert.notAfter
    || requirePin && report.trust !== 'pinned' && report.trust !== 'authorityPinned') {
    throw new Error('签署副本未通过签名、覆盖范围或证书校验。')
  }
}
