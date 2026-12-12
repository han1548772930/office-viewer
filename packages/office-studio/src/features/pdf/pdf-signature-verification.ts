import { isUnsignedCount, isWasmRecord, WasmProtocolError } from '../../platform/wasm/task-protocol.ts'
import { verifyOfficeSignatureKey } from '../signatures/office-signature-crypto.ts'
import { OfficeSignatureError, type OfficeCertificateVerificationAlgorithm, type OfficeSignatureByteSpan } from '../signatures/office-signature-types.ts'

export interface PdfSignerCertificate {
  readonly fingerprintSha256: string
  /** UTC seconds since the Unix epoch. */
  readonly notBefore: number
  readonly notAfter: number
  readonly digitalSignatureAllowed: boolean
  readonly supportedConstraints: boolean
}

function signerCertificate(value: unknown): value is PdfSignerCertificate {
  return isWasmRecord(value) && typeof value.fingerprintSha256 === 'string' && /^[a-f0-9]{64}$/.test(value.fingerprintSha256)
    && isUnsignedCount(value.notBefore) && isUnsignedCount(value.notAfter) && value.notAfter <= 253402300799
    && value.notBefore <= value.notAfter && typeof value.digitalSignatureAllowed === 'boolean' && typeof value.supportedConstraints === 'boolean'
}

export interface PdfNativeSignatureReport {
  readonly certificate?: PdfSignerCertificate
  readonly id: string
  readonly fieldName: string | null
  readonly signerName: string | null
  readonly certSubject: string | null
  readonly certIssuer: string | null
  readonly subFilter: string | null
  readonly signingTime: string | null
  readonly status: 'valid' | 'modified' | 'invalid' | 'unsupported'
  readonly digestValid: boolean | null
  readonly cryptographicValid: boolean | null
  readonly trust: 'pinned' | 'untrusted' | 'invalid' | 'unsupported' | 'notEvaluated'
  /** Bytes included in the digest, excluding the reserved Contents token. */
  readonly signedBytes: number | null
  readonly currentRevision: boolean
  readonly detail: string
}

const MAX_PDF_SIGNATURES = 32
type Metadata = Omit<PdfNativeSignatureReport, 'status' | 'cryptographicValid' | 'trust'>
type RecordStatus = Exclude<PdfNativeSignatureReport['status'], 'valid'> | 'pending'

function isMetadata(value: unknown, sourceBytes: number): value is Metadata & Record<string, unknown> {
  return isWasmRecord(value)
    && typeof value.id === 'string' && value.id.length > 0 && value.id.length <= 128
    && ['fieldName', 'signerName', 'certSubject', 'certIssuer', 'subFilter', 'signingTime'].every(field =>
      value[field] === null || typeof value[field] === 'string' && value[field].length <= 8192)
    && (value.digestValid === null || typeof value.digestValid === 'boolean')
    && (value.signedBytes === null || isUnsignedCount(value.signedBytes) && value.signedBytes > 0 && value.signedBytes <= sourceBytes)
    && typeof value.currentRevision === 'boolean' && (!value.currentRevision || value.signedBytes !== null)
    && typeof value.detail === 'string' && value.detail.length <= 4096
}

function isReport(value: unknown, sourceBytes: number): value is PdfNativeSignatureReport {
  return isMetadata(value, sourceBytes)
    && (value.status === 'valid' || value.status === 'modified' || value.status === 'invalid' || value.status === 'unsupported')
    && (value.cryptographicValid === null || typeof value.cryptographicValid === 'boolean')
    && (value.certificate === undefined || signerCertificate(value.certificate))
    // A Worker may supply proof, never a host trust decision.
    && (value.trust === 'untrusted' || value.trust === 'invalid' || value.trust === 'unsupported' || value.trust === 'notEvaluated')
    && (value.status !== 'valid' || value.digestValid === true && value.cryptographicValid === true && value.currentRevision)
    && (value.cryptographicValid !== true || value.digestValid === true)
}

export function isPdfNativeSignatureReports(value: unknown, sourceBytes: number): value is readonly PdfNativeSignatureReport[] {
  return Array.isArray(value) && value.length <= MAX_PDF_SIGNATURES && value.every(entry => isReport(entry, sourceBytes))
    && new Set(value.map(entry => entry.id)).size === value.length
}

function span(value: unknown, limit: number, maximum: number): value is OfficeSignatureByteSpan {
  return isWasmRecord(value) && isUnsignedCount(value.byteOffset) && isUnsignedCount(value.byteLength)
    && value.byteLength > 0 && value.byteLength <= maximum && value.byteOffset <= limit - value.byteLength
}

function algorithm(value: unknown): value is OfficeCertificateVerificationAlgorithm {
  return isWasmRecord(value)
    && (value.name === 'RSASSA-PKCS1-v1_5' || value.name === 'RSA-PSS' || value.name === 'ECDSA')
    && ['SHA-1', 'SHA-224', 'SHA-256', 'SHA-384', 'SHA-512'].some(hash => hash === value.hash)
    && (value.name === 'RSA-PSS' ? isUnsignedCount(value.saltLength) && value.saltLength <= 16_384 : value.saltLength === null)
    && (value.maskHash === null || ['SHA-1', 'SHA-224', 'SHA-256', 'SHA-384', 'SHA-512'].some(hash => hash === value.maskHash))
}

function invalidResult(): WasmProtocolError {
  return new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'Invalid native PDF signature verification material.')
}

/** Completes signer-key proof in the Worker. Embedded certificates do not
 * establish trust without a separately configured trust anchor. */
export async function verifyNativePdfSignatureRecords(
  records: unknown, bytes: Uint8Array<ArrayBuffer>, sourceBytes: number, crypto?: SubtleCrypto,
): Promise<readonly PdfNativeSignatureReport[]> {
  if (!Array.isArray(records) || records.length > MAX_PDF_SIGNATURES) throw invalidResult()
  const output: PdfNativeSignatureReport[] = []
  const ids = new Set<string>()
  let consumed = 0
  for (const raw of records) {
    if (!isMetadata(raw, sourceBytes) || ids.has(raw.id)) throw invalidResult()
    ids.add(raw.id)
    const { id, fieldName, signerName, certSubject, certIssuer, subFilter, signingTime, digestValid, signedBytes, currentRevision, detail } = raw
    const base = { id, fieldName, signerName, certSubject, certIssuer, subFilter, signingTime, digestValid, signedBytes, currentRevision, detail }
    const status = raw.status as RecordStatus
    if (status === 'modified' || status === 'invalid' || status === 'unsupported') {
      if (raw.proof !== null || status === 'modified' && digestValid !== false) throw invalidResult()
      output.push({ ...base, status, trust: 'notEvaluated', cryptographicValid: null })
      continue
    }
    const proof = raw.proof
    if (status !== 'pending' || digestValid !== true || signedBytes === null || !isWasmRecord(proof)
      || !algorithm(proof.algorithm) || typeof proof.publicKeyAlgorithm !== 'string' || proof.publicKeyAlgorithm.length > 256
      || proof.namedCurve !== null && (typeof proof.namedCurve !== 'string' || proof.namedCurve.length > 256)
      || !span(proof.publicKey, bytes.length, 256 * 1024) || !span(proof.signature, bytes.length, 16 * 1024)
      || !span(proof.signedAttributes, bytes.length, 64 * 1024 + 8)
      || proof.publicKey.byteOffset !== consumed
      || proof.signature.byteOffset !== proof.publicKey.byteOffset + proof.publicKey.byteLength
      || proof.signedAttributes.byteOffset !== proof.signature.byteOffset + proof.signature.byteLength) {
      throw invalidResult()
    }
    if (proof.fingerprintSha256 !== undefined) {
      if (!signerCertificate(proof)) throw invalidResult()
      const { fingerprintSha256, notBefore, notAfter, digitalSignatureAllowed, supportedConstraints } = proof
      Object.assign(base, { certificate: { fingerprintSha256, notBefore, notAfter, digitalSignatureAllowed, supportedConstraints } })
    }
    consumed = proof.signedAttributes.byteOffset + proof.signedAttributes.byteLength
    const data = (span: OfficeSignatureByteSpan) => bytes.subarray(span.byteOffset, span.byteOffset + span.byteLength)
    if (!crypto) {
      output.push({ ...base, status: 'unsupported', trust: 'notEvaluated', cryptographicValid: null, detail: 'WebCrypto signature verification is unavailable.' })
      continue
    }
    try {
      const valid = await verifyOfficeSignatureKey(crypto, { publicKeyAlgorithm: proof.publicKeyAlgorithm, namedCurve: proof.namedCurve },
        proof.algorithm, data(proof.publicKey), data(proof.signature), data(proof.signedAttributes))
      output.push({
        ...base, status: valid ? currentRevision ? 'valid' : 'modified' : 'invalid',
        trust: valid ? 'untrusted' : 'notEvaluated', cryptographicValid: valid,
        detail: valid ? currentRevision ? '' : 'A later PDF revision is outside the signature.'
          : 'The CMS signature does not match the signer certificate.',
      })
    } catch (error) {
      if (error instanceof OfficeSignatureError || error instanceof DOMException && error.name === 'NotSupportedError') {
        output.push({ ...base, status: 'unsupported', trust: 'unsupported', cryptographicValid: null,
          detail: 'The signer key or signature algorithm is unsupported.' })
      } else {
        output.push({ ...base, status: 'invalid', trust: 'notEvaluated', cryptographicValid: false,
          detail: 'The CMS signer key or proof could not be verified.' })
      }
    }
  }
  if (consumed !== bytes.length) throw invalidResult()
  return output
}

/** Evaluate an explicitly pinned end-entity DER certificate, separately from
 * CMS verification. This does not claim CA path, timestamp or revocation validation. */
export function applyPdfSignerPins(reports: readonly PdfNativeSignatureReport[], pins: readonly string[],
  now = Math.floor(Date.now() / 1000)): readonly PdfNativeSignatureReport[] {
  return reports.map(report => {
    const cert = report.certificate
    if (report.cryptographicValid !== true || report.digestValid !== true || !cert || !pins.includes(cert.fingerprintSha256)) return report
    const trust = !cert.digitalSignatureAllowed || !(now >= cert.notBefore && now <= cert.notAfter) ? 'invalid'
      : cert.supportedConstraints ? 'pinned' : 'unsupported'
    return { ...report, trust }
  })
}
