import { isUnsignedCount, isWasmRecord, WasmProtocolError } from '../../platform/wasm/task-protocol.ts'
import { isOfficeCertificateMaterial } from '../signatures/office-signature-material.ts'
import { certificateChain, sameMaterialBytes, verifyOfficeSignatureKey, type LocatedOfficeCertificate } from '../signatures/office-signature-crypto.ts'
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
  readonly signatureSha256?: string
  readonly timestamp?: 'verified' | 'unknown'
  readonly verifiedAtMs?: number
  readonly revocation?: 'good' | 'revoked' | 'unknown'
  readonly authorityRevocation?: 'good' | 'revoked' | 'unknown'
  readonly certificate?: PdfSignerCertificate
  /** Issuer proof is evaluated against the host's configured pins before publication. */
  readonly authorityFingerprint?: string
  /** Verified issuer path between the signing certificate and the pinned root. */
  readonly intermediateFingerprints?: readonly string[]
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
  readonly trust: 'pinned' | 'authorityPinned' | 'blocked' | 'untrusted' | 'invalid' | 'unsupported' | 'notEvaluated'
  /** Bytes included in the digest, excluding the reserved Contents token. */
  readonly signedBytes: number | null
  readonly currentRevision: boolean
  readonly detail: string
}

const MAX_PDF_SIGNATURES = 32

/** A configured host verifies its timestamp evidence against this signature value (UTC milliseconds). */
export type PdfTimestampProvider = (request: Readonly<{
  id: string; signatureSha256: string; fingerprintSha256: string; signal: AbortSignal
}>) => Promise<Readonly<{ signatureSha256: string; fingerprintSha256: string; generatedAtMs: number }> | null>

export async function checkPdfTimestamps(reports: readonly PdfNativeSignatureReport[], provider: PdfTimestampProvider | undefined,
  signal: AbortSignal, check: () => void): Promise<readonly PdfNativeSignatureReport[]> {
  if (!provider) return reports
  const checked: PdfNativeSignatureReport[] = []
  for (const report of reports) {
    check()
    signal.throwIfAborted()
    const { certificate, signatureSha256, id } = report
    if (!certificate || !signatureSha256 || !report.cryptographicValid || !report.digestValid || report.trust === 'blocked') {
      checked.push({ ...report, timestamp: 'unknown' })
      continue
    }
    const { fingerprintSha256 } = certificate
    let cancel!: () => void
    const aborted = new Promise<never>((_, reject) => {
      cancel = () => reject(signal.reason)
      signal.addEventListener('abort', cancel, { once: true })
    })
    try {
      const result = await Promise.race([aborted, Promise.resolve().then(() => {
        signal.throwIfAborted()
        return provider(Object.freeze({ id, signatureSha256, fingerprintSha256, signal }))
      })])
      const time = result?.generatedAtMs
      if (result && result.signatureSha256 === signatureSha256 && result.fingerprintSha256 === fingerprintSha256
        && typeof time === 'number' && Number.isSafeInteger(time) && time <= Date.now()
        && time >= certificate.notBefore * 1000 && time < (certificate.notAfter + 1) * 1000) {
        checked.push({ ...report, timestamp: 'verified', verifiedAtMs: time })
      } else checked.push({ ...report, timestamp: 'unknown' })
    } catch {
      signal.throwIfAborted()
      checked.push({ ...report, timestamp: 'unknown' })
    } finally {
      signal.removeEventListener('abort', cancel)
    }
    signal.throwIfAborted()
    check()
  }
  return checked
}

/** The host verifies issuer evidence for this exact certificate. Times are UTC epoch seconds. */
export type PdfRevocationProvider = (request: Readonly<{ fingerprintSha256: string; signal: AbortSignal }>) =>
  Promise<Readonly<{ fingerprintSha256: string; status: 'good' | 'revoked' | 'unknown'; thisUpdate: number; nextUpdate: number }>>

export async function checkPdfRevocation(reports: readonly PdfNativeSignatureReport[],
  provider: PdfRevocationProvider | undefined, signal: AbortSignal, check: () => void): Promise<readonly PdfNativeSignatureReport[]> {
  if (!provider) return reports
  const results = new Map<string, Awaited<ReturnType<PdfRevocationProvider>>>()
  const required = new Set<string>()
  for (const report of reports) {
    const key = report.certificate?.fingerprintSha256
    if (!key || !report.cryptographicValid || !report.digestValid || report.trust === 'blocked') continue
    required.add(key)
    if (report.trust === 'authorityPinned' && report.authorityFingerprint) {
      for (const issuer of report.intermediateFingerprints ?? []) required.add(issuer)
      required.add(report.authorityFingerprint)
    }
  }
  for (const key of required) {
    check()
    signal.throwIfAborted()
    let rejectAbort: () => void = () => {}
    const aborted = new Promise<never>((_, reject) => {
      rejectAbort = () => reject(signal.reason)
      signal.addEventListener('abort', rejectAbort, { once: true })
    })
    try {
      const response = await Promise.race([provider(Object.freeze({ fingerprintSha256: key, signal })), aborted])
      const result = { ...response }
      if (result?.fingerprintSha256 === key && (result.status === 'good' || result.status === 'revoked')
        && Number.isSafeInteger(result.thisUpdate) && Number.isSafeInteger(result.nextUpdate)) {
        results.set(key, result)
      }
    } catch {
      signal.throwIfAborted()
    } finally {
      signal.removeEventListener('abort', rejectAbort)
    }
    check()
  }
  signal.throwIfAborted()
  const now = Math.floor(Date.now() / 1000)
  function lookup(key: string | undefined) {
    const result = results.get(key ?? '')
    return result && result.thisUpdate >= 0 && result.thisUpdate <= now && result.nextUpdate > now
      ? result.status : 'unknown'
  }
  return reports.map(report => {
    const revocation = lookup(report.certificate?.fingerprintSha256)
    const issuers = [...(report.intermediateFingerprints ?? []), report.authorityFingerprint].map(lookup)
    const authorityRevocation = report.trust !== 'authorityPinned' ? undefined
      : issuers.includes('revoked') ? 'revoked' as const : issuers.includes('unknown') ? 'unknown' as const : 'good' as const
    const trust = revocation === 'revoked' || authorityRevocation === 'revoked' ? 'blocked' : report.trust
    return { ...report, revocation, trust, ...(authorityRevocation && { authorityRevocation }) }
  })
}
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
    && (value.authorityFingerprint === undefined || typeof value.authorityFingerprint === 'string'
      && /^[a-f0-9]{64}$/.test(value.authorityFingerprint) && value.certificate !== undefined
      && value.authorityFingerprint !== value.certificate.fingerprintSha256 && value.cryptographicValid === true && value.trust === 'untrusted')
    // A Worker may supply proof, never a host trust decision.
    && value.timestamp === undefined && value.verifiedAtMs === undefined
    && (value.signatureSha256 === undefined || typeof value.signatureSha256 === 'string'
      && /^[a-f0-9]{64}$/.test(value.signatureSha256) && value.cryptographicValid === true)
    && (value.intermediateFingerprints === undefined || value.authorityFingerprint !== undefined
      && Array.isArray(value.intermediateFingerprints) && value.intermediateFingerprints.length <= 30
      && new Set(value.intermediateFingerprints).size === value.intermediateFingerprints.length
      && value.intermediateFingerprints.every(key => typeof key === 'string' && /^[a-f0-9]{64}$/.test(key)
        && key !== value.authorityFingerprint && signerCertificate(value.certificate) && key !== value.certificate.fingerprintSha256))
    && value.revocation === undefined && value.authorityRevocation === undefined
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

export function pdfCertificatePins(value: unknown): readonly string[] {
  if (value === undefined) return []
  if (!Array.isArray(value) || value.length > 32 || Array.from(value).some(pin => typeof pin !== 'string' || !/^[a-f0-9]{64}$/i.test(pin))) {
    throw new TypeError('PDF 证书需要最多 32 个 SHA-256 十六进制指纹。')
  }
  return Object.freeze([...new Set<string>(value.map(pin => pin.toLowerCase()))])
}

function readCertificates(value: unknown, bytes: Uint8Array<ArrayBuffer>, start: number, signer: PdfSignerCertificate,
  key: Uint8Array, keyAlgorithm: string, curve: string | null): { certificates: LocatedOfficeCertificate[]; end: number } {
  if (!Array.isArray(value) || !value.length || value.length > 32) throw invalidResult()
  const certificates: LocatedOfficeCertificate[] = []
  let end = start
  const seen = new Set<string>()
  for (const material of value) {
    if (!isOfficeCertificateMaterial(material, bytes.length) || seen.has(material.info.fingerprintSha256)) throw invalidResult()
    seen.add(material.info.fingerprintSha256)
    for (const part of [...material.ecdsaSignatures.map(item => item.bytes), material.der, material.publicKey,
      material.signedCertificate, material.certificateSignature, material.subjectName, material.issuerName]) {
      if (!part || part.byteOffset !== end || !part.byteLength) throw invalidResult()
      end += part.byteLength
    }
    certificates.push({ material, bytes })
  }
  const { info, publicKey } = certificates[0]!.material
  if (info.fingerprintSha256 !== signer.fingerprintSha256 || info.publicKeyAlgorithm !== keyAlgorithm || info.namedCurve !== curve
    || info.notBefore !== signer.notBefore || info.notAfter !== signer.notAfter || info.digitalSignatureAllowed !== signer.digitalSignatureAllowed
    || !sameMaterialBytes(bytes.subarray(publicKey.byteOffset, publicKey.byteOffset + publicKey.byteLength), key)) throw invalidResult()
  return { certificates, end }
}

/** Completes signer-key proof in the Worker. Embedded certificates do not
 * establish trust without a separately configured trust anchor. */
export async function verifyNativePdfSignatureRecords(
  records: unknown, bytes: Uint8Array<ArrayBuffer>, sourceBytes: number, crypto?: SubtleCrypto,
  authorityPins: readonly string[] = [],
): Promise<readonly PdfNativeSignatureReport[]> {
  if (!Array.isArray(records) || records.length > MAX_PDF_SIGNATURES) throw invalidResult()
  const authorities = new Set(pdfCertificatePins(authorityPins))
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
    let certificates: LocatedOfficeCertificate[] = []
    if (proof.certificates !== undefined) {
      if (!signerCertificate(proof)) throw invalidResult()
      const chain = readCertificates(proof.certificates, bytes, consumed, proof, data(proof.publicKey), proof.publicKeyAlgorithm, proof.namedCurve)
      consumed = chain.end
      certificates = chain.certificates
    }
    if (!crypto) {
      output.push({ ...base, status: 'unsupported', trust: 'notEvaluated', cryptographicValid: null, detail: 'WebCrypto signature verification is unavailable.' })
      continue
    }
    try {
      const valid = await verifyOfficeSignatureKey(crypto, { publicKeyAlgorithm: proof.publicKeyAlgorithm, namedCurve: proof.namedCurve },
        proof.algorithm, data(proof.publicKey), data(proof.signature), data(proof.signedAttributes))
      if (valid) {
        const digest = await crypto.digest('SHA-256', data(proof.signature))
        Object.assign(base, { signatureSha256: Array.from(new Uint8Array(digest), byte => byte.toString(16).padStart(2, '0')).join('') })
      }
      if (valid && authorities.size && certificates.length > 1) {
        const roots = certificates.slice(1).filter(({ material: { info } }) =>
          info.isCa && info.certificateSigningAllowed && authorities.has(info.fingerprintSha256))
        if (roots.length) {
          const chain = await certificateChain(crypto, certificates[0]!, certificates, roots, Math.floor(Date.now() / 1000))
          if (chain.valid && chain.trust === 'trusted' && chain.authorityFingerprint) {
            Object.assign(base, { authorityFingerprint: chain.authorityFingerprint })
            if (chain.intermediateFingerprints?.length) {
              Object.assign(base, { intermediateFingerprints: chain.intermediateFingerprints })
            }
          }
        }
      }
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
 * CMS verification. A separate path proof requires a configured authority pin. Revocation and trusted time remain unevaluated. */
export function applyPdfSignerPins(reports: readonly PdfNativeSignatureReport[], pins: readonly string[],
  now = Math.floor(Date.now() / 1000), authorityPins: readonly string[] = [],
  blocked: readonly string[] = []): readonly PdfNativeSignatureReport[] {
  return reports.map(report => {
    const cert = report.certificate
    if (report.cryptographicValid !== true || report.digestValid !== true || !cert) return report
    const authority = report.authorityFingerprint
    if (blocked.includes(cert.fingerprintSha256) || authority && blocked.includes(authority)
      || report.intermediateFingerprints?.some(key => blocked.includes(key))) {
      return { ...report, trust: 'blocked' }
    }
    const byAuthority = authority && authority !== cert.fingerprintSha256 && authorityPins.includes(authority)
    if (!byAuthority && !pins.includes(cert.fingerprintSha256)) return report
    const trust = !cert.digitalSignatureAllowed || !(now >= cert.notBefore && now <= cert.notAfter) ? 'invalid'
      : !cert.supportedConstraints ? 'unsupported' : byAuthority ? 'authorityPinned' : 'pinned'
    return { ...report, trust }
  })
}
