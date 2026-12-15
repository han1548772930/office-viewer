/** ONLYOFFICE Certificate_openssl.h / OOXMLVerifier.cpp semantics, adapted to
 * the browser's native WebCrypto platform. XML/DER interpretation stays in Rust.
 * Public buffers remain independently owned throughout every Promise. */
import type { OfficeCertificateMaterial, OfficeCertificateVerificationAlgorithm, OfficeSignatureAlgorithm,
  OfficeSignatureMaterial, OfficeSignatureReport, OfficeSignatureVerification } from './office-signature-types.ts'
import { OfficeSignatureError } from './office-signature-types.ts'
import { signatureMaterialBytes } from './office-signature-material.ts'
import { certificateAuthorityMatches, certificateCanSignNow, certificateConstraintErrors, certificateDocumentPurposes, OFFICE_DOCUMENT_KEY_PURPOSES } from './office-certificate-policy.ts'
import type { OfficeRevocationCheck, OfficeRevocationResult } from './office-signature-revocation.ts'
import type { OfficeRevocationEvidence } from './office-signature-revocation.ts'
import { officeRevocationEvidence } from './office-signature-revocation.ts'
import type { OfficeTimestampResult } from './office-signature-timestamp.ts'

export interface LocatedOfficeCertificate { material: OfficeCertificateMaterial; bytes: Uint8Array }
const curves: Record<string, { name: string; bytes: number }> = {
  '1.2.840.10045.3.1.7': { name: 'P-256', bytes: 32 }, '1.3.132.0.34': { name: 'P-384', bytes: 48 }, '1.3.132.0.35': { name: 'P-521', bytes: 66 },
}
export const sameMaterialBytes = (left: Uint8Array, right: Uint8Array) => left.length === right.length && left.every((value, index) => value === right[index])
export const ecdsaCoordinateBytes = (certificate: LocatedOfficeCertificate) =>
  curves[certificate.material.info.namedCurve ?? '']?.bytes

type OfficeSignatureKeyInfo = Pick<OfficeCertificateMaterial['info'], 'namedCurve' | 'publicKeyAlgorithm'>
function keyAlgorithm(info: OfficeSignatureKeyInfo, algorithm: OfficeSignatureAlgorithm | OfficeCertificateVerificationAlgorithm): RsaHashedImportParams | EcKeyImportParams {
  if (algorithm.hash === 'SHA-224') throw new OfficeSignatureError('SIGNATURE_UNSUPPORTED_ALGORITHM', '浏览器无法校验 SHA-224 签名。')
  if (algorithm.name === 'ECDSA') {
    const curve = info.namedCurve && curves[info.namedCurve]
    if (info.publicKeyAlgorithm !== '1.2.840.10045.2.1' || !curve) throw new OfficeSignatureError('SIGNATURE_UNSUPPORTED_ALGORITHM', '签名证书使用了不支持的椭圆曲线。')
    return { name: 'ECDSA', namedCurve: curve.name }
  }
  if (info.publicKeyAlgorithm !== '1.2.840.113549.1.1.1') throw new OfficeSignatureError('SIGNATURE_UNSUPPORTED_ALGORITHM', '签名证书公钥与 RSA 算法不匹配。')
  if ('maskHash' in algorithm && algorithm.maskHash !== null && algorithm.maskHash !== algorithm.hash) {
    throw new OfficeSignatureError('SIGNATURE_UNSUPPORTED_ALGORITHM', '浏览器无法校验使用不同 MGF1 摘要的 RSA-PSS 证书。')
  }
  return { name: algorithm.name, hash: algorithm.hash }
}
function operationAlgorithm(algorithm: OfficeSignatureAlgorithm | OfficeCertificateVerificationAlgorithm): AlgorithmIdentifier | RsaPssParams | EcdsaParams {
  return algorithm.name === 'ECDSA' ? { name: 'ECDSA', hash: algorithm.hash }
    : algorithm.name === 'RSA-PSS' ? { name: 'RSA-PSS', saltLength: algorithm.saltLength ?? 0 } : { name: 'RSASSA-PKCS1-v1_5' }
}
export async function verifyOfficeSignatureValue(crypto: SubtleCrypto, certificate: LocatedOfficeCertificate,
  algorithm: OfficeSignatureAlgorithm | OfficeCertificateVerificationAlgorithm, value: Uint8Array<ArrayBuffer>, data: Uint8Array<ArrayBuffer>): Promise<boolean> {
  return verifyOfficeSignatureKey(crypto, certificate.material.info, algorithm, signatureMaterialBytes(certificate.bytes, certificate.material.publicKey), value, data)
}
export async function verifyOfficeSignatureKey(crypto: SubtleCrypto, info: OfficeSignatureKeyInfo,
  algorithm: OfficeSignatureAlgorithm | OfficeCertificateVerificationAlgorithm, publicKey: Uint8Array<ArrayBuffer>,
  value: Uint8Array<ArrayBuffer>, data: Uint8Array<ArrayBuffer>): Promise<boolean> {
  const key = await crypto.importKey('spki', publicKey, keyAlgorithm(info, algorithm), false, ['verify'])
  return crypto.verify(operationAlgorithm(algorithm), key, value, data)
}
export async function verifyCertificate(crypto: SubtleCrypto, child: LocatedOfficeCertificate, parent: LocatedOfficeCertificate): Promise<boolean> {
  const algorithm = child.material.info.verificationAlgorithm
  if (!algorithm) throw new OfficeSignatureError('SIGNATURE_UNSUPPORTED_ALGORITHM', '无法校验此证书的颁发者签名算法。')
  let signature = child.material.certificateSignature
  if (algorithm.name === 'ECDSA') {
    const coordinate = ecdsaCoordinateBytes(parent)
    const normalized = child.material.ecdsaSignatures.find(item => item.coordinateBytes === coordinate)
    if (!normalized) throw new OfficeSignatureError('SIGNATURE_INVALID_CERTIFICATE', '证书的 ECDSA 签名编码与颁发者曲线不匹配。')
    signature = normalized.bytes
  }
  return verifyOfficeSignatureValue(crypto, parent, algorithm, signatureMaterialBytes(child.bytes, signature),
    signatureMaterialBytes(child.bytes, child.material.signedCertificate))
}
interface ChainResult {
  authorityFingerprint?: string
  intermediateFingerprints?: readonly string[]
  trust: OfficeSignatureVerification['trust']
  valid: boolean
  errors: string[]
  revocation?: OfficeRevocationResult
  evidence?: OfficeRevocationEvidence
}
function chainRank(result: ChainResult): number {
  if (result.trust === 'trusted' && result.revocation?.status === 'good') return 5
  if (result.revocation?.status === 'revoked') return 4
  if (result.trust === 'trusted') return 3
  if (result.valid) return 2
  return result.trust === 'invalid' ? 1 : 0
}
export async function certificateChain(crypto: SubtleCrypto, signer: LocatedOfficeCertificate,
  certificates: LocatedOfficeCertificate[], roots: LocatedOfficeCertificate[], now: number, purposes: ReadonlySet<string> | null = OFFICE_DOCUMENT_KEY_PURPOSES,
  checkRevocation?: OfficeRevocationCheck, captureEvidence = false): Promise<ChainResult> {
  const rootFingerprints = new Set(roots.map(root => root.material.info.fingerprintSha256))
  const all = [...new Map([...certificates, ...roots].map(certificate => [certificate.material.info.fingerprintSha256, certificate])).values()]
  let attempts = 0
  const check = (certificate: LocatedOfficeCertificate, leaf: boolean): string[] => {
    const info = certificate.material.info, errors: string[] = []
    if (now < info.notBefore || now > info.notAfter) errors.push('SIGNATURE_CERTIFICATE_TIME_INVALID: 证书在检查时间尚未生效或已经过期。')
    if (leaf && (purposes === null ? info.crlSigningAllowed !== true : !info.digitalSignatureAllowed)) {
      errors.push('SIGNATURE_CERTIFICATE_KEY_USAGE: 证书用途不允许该签名。')
    }
    errors.push(...certificateConstraintErrors(info))
    return errors
  }
  const walk = async (current: LocatedOfficeCertificate, path: LocatedOfficeCertificate[], caBelow: number, allowed: ReadonlySet<string> | null): Promise<ChainResult> => {
    const leaf = path.length === 0
    const info = current.material.info, errors = check(current, leaf)
    const allowedPurposes = allowed && certificateDocumentPurposes(info, allowed)
    if (allowedPurposes?.size === 0) errors.push('SIGNATURE_CERTIFICATE_EXTENDED_KEY_USAGE: 证书链用途不允许该签名。')
    if (errors.length) return { trust: errors.some(error => error.startsWith('SIGNATURE_UNSUPPORTED_')) ? 'unsupported' : 'invalid', valid: false, errors }
    if (path.length >= 32 || path.some(item => item.material.info.fingerprintSha256 === info.fingerprintSha256)) {
      return { trust: 'invalid', valid: false, errors: ['SIGNATURE_CERTIFICATE_CHAIN_CYCLE: 证书链循环或过长。'] }
    }
    const nextPath = [...path, current]
    if (rootFingerprints.has(info.fingerprintSha256)) {
      const evidence = captureEvidence ? officeRevocationEvidence(nextPath) : undefined
      const revocation = await checkRevocation?.(nextPath, now, evidence)
      return { trust: revocation?.status === 'revoked' ? 'invalid' : 'trusted', valid: revocation?.status !== 'revoked', errors: [],
        authorityFingerprint: info.fingerprintSha256,
        intermediateFingerprints: nextPath.slice(1, -1).map(item => item.material.info.fingerprintSha256),
        revocation, evidence }
    }
    const issuer = signatureMaterialBytes(current.bytes, current.material.issuerName)
    const subject = signatureMaterialBytes(current.bytes, current.material.subjectName)
    const selfIssued = sameMaterialBytes(issuer, subject)
    const parents = all.filter(parent => parent.material.info.fingerprintSha256 !== info.fingerprintSha256
      && sameMaterialBytes(issuer, signatureMaterialBytes(parent.bytes, parent.material.subjectName))
      && certificateAuthorityMatches(info, parent.material.info))
    if (!parents.length && selfIssued) {
      try {
        const valid = await verifyCertificate(crypto, current, current)
        return { trust: valid ? 'untrusted' : 'invalid', valid, errors: valid
          ? ['SIGNATURE_UNTRUSTED_CERTIFICATE: 自签名证书没有配置为信任锚。'] : ['SIGNATURE_CERTIFICATE_SIGNATURE_INVALID: 自签名证书的签名不匹配。'] }
      } catch (error) {
        return { trust: 'unsupported', valid: false, errors: [error instanceof Error ? error.message : String(error)] }
      }
    }
    if (!parents.length) return { trust: 'untrusted', valid: true, errors: ['SIGNATURE_UNTRUSTED_CERTIFICATE: 缺少可信颁发者或中间证书。'] }
    let fallback: ChainResult | undefined
    for (const parent of parents) {
      if (path.some(item => item.material.info.fingerprintSha256 === parent.material.info.fingerprintSha256)) continue
      if (++attempts > 1024) {
        return fallback && chainRank(fallback) >= 3 ? fallback : {
          trust: 'unsupported', valid: false, errors: ['SIGNATURE_UNSUPPORTED_CERTIFICATE_PATH: 证书路径候选超过检查预算。'],
        }
      }
      const parentInfo = parent.material.info, trustedAnchor = rootFingerprints.has(parentInfo.fingerprintSha256)
      if (!trustedAnchor && (!parentInfo.isCa || !parentInfo.certificateSigningAllowed)) {
        fallback ??= { trust: 'invalid', valid: false, errors: ['SIGNATURE_CERTIFICATE_KEY_USAGE: 颁发者证书不允许签署证书。'] }; continue
      }
      const below = caBelow + (!leaf && info.isCa && !selfIssued ? 1 : 0)
      if (parentInfo.pathLengthConstraint !== null && below > parentInfo.pathLengthConstraint) {
        fallback ??= { trust: 'invalid', valid: false, errors: ['SIGNATURE_CERTIFICATE_PATH_LENGTH: 证书链超过颁发者允许的层数。'] }; continue
      }
      try {
        if (!await verifyCertificate(crypto, current, parent)) {
          fallback ??= { trust: 'invalid', valid: false, errors: ['SIGNATURE_CERTIFICATE_SIGNATURE_INVALID: 颁发者签名不匹配。'] }; continue
        }
        const result = await walk(parent, nextPath, below, allowedPurposes)
        if (result.trust === 'trusted' && (!checkRevocation || result.revocation?.status === 'good')) return result
        if (!fallback || chainRank(result) > chainRank(fallback)) fallback = result
      } catch (error) {
        fallback ??= { trust: 'unsupported', valid: false, errors: [error instanceof Error ? error.message : String(error)] }
      }
    }
    return fallback ?? { trust: 'invalid', valid: false, errors: ['SIGNATURE_INVALID_CERTIFICATE: 证书链无法构建。'] }
  }
  return walk(signer, [], 0, purposes)
}

export async function verifyOfficeSignatureReport(crypto: SubtleCrypto, report: OfficeSignatureReport, material: OfficeSignatureMaterial,
  bytes: Uint8Array, roots: LocatedOfficeCertificate[], verifiedAt: string, checkRevocation?: OfficeRevocationCheck,
  requireRevocation = false, timestamp?: OfficeTimestampResult, captureEvidence?: (evidence: OfficeRevocationEvidence) => void): Promise<OfficeSignatureVerification> {
  const actualTime = timestamp?.trust === 'trusted' ? timestamp.generatedAtMs : undefined
  const now = (actualTime ?? Date.parse(verifiedAt)) / 1000
  if (!Number.isFinite(now)) throw new OfficeSignatureError('SIGNATURE_INVALID_INPUT', '证书检查时间无效。')
  const certificates = material.certificates.map(item => ({ material: item, bytes }))
  let cryptographicValid: boolean | null = report.signatureAlgorithm && material.signedInfo.byteLength && material.signatureValue.byteLength ? false : null
  let signerCertificateIndex: number | null = null, chain: ChainResult = { trust: 'untrusted', valid: false, errors: [] }
  const errors = [...report.errors, ...report.references.flatMap(reference => reference.error ? [reference.error] : [])]
  if (report.signatureAlgorithm && cryptographicValid !== null) {
    const indexes = material.signerIndexes ?? certificates.map((_, index) => index)
    let supported = indexes.length === 0
    for (const index of indexes) {
      try {
        const valid = await verifyOfficeSignatureValue(crypto, certificates[index]!, report.signatureAlgorithm,
          signatureMaterialBytes(bytes, material.signatureValue), signatureMaterialBytes(bytes, material.signedInfo))
        supported = true
        if (!valid) continue
        const candidate = await certificateChain(crypto, certificates[index]!, certificates, roots, now, OFFICE_DOCUMENT_KEY_PURPOSES, checkRevocation, !!captureEvidence)
        if (signerCertificateIndex === null || chainRank(candidate) > chainRank(chain)) {
          cryptographicValid = true; signerCertificateIndex = index; chain = candidate
        }
        if (candidate.trust === 'trusted' && (!checkRevocation || candidate.revocation?.status === 'good')) break
      } catch (error) { errors.push(error instanceof Error ? error.message : String(error)) }
    }
    if (!supported && cryptographicValid !== true) { cryptographicValid = null; chain = { trust: 'unsupported', valid: false, errors: [] } }
  }
  const uncheckedUnsupported = report.references.length === 0 && report.errors.length > 0
    && report.errors.every(error => error.startsWith('SIGNATURE_UNSUPPORTED_'))
  if (!report.coverageComplete && !uncheckedUnsupported) errors.push('SIGNATURE_UNSIGNED_CONTENT: 文件包含没有由该签名覆盖的内容或关系。')
  if (cryptographicValid === false) errors.push('SIGNATURE_VALUE_MISMATCH: 签名值与证书公钥不匹配。')
  errors.push(...chain.errors)
  errors.push(...(timestamp?.errors ?? []))
  const revocation = chain.revocation?.status ?? (checkRevocation || requireRevocation ? 'unknown' : 'notChecked')
  errors.push(...(chain.revocation?.errors ?? (revocation === 'unknown' ? ['SIGNATURE_REVOCATION_UNKNOWN: 无法检查未建立的证书链。'] : [])))
  const trust = requireRevocation && revocation === 'unknown' && chain.trust === 'trusted' ? 'untrusted' : chain.trust
  if (trust === 'trusted' && chain.evidence) captureEvidence?.(chain.evidence)
  const unsupported = cryptographicValid === null || chain.trust === 'unsupported'
  const status = uncheckedUnsupported ? 'unsupported'
    : !report.integrityValid || !report.coverageComplete || cryptographicValid === false || chain.trust === 'invalid' ? 'invalid'
    : unsupported ? 'unsupported' : trust === 'trusted' && chain.valid ? 'valid' : 'untrusted'
  return { ...report, errors: [...new Set(errors)], status, cryptographicValid, certificateValid: chain.valid, trust,
    signerCertificateIndex, certificates: material.certificates.map(item => item.info),
    timestampTrust: timestamp?.trust ?? 'notVerified',
    ...(actualTime === undefined ? {} : { trustedTimestamp: new Date(actualTime).toISOString(), timestampAuthority: timestamp?.authority }),
    revocation, verifiedAt }
}

/** Import bytes only into an opaque, nonextractable private key. The transfer
 * buffer is cleared even if import fails; externally supplied keys stay owned
 * by their caller and are checked against the actual certificate before use. */
export async function signOfficeSignatureMaterial(crypto: SubtleCrypto, input: CryptoKey | Uint8Array,
  algorithm: OfficeSignatureAlgorithm, material: OfficeSignatureMaterial, bytes: Uint8Array): Promise<Uint8Array<ArrayBuffer>> {
  const first = material.certificates[0]
  if (!first) throw new OfficeSignatureError('SIGNATURE_INVALID_CERTIFICATE', '缺少签名证书。')
  const certificate = { material: first, bytes }, parameters = keyAlgorithm(first.info, algorithm)
  let key: CryptoKey
  if (input instanceof Uint8Array) {
    try { key = await crypto.importKey('pkcs8', new Uint8Array(input.buffer as ArrayBuffer, input.byteOffset, input.byteLength), parameters, false, ['sign']) }
    finally { input.fill(0) }
  } else { key = input }
  if (!key || key.type !== 'private' || !key.usages.includes('sign') || key.algorithm.name !== algorithm.name
    || algorithm.name !== 'ECDSA' && (key.algorithm as RsaHashedKeyAlgorithm).hash?.name !== algorithm.hash
    || algorithm.name === 'ECDSA' && (key.algorithm as EcKeyAlgorithm).namedCurve !== (parameters as EcKeyImportParams).namedCurve) {
    throw new OfficeSignatureError('SIGNATURE_KEY_MISMATCH', '私钥的类型、算法或用途与签名证书不一致。')
  }
  const now = Date.now() / 1000
  if (!certificateCanSignNow(first.info, now)) {
    throw new OfficeSignatureError('SIGNATURE_INVALID_CERTIFICATE', '签名证书或私钥使用期无效、用途不允许文档签名，或存在未处理的证书约束。')
  }
  if (algorithm.name !== 'ECDSA' && (key.algorithm as RsaKeyAlgorithm).modulusLength < 2048) {
    throw new OfficeSignatureError('SIGNATURE_INVALID_CERTIFICATE', '新建 RSA 签名需要至少 2048 位公钥。')
  }
  const data = signatureMaterialBytes(bytes, material.signedInfo)
  const value = new Uint8Array(await crypto.sign(operationAlgorithm(algorithm), key, data))
  if (!await verifyOfficeSignatureValue(crypto, certificate, algorithm, value, data)) {
    throw new OfficeSignatureError('SIGNATURE_KEY_MISMATCH', '私钥与所选证书的公钥不匹配。')
  }
  return value
}
