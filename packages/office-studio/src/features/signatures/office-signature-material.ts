import { isBoundaryCopyStats, isUnsignedCount, isWasmRecord, matchesWasmTaskControl } from '../../platform/wasm/task-protocol.ts'
import type { WasmTaskControl } from '../../platform/wasm/task-protocol.ts'
import type { OfficeCertificateMaterial, OfficeCertificateVerificationAlgorithm, OfficeRevocationListMaterial, OfficeSignatureAlgorithm, OfficeSignatureByteSpan,
  OfficeSignatureCertificate, OfficeSignatureEvidenceMetadata, OfficeSignatureInspectionMetadata, OfficeSignatureMaterial, OfficeSignaturePreparationMetadata,
  OfficeOcspResponseMaterial, OfficeSignatureOutcome, OfficeSignatureReport, OfficeSignatureVerification, OfficeTimestampMaterial } from './office-signature-types.ts'
import { OFFICE_CRL_ALL_REASONS, OFFICE_CRL_COUNT_LIMIT, OFFICE_CRL_FILE_LIMIT,
  OFFICE_OCSP_CERT_ID_HASHES, OFFICE_OCSP_COUNT_LIMIT, OFFICE_OCSP_RESPONSE_LIMIT,
  OFFICE_TIMESTAMP_BYTE_LIMIT, OFFICE_TIMESTAMP_COUNT_LIMIT, OFFICE_TIMESTAMP_INPUT_LIMIT, OfficeSignatureError } from './office-signature-types.ts'
import { OFFICE_EXTERNAL_REFERENCE_COUNT_LIMIT } from './office-signature-external-references.ts'

const names = ['RSASSA-PKCS1-v1_5', 'RSA-PSS', 'ECDSA'], hashes = ['SHA-1', 'SHA-224', 'SHA-256', 'SHA-384', 'SHA-512']
const strings = (value: unknown, count = 65536): value is string[] => Array.isArray(value) && value.length <= count
  && value.every(item => typeof item === 'string' && item.length <= 8192)
const nullableString = (value: unknown): value is string | null => value === null || typeof value === 'string' && value.length <= 8192
const nullableCount = (value: unknown): value is number | null => value === null || isUnsignedCount(value)
const hex = (value: unknown, max = 40): value is string => typeof value === 'string' && value.length <= max && /^(?:[0-9a-f]{2})+$/.test(value)
const reasons = (value: unknown): value is number => isUnsignedCount(value)
  && value > 0 && value <= OFFICE_CRL_ALL_REASONS && (value & ~OFFICE_CRL_ALL_REASONS) === 0
const distributionNames = (value: unknown): value is string[] => Array.isArray(value) && value.length <= 32
  && value.every(item => hex(item, 2048))
const nameId = (value: unknown): value is string => typeof value === 'string' && /^[0-9a-f]{64}$/.test(value)
const issuerNames = (value: unknown): value is string[] => Array.isArray(value) && value.length <= 8 && value.every(nameId)
const ocspHashLengths = [40, 56, 64, 96, 128]
const exactHex = (value: unknown, length: number): value is string => hex(value, length) && value.length === length
const ocspHashes = (value: unknown): boolean => Array.isArray(value) && value.length === OFFICE_OCSP_CERT_ID_HASHES.length
  && value.every((hash, index) => exactHex(hash, ocspHashLengths[index]!))

export function requireTrustedOfficeArchive(
  outcome: Pick<OfficeSignatureOutcome, 'archivedPartName' | 'signatures'>,
  partName: string,
): void {
  const report = outcome.signatures.find(signature => signature.partName === partName)
  const stamp = report?.validationTimestamps?.at(-1)
  if (outcome.archivedPartName !== partName || !report?.integrityValid || !report.coverageComplete
    || report.cryptographicValid !== true || report.timestampTrust !== 'trusted'
    || stamp?.kind !== 'archive' || stamp.trust !== 'trusted' || !stamp.time || !report.trustedTimestamp
    || Date.parse(stamp.time) <= Date.parse(report.trustedTimestamp)) {
    throw new OfficeSignatureError('SIGNATURE_VERIFICATION_FAILED', '所选签名的新归档时间戳未通过验证。')
  }
}
function extensions(value: unknown): boolean {
  return isWasmRecord(value) && ['subjectKeyId', 'authorityKeyId', 'authoritySerial'].every(key => value[key] === null
    || typeof value[key] === 'string' && /^[0-9a-f]+$/.test(value[key]) && value[key].length <= 256)
    && strings(value.authorityIssuers, 256) && (value.extendedKeyUsage === null || strings(value.extendedKeyUsage, 64) && value.extendedKeyUsage.length > 0)
    && (value.crlDistributionPoints === undefined || Array.isArray(value.crlDistributionPoints) && value.crlDistributionPoints.length <= 32
      && value.crlDistributionPoints.every(point => isWasmRecord(point) && typeof point.direct === 'boolean'
        && reasons(point.reasons) && distributionNames(point.names) && point.names.length > 0
        && (point.direct ? point.issuerNames === undefined || issuerNames(point.issuerNames) && !point.issuerNames.length
          : issuerNames(point.issuerNames) && point.issuerNames.length > 0)))
    && (value.ocspNoCheck === undefined || typeof value.ocspNoCheck === 'boolean')
    && nullableCount(value.privateKeyNotBefore) && nullableCount(value.privateKeyNotAfter)
    && (value.privateKeyNotBefore === null || value.privateKeyNotAfter === null || Number(value.privateKeyNotBefore) <= Number(value.privateKeyNotAfter))
    && strings(value.handledCritical, 64) && strings(value.unsupportedConstraints, 64)
}
export const isOfficeSignatureAlgorithm = (value: unknown): value is OfficeSignatureAlgorithm => isWasmRecord(value)
  && typeof value.uri === 'string' && value.uri.length <= 2048 && names.includes(String(value.name)) && hashes.includes(String(value.hash))
  && nullableCount(value.saltLength) && (value.name === 'RSA-PSS' ? isUnsignedCount(value.saltLength) && value.saltLength <= 16384 : value.saltLength === null)
const isCertificateAlgorithm = (value: unknown): value is OfficeCertificateVerificationAlgorithm => isWasmRecord(value)
  && names.includes(String(value.name)) && hashes.includes(String(value.hash)) && nullableCount(value.saltLength)
  && (value.maskHash === null || hashes.includes(String(value.maskHash)))
export const isOfficeSignatureCertificate = (value: unknown): value is OfficeSignatureCertificate => isWasmRecord(value)
  && extensions(value.extensions)
  && ['subject', 'issuer', 'serialNumber', 'publicKeyAlgorithm', 'certificateSignatureAlgorithm'].every(key => typeof value[key] === 'string' && value[key].length <= 8192)
  && (value.subjectNameId === undefined || nameId(value.subjectNameId)) && (value.issuerNameId === undefined || nameId(value.issuerNameId))
  && (value.ocspIdentity == null || isWasmRecord(value.ocspIdentity)
    && ocspHashes(value.ocspIdentity.issuerNames) && ocspHashes(value.ocspIdentity.publicKeys))
  && typeof value.fingerprintSha256 === 'string' && /^[0-9a-f]{64}$/.test(value.fingerprintSha256)
  && nullableString(value.namedCurve) && (value.verificationAlgorithm === null || isCertificateAlgorithm(value.verificationAlgorithm))
  && isUnsignedCount(value.notBefore) && isUnsignedCount(value.notAfter) && value.notBefore <= value.notAfter
  && ['digitalSignatureAllowed', 'certificateSigningAllowed', 'isCa'].every(key => typeof value[key] === 'boolean')
  && (value.crlSigningAllowed === undefined || typeof value.crlSigningAllowed === 'boolean')
  && (value.ocspSigningAllowed === undefined || typeof value.ocspSigningAllowed === 'boolean')
  && nullableCount(value.pathLengthConstraint) && strings(value.criticalExtensions, 64)
export const isOfficeSignatureReport = (value: unknown): value is OfficeSignatureReport => isWasmRecord(value)
  && typeof value.partName === 'string' && value.partName.length <= 4096 && typeof value.signatureId === 'string' && value.signatureId.length <= 4096
  && nullableString(value.signingTime) && nullableString(value.purpose) && (value.signatureAlgorithm === null || isOfficeSignatureAlgorithm(value.signatureAlgorithm))
  && typeof value.integrityValid === 'boolean' && typeof value.coverageComplete === 'boolean'
  && (value.validationReferences == null || ['matched', 'unresolved', 'invalid', 'unsupported'].includes(String(value.validationReferences)))
  && strings(value.unsignedParts) && strings(value.unsignedRelationships) && strings(value.errors)
  && (value.missingExternalReferences === undefined || strings(value.missingExternalReferences, OFFICE_EXTERNAL_REFERENCE_COUNT_LIMIT))
  && Array.isArray(value.references) && value.references.length <= 65536 && value.references.every(reference => isWasmRecord(reference)
    && typeof reference.uri === 'string' && reference.uri.length <= 8192 && ['signedInfo', 'manifest'].includes(String(reference.scope))
    && typeof reference.digestValid === 'boolean' && nullableString(reference.error))
export const isOfficeSignatureVerification = (value: unknown): value is OfficeSignatureVerification => isOfficeSignatureReport(value)
  && isWasmRecord(value) && ['valid', 'invalid', 'untrusted', 'unsupported'].includes(String(value.status))
  && (value.cryptographicValid === null || typeof value.cryptographicValid === 'boolean') && typeof value.certificateValid === 'boolean'
  && ['trusted', 'untrusted', 'invalid', 'unsupported'].includes(String(value.trust))
  && ['notVerified', 'trusted', 'untrusted', 'invalid', 'unsupported'].includes(String(value.timestampTrust))
  && (value.timestampTrust === 'trusted' ? typeof value.trustedTimestamp === 'string' && Number.isFinite(Date.parse(value.trustedTimestamp))
    && typeof value.timestampAuthority === 'string' && value.timestampAuthority.length <= 8192
    : value.trustedTimestamp === undefined && value.timestampAuthority === undefined)
  && (value.validationTimestamps === undefined || Array.isArray(value.validationTimestamps) && value.validationTimestamps.length <= OFFICE_TIMESTAMP_COUNT_LIMIT
    && value.validationTimestamps.every(stamp => isWasmRecord(stamp) && validationTimestampKind(stamp.kind)
      && ['trusted', 'untrusted', 'invalid', 'unsupported'].includes(String(stamp.trust)) && strings(stamp.errors, 128)
      && (stamp.trust === 'trusted' ? typeof stamp.time === 'string' && Number.isFinite(Date.parse(stamp.time)) && typeof stamp.authority === 'string'
        : stamp.time === undefined && stamp.authority === undefined)))
  && ['notChecked', 'good', 'revoked', 'unknown'].includes(String(value.revocation)) && nullableCount(value.signerCertificateIndex)
  && Array.isArray(value.certificates) && value.certificates.length <= 32 && value.certificates.every(isOfficeSignatureCertificate)
  && (value.signerCertificateIndex === null || value.signerCertificateIndex < value.certificates.length)
  && typeof value.verifiedAt === 'string' && Number.isFinite(Date.parse(value.verifiedAt))

function span(value: unknown, length: number): value is OfficeSignatureByteSpan {
  return isWasmRecord(value) && isUnsignedCount(value.byteOffset) && isUnsignedCount(value.byteLength)
    && value.byteOffset <= length && value.byteLength <= length - value.byteOffset
}
function materialSpan(value: unknown, length: number, max = length): value is OfficeSignatureByteSpan {
  return span(value, length) && value.byteLength > 0 && value.byteLength <= max
}
function ocspSpans(value: unknown, length: number): boolean {
  return Array.isArray(value) && value.length <= OFFICE_OCSP_COUNT_LIMIT && value.every(range => materialSpan(range, length, OFFICE_OCSP_RESPONSE_LIMIT))
}
const validationTimestampKind = (value: unknown) => value === 'signatureAndReferences' || value === 'references' || value === 'archive'
function ecdsaSpans(value: unknown, length: number): boolean {
  return Array.isArray(value) && value.length <= 3 && value.every(item => isWasmRecord(item)
    && [32, 48, 66].includes(item.coordinateBytes as number) && span(item.bytes, length) && item.bytes.byteLength === Number(item.coordinateBytes) * 2)
}
export { certificate as isOfficeCertificateMaterial }
function certificate(value: unknown, length: number): value is OfficeCertificateMaterial {
  return isWasmRecord(value) && isOfficeSignatureCertificate(value.info)
    && ['der', 'publicKey', 'signedCertificate', 'certificateSignature', 'subjectName', 'issuerName'].every(key => span(value[key], length))
    && ecdsaSpans(value.ecdsaSignatures, length)
}
function material(value: unknown, length: number): value is OfficeSignatureMaterial {
  return isWasmRecord(value) && span(value.signedInfo, length) && span(value.signatureValue, length)
    && Array.isArray(value.certificates) && value.certificates.length <= 32 && value.certificates.every(item => certificate(item, length))
    && (value.signerIndexes == null || Array.isArray(value.signerIndexes)
      && value.signerIndexes.length <= value.certificates.length && value.signerIndexes.every(index => isUnsignedCount(index) && index < (value.certificates as unknown[]).length))
    && (value.revocationLists === undefined || Array.isArray(value.revocationLists) && value.revocationLists.length <= OFFICE_CRL_COUNT_LIMIT
      && value.revocationLists.every(range => materialSpan(range, length, OFFICE_CRL_FILE_LIMIT)))
    && (value.ocspResponses === undefined || ocspSpans(value.ocspResponses, length))
    && (value.revocationProblems === undefined || strings(value.revocationProblems, OFFICE_CRL_COUNT_LIMIT * 2))
    && (value.timestampProblems === undefined || strings(value.timestampProblems, OFFICE_TIMESTAMP_COUNT_LIMIT))
    && (value.timestamps === undefined || Array.isArray(value.timestamps) && value.timestamps.length <= OFFICE_TIMESTAMP_COUNT_LIMIT
      && value.timestamps.every(item => isWasmRecord(item) && materialSpan(item.token, length, OFFICE_TIMESTAMP_BYTE_LIMIT)
        && (item.kind === undefined || item.kind === 'signature') && materialSpan(item.signedXml, length, 128 * 1024)
        && (item.detached === undefined || typeof item.detached === 'boolean')
        && (item.propertyIndex === undefined || isUnsignedCount(item.propertyIndex) && item.propertyIndex < 262144)))
    && (value.validationTimestampProblems === undefined || strings(value.validationTimestampProblems, OFFICE_TIMESTAMP_COUNT_LIMIT))
    && (value.timestampValidationValues == null || isWasmRecord(value.timestampValidationValues)
      && Array.isArray(value.timestampValidationValues.certificates) && value.timestampValidationValues.certificates.length <= 32
      && value.timestampValidationValues.certificates.every(range => materialSpan(range, length, 256 * 1024))
      && Array.isArray(value.timestampValidationValues.revocationLists) && value.timestampValidationValues.revocationLists.length <= OFFICE_CRL_COUNT_LIMIT
      && value.timestampValidationValues.revocationLists.every(range => materialSpan(range, length, OFFICE_CRL_FILE_LIMIT))
      && ocspSpans(value.timestampValidationValues.ocspResponses, length) && strings(value.timestampValidationValues.problems, 64))
    && (value.validationTimestamps === undefined || Array.isArray(value.validationTimestamps) && value.validationTimestamps.length <= OFFICE_TIMESTAMP_COUNT_LIMIT
      && value.validationTimestamps.every((item, position) => isWasmRecord(item) && materialSpan(item.token, length, OFFICE_TIMESTAMP_BYTE_LIMIT)
        && validationTimestampKind(item.kind) && materialSpan(item.signedXml, length, OFFICE_TIMESTAMP_INPUT_LIMIT)
        && (item.detached === undefined || typeof item.detached === 'boolean')
        && (item.propertyIndex === undefined || isUnsignedCount(item.propertyIndex) && item.propertyIndex < 262144)
        && (item.precedingValidationIndexes === undefined || Array.isArray(item.precedingValidationIndexes)
          && item.precedingValidationIndexes.length <= position
          && item.precedingValidationIndexes.every(index => isUnsignedCount(index) && index < position)
          && new Set(item.precedingValidationIndexes).size === item.precedingValidationIndexes.length)
        && (item.kind !== 'archive' || [20, 28, 32, 48, 64].includes(item.signedXml.byteLength))))
}
function base(value: unknown, context: WasmTaskControl, bytes: Uint8Array): value is Record<string, unknown> {
  return isWasmRecord(value) && matchesWasmTaskControl(value.context, context) && value.byteLength === bytes.byteLength
    && bytes.buffer instanceof ArrayBuffer && bytes.byteOffset === 0 && bytes.byteLength === bytes.buffer.byteLength
    && bytes.byteLength <= context.budget.maxOutputBytes && isBoundaryCopyStats(value.transfer)
    && isWasmRecord(value.materialAssembly) && isUnsignedCount(value.materialAssembly.copies) && isUnsignedCount(value.materialAssembly.bytes)
}
export function signatureInspectionMetadata(value: unknown, context: WasmTaskControl, bytes: Uint8Array): OfficeSignatureInspectionMetadata {
  if (!base(value, context, bytes) || !Array.isArray(value.reports) || value.reports.length > 32 || !value.reports.every(isOfficeSignatureReport)
    || !Array.isArray(value.signatures) || value.signatures.length !== value.reports.length || !value.signatures.every(item => material(item, bytes.byteLength))
    || !Array.isArray(value.certificates) || value.certificates.length > 32 || !value.certificates.every(item => certificate(item, bytes.byteLength))) {
    throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '签名检查结果的来源、范围或证书数据无效。')
  }
  return value as unknown as OfficeSignatureInspectionMetadata
}
export function signaturePreparationMetadata(value: unknown, context: WasmTaskControl, bytes: Uint8Array): OfficeSignaturePreparationMetadata {
  if (!base(value, context, bytes) || typeof value.signaturePart !== 'string' || !/^_xmlsignatures\/sig[1-9]\d*\.xml$/.test(value.signaturePart)
    || !isOfficeSignatureAlgorithm(value.signatureAlgorithm) || !material(value.signingMaterial, bytes.byteLength)
    || !value.signingMaterial.certificates.length || !value.signingMaterial.signedInfo.byteLength) {
    throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '签名准备结果的来源、范围或算法无效。')
  }
  return value as unknown as OfficeSignaturePreparationMetadata
}
function revocationList(value: unknown, length: number): value is OfficeRevocationListMaterial {
  if (!isWasmRecord(value) || !isWasmRecord(value.info)
    || !['signedList', 'issuerName', 'signatureValue'].every(key => materialSpan(value[key], length))
    || !ecdsaSpans(value.ecdsaSignatures, length)) return false
  const info = value.info
  return typeof info.issuer === 'string' && info.issuer.length <= 8192 && nameId(info.issuerNameId)
    && isUnsignedCount(info.thisUpdate) && (info.nextUpdate === null || isUnsignedCount(info.nextUpdate) && info.nextUpdate >= info.thisUpdate)
    && (info.algorithm === null || isCertificateAlgorithm(info.algorithm))
    && (info.authorityKeyId === null || hex(info.authorityKeyId, 256)) && (info.number === null || hex(info.number))
    && (info.authoritySerial === null || hex(info.authoritySerial, 42)) && issuerNames(info.authorityIssuers)
    && (info.authoritySerial === null ? info.authorityIssuers.length === 0 : info.authorityIssuers.length > 0)
    && (info.deltaBase === null || hex(info.deltaBase)) && typeof info.onlyUserCertificates === 'boolean' && typeof info.onlyCaCertificates === 'boolean'
    && (!info.onlyUserCertificates || !info.onlyCaCertificates) && strings(info.unsupportedConstraints, 64)
    && distributionNames(info.scopeNames) && reasons(info.reasons)
    && typeof info.indirect === 'boolean' && (info.issuingPointDigest === null || nameId(info.issuingPointDigest))
    && (info.issuingPointDigest !== null || info.scopeNames.length === 0 && info.reasons === OFFICE_CRL_ALL_REASONS
      && !info.onlyUserCertificates && !info.onlyCaCertificates && !info.indirect)
    && isUnsignedCount(info.entriesScanned) && info.entriesScanned <= 100000
    && Array.isArray(info.revoked) && info.revoked.length <= Math.min(info.entriesScanned, 2048)
    && info.revoked.every(row => isWasmRecord(row) && hex(row.serialNumber) && isUnsignedCount(row.revokedAt) && nullableCount(row.invalidityDate)
      && [0, 1, 2, 3, 4, 5, 6, 8, 9, 10].includes(row.reason as number) && issuerNames(row.issuerNames)
      && (info.indirect ? row.issuerNames.length > 0 : row.issuerNames.length === 0))
}
type CrlEvidence = { revocationList: OfficeRevocationListMaterial; problem: null } | { revocationList: null; problem: string }
export function signatureCrlMetadata(value: unknown, context: WasmTaskControl, bytes: Uint8Array): OfficeSignatureEvidenceMetadata & CrlEvidence {
  if (!base(value, context, bytes) || value.timestamp !== null || value.ocspResponse !== null
    || !(value.problem === null ? revocationList(value.revocationList, bytes.byteLength)
      : typeof value.problem === 'string' && value.problem.length <= 8192 && value.revocationList === null && bytes.byteLength === 0)) {
    throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '证书吊销列表的来源或材料范围无效。')
  }
  return value as unknown as OfficeSignatureEvidenceMetadata & CrlEvidence
}
type TimestampEvidence = { timestamp: OfficeTimestampMaterial; problem: null } | { timestamp: null; problem: string }
function timestampMaterial(value: unknown, length: number): value is OfficeTimestampMaterial {
  return isWasmRecord(value) && isUnsignedCount(value.generatedAtMs) && value.generatedAtMs <= 253402300799999 && isCertificateAlgorithm(value.algorithm)
    && materialSpan(value.signedAttributes, length) && materialSpan(value.signatureValue, length, 16 * 1024)
    && ecdsaSpans(value.ecdsaSignatures, length) && Array.isArray(value.certificates) && value.certificates.length <= 64
    && value.certificates.every(item => certificate(item, length)) && isUnsignedCount(value.signerIndex) && value.signerIndex < value.certificates.length
    && (value.embeddedCertificateCount === undefined || isUnsignedCount(value.embeddedCertificateCount) && value.embeddedCertificateCount <= value.certificates.length)
    && Array.isArray(value.revocationLists) && value.revocationLists.length <= OFFICE_CRL_COUNT_LIMIT
    && value.revocationLists.every(range => materialSpan(range, length, OFFICE_CRL_FILE_LIMIT))
    && ocspSpans(value.ocspResponses, length)
}
export function signatureTimestampMetadata(value: unknown, context: WasmTaskControl, bytes: Uint8Array): OfficeSignatureEvidenceMetadata & TimestampEvidence {
  if (!base(value, context, bytes) || value.revocationList !== null || value.ocspResponse !== null
    || !(value.problem === null ? timestampMaterial(value.timestamp, bytes.byteLength)
      : typeof value.problem === 'string' && value.problem.length <= 8192 && value.timestamp === null && bytes.byteLength === 0)) {
    throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '时间戳的来源或材料范围无效。')
  }
  return value as unknown as OfficeSignatureEvidenceMetadata & TimestampEvidence
}
type OcspEvidence = { ocspResponse: OfficeOcspResponseMaterial; problem: null } | { ocspResponse: null; problem: string }
function ocspMaterial(value: unknown, length: number): value is OfficeOcspResponseMaterial {
  if (!isWasmRecord(value) || !isWasmRecord(value.info)
    || !materialSpan(value.signedResponse, length, OFFICE_OCSP_RESPONSE_LIMIT) || !materialSpan(value.signatureValue, length, 16 * 1024)
    || !ecdsaSpans(value.ecdsaSignatures, length) || !Array.isArray(value.certificates) || value.certificates.length > 16
    || !value.certificates.every(item => certificate(item, length))) return false
  const info = value.info, producedAt = info.producedAt
  return isUnsignedCount(producedAt) && (info.algorithm === null || isCertificateAlgorithm(info.algorithm))
    && (info.nonce === null || hex(info.nonce, 256))
    && (info.responderNameId === null ? exactHex(info.responderKeyHash, 40) : nameId(info.responderNameId) && info.responderKeyHash === null)
    && Array.isArray(info.statuses) && info.statuses.length > 0 && info.statuses.length <= 1024
    && info.statuses.every(row => {
      if (!isWasmRecord(row)) return false
      const algorithm = OFFICE_OCSP_CERT_ID_HASHES.findIndex(hash => hash === row.algorithm)
      return algorithm >= 0 && exactHex(row.issuerNameHash, ocspHashLengths[algorithm]!) && exactHex(row.issuerKeyHash, ocspHashLengths[algorithm]!)
        && hex(row.serialNumber) && isUnsignedCount(row.thisUpdate) && row.thisUpdate <= producedAt
        && (row.nextUpdate === null || isUnsignedCount(row.nextUpdate) && row.nextUpdate >= producedAt)
        && (row.status === 'revoked' ? isUnsignedCount(row.revokedAt) && row.revokedAt <= row.thisUpdate
          && (row.revocationReason === null || [0, 1, 2, 3, 4, 5, 6, 9, 10].includes(row.revocationReason as number))
          : (row.status === 'good' || row.status === 'unknown') && row.revokedAt === null && row.revocationReason === null)
    })
}
export function signatureOcspMetadata(value: unknown, context: WasmTaskControl, bytes: Uint8Array): OfficeSignatureEvidenceMetadata & OcspEvidence {
  if (!base(value, context, bytes) || value.revocationList !== null || value.timestamp !== null
    || !(value.problem === null ? ocspMaterial(value.ocspResponse, bytes.byteLength)
      : typeof value.problem === 'string' && value.problem.length <= 8192 && value.ocspResponse === null && bytes.byteLength === 0)) {
    throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', 'OCSP 回执的来源或材料范围无效。')
  }
  return value as unknown as OfficeSignatureEvidenceMetadata & OcspEvidence
}
export function signatureOcspQueryMetadata(value: unknown, context: WasmTaskControl, bytes: Uint8Array): OfficeSignatureEvidenceMetadata {
  if (!base(value, context, bytes) || value.ocspQuery !== true || value.problem !== null
    || value.revocationList !== null || value.timestamp !== null || value.ocspResponse !== null || bytes.length === 0 || bytes.length > 1024) {
    throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', 'OCSP 请求的来源或字节范围无效。')
  }
  return value as unknown as OfficeSignatureEvidenceMetadata
}
export function signatureMaterialBytes(buffer: Uint8Array, range: OfficeSignatureByteSpan): Uint8Array<ArrayBuffer> {
  if (!(buffer.buffer instanceof ArrayBuffer) || !span(range, buffer.byteLength)) {
    throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '签名材料范围已失效。')
  }
  return new Uint8Array(buffer.buffer, buffer.byteOffset + range.byteOffset, range.byteLength)
}
