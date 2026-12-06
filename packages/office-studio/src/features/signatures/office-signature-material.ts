import { isBoundaryCopyStats, isUnsignedCount, isWasmRecord, matchesWasmTaskControl } from '../../platform/wasm/task-protocol.ts'
import type { WasmTaskControl } from '../../platform/wasm/task-protocol.ts'
import type { OfficeCertificateMaterial, OfficeCertificateVerificationAlgorithm, OfficeSignatureAlgorithm, OfficeSignatureByteSpan,
  OfficeSignatureCertificate, OfficeSignatureInspectionMetadata, OfficeSignatureMaterial, OfficeSignaturePreparationMetadata,
  OfficeSignatureReport, OfficeSignatureVerification } from './office-signature-types.ts'
import { OfficeSignatureError } from './office-signature-types.ts'

const names = ['RSASSA-PKCS1-v1_5', 'RSA-PSS', 'ECDSA'], hashes = ['SHA-1', 'SHA-224', 'SHA-256', 'SHA-384', 'SHA-512']
const strings = (value: unknown, count = 65536): value is string[] => Array.isArray(value) && value.length <= count
  && value.every(item => typeof item === 'string' && item.length <= 8192)
const nullableString = (value: unknown): value is string | null => value === null || typeof value === 'string' && value.length <= 8192
const nullableCount = (value: unknown): value is number | null => value === null || isUnsignedCount(value)
function extensions(value: unknown): boolean {
  return isWasmRecord(value) && ['subjectKeyId', 'authorityKeyId', 'authoritySerial'].every(key => value[key] === null
    || typeof value[key] === 'string' && /^[0-9a-f]+$/.test(value[key]) && value[key].length <= 256)
    && strings(value.authorityIssuers, 256) && (value.extendedKeyUsage === null || strings(value.extendedKeyUsage, 64) && value.extendedKeyUsage.length > 0)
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
  && typeof value.fingerprintSha256 === 'string' && /^[0-9a-f]{64}$/.test(value.fingerprintSha256)
  && nullableString(value.namedCurve) && (value.verificationAlgorithm === null || isCertificateAlgorithm(value.verificationAlgorithm))
  && isUnsignedCount(value.notBefore) && isUnsignedCount(value.notAfter) && value.notBefore <= value.notAfter
  && ['digitalSignatureAllowed', 'certificateSigningAllowed', 'isCa'].every(key => typeof value[key] === 'boolean')
  && nullableCount(value.pathLengthConstraint) && strings(value.criticalExtensions, 64)
export const isOfficeSignatureReport = (value: unknown): value is OfficeSignatureReport => isWasmRecord(value)
  && typeof value.partName === 'string' && value.partName.length <= 4096 && typeof value.signatureId === 'string' && value.signatureId.length <= 4096
  && nullableString(value.signingTime) && nullableString(value.purpose) && (value.signatureAlgorithm === null || isOfficeSignatureAlgorithm(value.signatureAlgorithm))
  && typeof value.integrityValid === 'boolean' && typeof value.coverageComplete === 'boolean'
  && strings(value.unsignedParts) && strings(value.unsignedRelationships) && strings(value.errors)
  && Array.isArray(value.references) && value.references.length <= 65536 && value.references.every(reference => isWasmRecord(reference)
    && typeof reference.uri === 'string' && reference.uri.length <= 8192 && ['signedInfo', 'manifest'].includes(String(reference.scope))
    && typeof reference.digestValid === 'boolean' && nullableString(reference.error))
export const isOfficeSignatureVerification = (value: unknown): value is OfficeSignatureVerification => isOfficeSignatureReport(value)
  && isWasmRecord(value) && ['valid', 'invalid', 'untrusted', 'unsupported'].includes(String(value.status))
  && (value.cryptographicValid === null || typeof value.cryptographicValid === 'boolean') && typeof value.certificateValid === 'boolean'
  && ['trusted', 'untrusted', 'invalid', 'unsupported'].includes(String(value.trust))
  && value.timestampTrust === 'notVerified' && value.revocation === 'notChecked' && nullableCount(value.signerCertificateIndex)
  && Array.isArray(value.certificates) && value.certificates.length <= 32 && value.certificates.every(isOfficeSignatureCertificate)
  && (value.signerCertificateIndex === null || value.signerCertificateIndex < value.certificates.length)
  && typeof value.verifiedAt === 'string' && Number.isFinite(Date.parse(value.verifiedAt))

function span(value: unknown, length: number): value is OfficeSignatureByteSpan {
  return isWasmRecord(value) && isUnsignedCount(value.byteOffset) && isUnsignedCount(value.byteLength)
    && value.byteOffset <= length && value.byteLength <= length - value.byteOffset
}
function certificate(value: unknown, length: number): value is OfficeCertificateMaterial {
  return isWasmRecord(value) && isOfficeSignatureCertificate(value.info)
    && ['der', 'publicKey', 'signedCertificate', 'certificateSignature', 'subjectName', 'issuerName'].every(key => span(value[key], length))
    && Array.isArray(value.ecdsaSignatures) && value.ecdsaSignatures.length <= 3 && value.ecdsaSignatures.every(item => isWasmRecord(item)
      && [32, 48, 66].includes(Number(item.coordinateBytes)) && span(item.bytes, length) && item.bytes.byteLength === Number(item.coordinateBytes) * 2)
}
function material(value: unknown, length: number): value is OfficeSignatureMaterial {
  return isWasmRecord(value) && span(value.signedInfo, length) && span(value.signatureValue, length)
    && Array.isArray(value.certificates) && value.certificates.length <= 32 && value.certificates.every(item => certificate(item, length))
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
export function signatureMaterialBytes(buffer: Uint8Array, range: OfficeSignatureByteSpan): Uint8Array<ArrayBuffer> {
  if (!(buffer.buffer instanceof ArrayBuffer) || !span(range, buffer.byteLength)) {
    throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '签名材料范围已失效。')
  }
  return new Uint8Array(buffer.buffer, buffer.byteOffset + range.byteOffset, range.byteLength)
}
