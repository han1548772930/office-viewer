import type { BoundaryCopyStats, WasmTaskBudget, WasmTaskControl, WasmTaskMetrics } from '../../platform/wasm/task-protocol.ts'

export interface OfficeSignatureAlgorithm {
  uri: string
  name: 'RSASSA-PKCS1-v1_5' | 'RSA-PSS' | 'ECDSA'
  hash: 'SHA-1' | 'SHA-224' | 'SHA-256' | 'SHA-384' | 'SHA-512'
  saltLength: number | null
}
export interface OfficeCertificateVerificationAlgorithm {
  name: OfficeSignatureAlgorithm['name']
  hash: OfficeSignatureAlgorithm['hash']
  saltLength: number | null
  maskHash: OfficeSignatureAlgorithm['hash'] | null
}
export interface OfficeSignatureCertificate {
  extensions: OfficeCertificateExtensions
  subject: string
  issuer: string
  subjectNameId?: string
  issuerNameId?: string
  ocspIdentity?: { issuerNames: string[]; publicKeys: string[] } | null
  serialNumber: string
  fingerprintSha256: string
  publicKeyAlgorithm: string
  namedCurve: string | null
  certificateSignatureAlgorithm: string
  verificationAlgorithm: OfficeCertificateVerificationAlgorithm | null
  notBefore: number
  notAfter: number
  digitalSignatureAllowed: boolean
  certificateSigningAllowed: boolean
  crlSigningAllowed?: boolean
  ocspSigningAllowed?: boolean
  isCa: boolean
  pathLengthConstraint: number | null
  criticalExtensions: string[]
}
export interface OfficeCertificateExtensions {
  subjectKeyId: string | null
  authorityKeyId: string | null
  authoritySerial: string | null
  authorityIssuers: string[]
  extendedKeyUsage: string[] | null
  crlDistributionPoints?: OfficeCertificateCrlDistributionPoint[]
  ocspNoCheck?: boolean
  privateKeyNotBefore: number | null
  privateKeyNotAfter: number | null
  handledCritical: string[]
  unsupportedConstraints: string[]
}
export interface OfficeCertificateCrlDistributionPoint {
  names: string[]
  reasons: number
  direct: boolean
  issuerNames?: string[]
}
export interface OfficeSignatureReference {
  uri: string
  scope: 'signedInfo' | 'manifest'
  digestValid: boolean
  error: string | null
}
export interface OfficeSignatureReport {
  partName: string
  signatureId: string
  signingTime: string | null
  purpose: string | null
  signatureAlgorithm: OfficeSignatureAlgorithm | null
  integrityValid: boolean
  coverageComplete: boolean
  references: OfficeSignatureReference[]
  unsignedParts: string[]
  unsignedRelationships: string[]
  errors: string[]
  missingExternalReferences?: string[]
  validationReferences?: OfficeSignatureValidationReferences | null
}
export type OfficeSignatureRevocation = 'notChecked' | 'good' | 'revoked' | 'unknown'
export type OfficeSignatureTimestampTrust = 'notVerified' | 'trusted' | 'untrusted' | 'invalid' | 'unsupported'
export type OfficeSignatureValidationReferences = 'matched' | 'unresolved' | 'invalid' | 'unsupported'
export type OfficeSignatureValidationTimestampKind = 'signatureAndReferences' | 'references' | 'archive'
export interface OfficeSignatureValidationTimestamp {
  kind: OfficeSignatureValidationTimestampKind
  trust: Exclude<OfficeSignatureTimestampTrust, 'notVerified'>
  time?: string
  authority?: string
  errors: string[]
}

export interface OfficeSignatureVerification extends OfficeSignatureReport {
  status: 'valid' | 'invalid' | 'untrusted' | 'unsupported'
  cryptographicValid: boolean | null
  certificateValid: boolean
  trust: 'trusted' | 'untrusted' | 'invalid' | 'unsupported'
  timestampTrust: OfficeSignatureTimestampTrust
  /** UTC generation time from the verified RFC 3161 token. */
  trustedTimestamp?: string
  timestampAuthority?: string
  validationTimestamps?: OfficeSignatureValidationTimestamp[]
  revocation: OfficeSignatureRevocation
  signerCertificateIndex: number | null
  certificates: OfficeSignatureCertificate[]
  verifiedAt: string
}
export interface OfficeSignatureProgress {
  stage: 'loading' | 'references' | 'certificates' | 'signing' | 'verifying' | 'writing'
  message: string
  completed?: number
  total?: number
}
export interface OfficeSignatureExternalReference {
  /** Resource URI after XML Base resolution, without its fragment. */
  uri: string
  bytes: Uint8Array
}
export interface OfficeSignatureRuntimeOptions {
  unitId: string
  baseRevision: number
  signal?: AbortSignal
  timeoutMs?: number
  budget?: Partial<WasmTaskBudget>
  trustedCertificates?: readonly Uint8Array[]
  /** Explicit trust anchors for RFC 3161 authorities. */
  trustedTimestampCertificates?: readonly Uint8Array[]
  /** Locally supplied DER or PEM X.509 CRLs. CRLs never establish trust in an issuer. */
  revocationLists?: readonly Uint8Array[]
  /** DER BasicOCSPResponse or OCSPResponse values captured for offline verification. */
  ocspResponses?: readonly Uint8Array[]
  /** Detached reference payloads for local verification and archive renewal. */
  externalReferences?: readonly OfficeSignatureExternalReference[]
  /** Explicit RFC 6960 HTTP endpoint for filling missing revocation evidence. */
  ocspResponderUrl?: string
  /** Additional issuer certificates for delegated CRLs. Trust comes from the existing path anchor. */
  revocationIssuerCertificates?: readonly Uint8Array[]
  /** Require current CRL coverage for the certificate path before reporting validity. */
  requireRevocation?: boolean
  isCurrent?: (context: WasmTaskControl) => boolean
  onProgress?: (progress: OfficeSignatureProgress) => void
  /** Explicit inspection time supports historical review; signing uses now. */
  verificationTime?: string
}
export interface OfficeSignatureCreation {
  /** PKCS8 bytes are copied to the Worker and cleared after import. A provided
   * CryptoKey remains caller-owned and never enters snapshots/command observers. */
  privateKey: CryptoKey | Uint8Array
  /** UTF-8 password bytes for encrypted PKCS8; copied, transferred and cleared.
   * Caller-owned input remains the caller's responsibility to wipe. */
  privateKeyPassword?: Uint8Array
  /** PKCS12 contains its certificate chain. Defaults to PKCS8 for existing callers. */
  keyFormat?: 'pkcs8' | 'pkcs12'
  /** Zero-based private-key bag index; OpenSSL/ONLYOFFICE select the first by default. */
  pkcs12KeyIndex?: number
  certificates?: Uint8Array
  purpose?: string
  setupId?: string
  signatureAlgorithm?: string
  /** Optional RFC 3161 endpoint. The TSP request contains a signature-value digest and nonce. */
  timestampAuthorityUrl?: string
}
export interface OfficeSignatureArchiveRequest {
  /** OPC part name from a verification report. */
  partName: string
  /** RFC 3161 endpoint for the new archive timestamp. */
  timestampAuthorityUrl: string
}
export interface OfficeSignatureOutcome {
  context: WasmTaskControl
  signatures: OfficeSignatureVerification[]
  packageSha256: string
  bytes?: Uint8Array
  createdPartName?: string
  archivedPartName?: string
  metrics: WasmTaskMetrics
  materialAssembly: { copies: number; bytes: number }
}
export interface OfficeSignatureClient {
  inspect(bytes: Uint8Array, options: OfficeSignatureRuntimeOptions): Promise<OfficeSignatureOutcome>
  sign(bytes: Uint8Array, creation: OfficeSignatureCreation, options: OfficeSignatureRuntimeOptions): Promise<OfficeSignatureOutcome>
  remove(bytes: Uint8Array, partNames: readonly string[] | undefined, options: OfficeSignatureRuntimeOptions): Promise<OfficeSignatureOutcome>
  /** Optional for existing replaceable signature backends. */
  archive?(bytes: Uint8Array, request: OfficeSignatureArchiveRequest, options: OfficeSignatureRuntimeOptions): Promise<OfficeSignatureOutcome>
  dispose(): void
}

/** All ranges point into an independent public-material ArrayBuffer. */
export interface OfficeSignatureByteSpan { byteOffset: number; byteLength: number }
export interface OfficeCertificateMaterial {
  info: OfficeSignatureCertificate
  der: OfficeSignatureByteSpan
  publicKey: OfficeSignatureByteSpan
  signedCertificate: OfficeSignatureByteSpan
  certificateSignature: OfficeSignatureByteSpan
  subjectName: OfficeSignatureByteSpan
  issuerName: OfficeSignatureByteSpan
  ecdsaSignatures: Array<{ coordinateBytes: number; bytes: OfficeSignatureByteSpan }>
}
export interface OfficeSignatureMaterial {
  signedInfo: OfficeSignatureByteSpan
  signatureValue: OfficeSignatureByteSpan
  certificates: OfficeCertificateMaterial[]
  signerIndexes?: number[] | null
  revocationLists?: OfficeSignatureByteSpan[]
  ocspResponses?: OfficeSignatureByteSpan[]
  revocationProblems?: string[]
  timestamps?: Array<{ token: OfficeSignatureByteSpan; signedXml: OfficeSignatureByteSpan; kind?: 'signature'; propertyIndex?: number; detached?: boolean }>
  timestampProblems?: string[]
  validationTimestamps?: Array<{ token: OfficeSignatureByteSpan; signedXml: OfficeSignatureByteSpan; kind: OfficeSignatureValidationTimestampKind;
    propertyIndex?: number; detached?: boolean; precedingValidationIndexes?: number[] }>
  validationTimestampProblems?: string[]
  timestampValidationValues?: {
    certificates: OfficeSignatureByteSpan[]
    revocationLists: OfficeSignatureByteSpan[]
    ocspResponses: OfficeSignatureByteSpan[]
    problems: string[]
  } | null
}
export const OFFICE_CRL_FILE_LIMIT = 6 * 1024 * 1024
export const OFFICE_CRL_COUNT_LIMIT = 16
export const OFFICE_CRL_ALL_REASONS = 0x1fe
export const OFFICE_OCSP_RESPONSE_LIMIT = 512 * 1024
export const OFFICE_OCSP_COUNT_LIMIT = 16
export const OFFICE_OCSP_CERT_ID_HASHES = ['SHA-1', 'SHA-224', 'SHA-256', 'SHA-384', 'SHA-512'] as const
export const OFFICE_TIMESTAMP_BYTE_LIMIT = 512 * 1024
export const OFFICE_TIMESTAMP_INPUT_LIMIT = 1024 * 1024
export const OFFICE_TIMESTAMP_COUNT_LIMIT = 8
export interface OfficeRevokedCertificate {
  serialNumber: string
  revokedAt: number
  invalidityDate: number | null
  reason: number
  issuerNames: string[]
}
export interface OfficeRevocationListMaterial {
  info: {
    issuer: string
    issuerNameId: string
    thisUpdate: number
    nextUpdate: number | null
    algorithm: OfficeCertificateVerificationAlgorithm | null
    authorityKeyId: string | null
    authoritySerial: string | null
    authorityIssuers: string[]
    number: string | null
    deltaBase: string | null
    onlyUserCertificates: boolean
    onlyCaCertificates: boolean
    indirect: boolean
    scopeNames: string[]
    issuingPointDigest: string | null
    reasons: number
    unsupportedConstraints: string[]
    entriesScanned: number
    revoked: OfficeRevokedCertificate[]
  }
  signedList: OfficeSignatureByteSpan
  issuerName: OfficeSignatureByteSpan
  signatureValue: OfficeSignatureByteSpan
  ecdsaSignatures: Array<{ coordinateBytes: number; bytes: OfficeSignatureByteSpan }>
}
export interface OfficeSignatureEvidenceMetadata {
  context: WasmTaskControl
  byteLength: number
  materialAssembly: { copies: number; bytes: number }
  transfer: BoundaryCopyStats
}
export interface OfficeTimestampMaterial {
  generatedAtMs: number
  algorithm: OfficeCertificateVerificationAlgorithm
  signedAttributes: OfficeSignatureByteSpan
  signatureValue: OfficeSignatureByteSpan
  ecdsaSignatures: OfficeRevocationListMaterial['ecdsaSignatures']
  signerIndex: number
  certificates: OfficeCertificateMaterial[]
  embeddedCertificateCount?: number
  revocationLists: OfficeSignatureByteSpan[]
  ocspResponses: OfficeSignatureByteSpan[]
}
export interface OfficeOcspCertificateStatus {
  algorithm: typeof OFFICE_OCSP_CERT_ID_HASHES[number]
  issuerNameHash: string
  issuerKeyHash: string
  serialNumber: string
  status: 'good' | 'revoked' | 'unknown'
  thisUpdate: number
  nextUpdate: number | null
  revokedAt: number | null
  revocationReason: number | null
}
export interface OfficeOcspResponseMaterial {
  info: {
    responderNameId: string | null
    responderKeyHash: string | null
    producedAt: number
    nonce?: string | null
    algorithm: OfficeCertificateVerificationAlgorithm | null
    statuses: OfficeOcspCertificateStatus[]
  }
  signedResponse: OfficeSignatureByteSpan
  signatureValue: OfficeSignatureByteSpan
  ecdsaSignatures: OfficeRevocationListMaterial['ecdsaSignatures']
  certificates: OfficeCertificateMaterial[]
}
export interface OfficeSignatureInspectionMetadata {
  context: WasmTaskControl
  reports: OfficeSignatureReport[]
  signatures: OfficeSignatureMaterial[]
  certificates: OfficeCertificateMaterial[]
  byteLength: number
  materialAssembly: { copies: number; bytes: number }
  transfer: BoundaryCopyStats
}
export interface OfficeSignaturePreparationMetadata {
  context: WasmTaskControl
  signaturePart: string
  signatureAlgorithm: OfficeSignatureAlgorithm
  signingMaterial: OfficeSignatureMaterial
  byteLength: number
  materialAssembly: { copies: number; bytes: number }
  transfer: BoundaryCopyStats
}
export class OfficeSignatureError extends Error {
  readonly code: string
  readonly details?: string

  constructor(code: string, message: string, details?: string) {
    super(message)
    this.name = 'OfficeSignatureError'
    this.code = code
    this.details = details
  }
}
