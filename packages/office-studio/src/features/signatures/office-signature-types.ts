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
  privateKeyNotBefore: number | null
  privateKeyNotAfter: number | null
  handledCritical: string[]
  unsupportedConstraints: string[]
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
}
export interface OfficeSignatureVerification extends OfficeSignatureReport {
  status: 'valid' | 'invalid' | 'untrusted' | 'unsupported'
  cryptographicValid: boolean | null
  certificateValid: boolean
  trust: 'trusted' | 'untrusted' | 'invalid' | 'unsupported'
  /** Claimed XML signing time is authenticated content, not a trusted timestamp. */
  timestampTrust: 'notVerified'
  revocation: 'notChecked'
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
export interface OfficeSignatureRuntimeOptions {
  unitId: string
  baseRevision: number
  signal?: AbortSignal
  timeoutMs?: number
  budget?: Partial<WasmTaskBudget>
  trustedCertificates?: readonly Uint8Array[]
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
}
export interface OfficeSignatureOutcome {
  context: WasmTaskControl
  signatures: OfficeSignatureVerification[]
  packageSha256: string
  bytes?: Uint8Array
  createdPartName?: string
  metrics: WasmTaskMetrics
  materialAssembly: { copies: number; bytes: number }
}
export interface OfficeSignatureClient {
  inspect(bytes: Uint8Array, options: OfficeSignatureRuntimeOptions): Promise<OfficeSignatureOutcome>
  sign(bytes: Uint8Array, creation: OfficeSignatureCreation, options: OfficeSignatureRuntimeOptions): Promise<OfficeSignatureOutcome>
  remove(bytes: Uint8Array, partNames: readonly string[] | undefined, options: OfficeSignatureRuntimeOptions): Promise<OfficeSignatureOutcome>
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
  constructor(readonly code: string, message: string, readonly details?: string) {
    super(message); this.name = 'OfficeSignatureError'
  }
}
