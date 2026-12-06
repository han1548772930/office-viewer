import { certificateChain, ecdsaCoordinateBytes, verifyOfficeSignatureValue } from './office-signature-crypto.ts'
import type { LocatedOfficeCertificate } from './office-signature-crypto.ts'
import type { LocatedOfficeTimestamp } from './office-signature-evidence.ts'
import { signatureMaterialBytes } from './office-signature-material.ts'
import type { OfficeRevocationCheck, OfficeRevocationEvidence } from './office-signature-revocation.ts'
import type { OfficeSignatureTimestampTrust } from './office-signature-types.ts'

const TIMESTAMP_PURPOSE = '1.3.6.1.5.5.7.3.8'
const TSA_PURPOSES = new Set([TIMESTAMP_PURPOSE])

export interface OfficeTimestampResult {
  trust: OfficeSignatureTimestampTrust
  generatedAtMs?: number
  authority?: string
  errors: string[]
  evidence?: OfficeRevocationEvidence
}

export async function verifyOfficeTimestamp(crypto: SubtleCrypto, token: LocatedOfficeTimestamp,
  roots: LocatedOfficeCertificate[], verifiedAtMs: number, checkRevocation?: OfficeRevocationCheck,
  requireRevocation = false, captureEvidence = false): Promise<OfficeTimestampResult> {
  const { material, bytes } = token
  const certificates = material.certificates.map(certificate => ({ material: certificate, bytes }))
  const signer = certificates[material.signerIndex]!
  const info = signer.material.info
  const usage = info.extensions.extendedKeyUsage
  if (material.generatedAtMs > verifiedAtMs || info.isCa || usage?.length !== 1 || usage[0] !== TIMESTAMP_PURPOSE
    || !info.criticalExtensions.includes('2.5.29.37')) {
    return { trust: 'invalid', errors: ['SIGNATURE_TIMESTAMP_CERTIFICATE: 时间戳时间或专用证书用途无效。'] }
  }
  const signature = material.algorithm.name === 'ECDSA'
    ? material.ecdsaSignatures.find(item => item.coordinateBytes === ecdsaCoordinateBytes(signer))?.bytes
    : material.signatureValue
  if (!signature) return { trust: 'invalid', errors: ['SIGNATURE_INVALID_TIMESTAMP: 时间戳签名编码与证书不匹配。'] }
  try {
    if (!await verifyOfficeSignatureValue(crypto, signer, material.algorithm, signatureMaterialBytes(bytes, signature),
      signatureMaterialBytes(bytes, material.signedAttributes))) {
      return { trust: 'invalid', errors: ['SIGNATURE_INVALID_TIMESTAMP: 时间戳签名校验失败。'] }
    }
  } catch {
    return { trust: 'unsupported', errors: ['SIGNATURE_UNSUPPORTED_TIMESTAMP: 无法使用此时间戳签名算法。'] }
  }
  const chain = await certificateChain(crypto, signer, certificates, roots, material.generatedAtMs / 1000, TSA_PURPOSES, checkRevocation, captureEvidence)
  if (chain.trust !== 'trusted' || requireRevocation && chain.revocation?.status !== 'good') {
    return {
      trust: chain.trust === 'trusted' ? 'untrusted' : chain.trust,
      errors: ['SIGNATURE_TIMESTAMP_TRUST: 时间戳颁发者的证书链未获信任。', ...chain.errors, ...(chain.revocation?.errors ?? [])],
    }
  }
  return { trust: 'trusted', generatedAtMs: material.generatedAtMs, authority: info.subject, errors: [], evidence: chain.evidence }
}

export function preferredOfficeTimestamp(current: OfficeTimestampResult, candidate: OfficeTimestampResult): OfficeTimestampResult {
  if (current.trust === 'trusted' && candidate.trust === 'trusted') {
    return candidate.generatedAtMs! < current.generatedAtMs! ? candidate : current
  }
  const priority = { notVerified: 0, unsupported: 1, invalid: 2, untrusted: 3, trusted: 4 }
  const preferred = priority[candidate.trust] > priority[current.trust] ? candidate : current
  if (preferred.trust === 'trusted') return preferred
  return { ...preferred, errors: [...new Set([...current.errors, ...candidate.errors])] }
}
