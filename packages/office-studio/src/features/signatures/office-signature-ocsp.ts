import { certificateAuthorityMatches, certificateConstraintErrors } from './office-certificate-policy.ts'
import { ecdsaCoordinateBytes, sameMaterialBytes, verifyCertificate, verifyOfficeSignatureValue } from './office-signature-crypto.ts'
import type { LocatedOfficeCertificate } from './office-signature-crypto.ts'
import { signatureMaterialBytes } from './office-signature-material.ts'
import { officeCertificateSerialKey } from './office-signature-revocation.ts'
import type { OfficeCertificateRevocationCheck, OfficeRevocationCheck, OfficeRevocationEvidence } from './office-signature-revocation.ts'
import { addOfficeRevocationEvidence, officeRevocationEvidence } from './office-signature-revocation.ts'
import { OFFICE_OCSP_CERT_ID_HASHES } from './office-signature-types.ts'
import type { OfficeOcspCertificateStatus, OfficeOcspResponseMaterial } from './office-signature-types.ts'

export interface LocatedOcspResponse { material: OfficeOcspResponseMaterial; bytes: Uint8Array; source?: Uint8Array }

const OCSP_SIGNING = '1.3.6.1.5.5.7.3.9'
const MAX_REVOCATION_AGE_WITHOUT_NEXT_UPDATE = 24 * 60 * 60

function hasResponderIdentity(response: OfficeOcspResponseMaterial['info'], signer: LocatedOfficeCertificate): boolean {
  const info = signer.material.info
  return response.responderNameId !== null ? response.responderNameId === info.subjectNameId
    : response.responderKeyHash !== null && response.responderKeyHash === info.ocspIdentity?.publicKeys[0]
}

function matchesCertificate(row: OfficeOcspCertificateStatus, child: LocatedOfficeCertificate, issuer: LocatedOfficeCertificate): boolean {
  const digestIndex = OFFICE_OCSP_CERT_ID_HASHES.indexOf(row.algorithm)
  return digestIndex >= 0 && row.serialNumber === officeCertificateSerialKey(child.material.info.serialNumber)
    && row.issuerNameHash === child.material.info.ocspIdentity?.issuerNames[digestIndex]
    && row.issuerKeyHash === issuer.material.info.ocspIdentity?.publicKeys[digestIndex]
}

async function validResponder(crypto: SubtleCrypto, signer: LocatedOfficeCertificate, issuer: LocatedOfficeCertificate,
  producedAt: number, checkResponder?: OfficeRevocationCheck, evidence?: OfficeRevocationEvidence): Promise<boolean> {
  const info = signer.material.info, authority = issuer.material.info
  if (producedAt < info.notBefore || producedAt > info.notAfter || producedAt < authority.notBefore || producedAt > authority.notAfter) return false
  if (info.fingerprintSha256 === authority.fingerprintSha256) return true
  if (info.ocspSigningAllowed !== true || !info.extensions.extendedKeyUsage?.includes(OCSP_SIGNING)
    || certificateConstraintErrors(info).length || !certificateAuthorityMatches(info, authority)
    || !sameMaterialBytes(signatureMaterialBytes(signer.bytes, signer.material.issuerName),
      signatureMaterialBytes(issuer.bytes, issuer.material.subjectName))) return false
  if (!await verifyCertificate(crypto, signer, issuer)) return false
  if (info.extensions.ocspNoCheck) return true
  return (await checkResponder?.([signer, issuer], producedAt, evidence))?.status === 'good'
}

function freshAt(row: OfficeOcspCertificateStatus, producedAt: number, time: number): boolean {
  if (row.thisUpdate > time) return false
  if (row.nextUpdate === null) return row.status === 'revoked' && time - producedAt <= MAX_REVOCATION_AGE_WITHOUT_NEXT_UPDATE
  return row.nextUpdate >= time
}

/** Trust RFC 6960 material only for the exact child/issuer pair of a validated path. */
export function createOfficeOcspCheck(crypto: SubtleCrypto, responses: readonly LocatedOcspResponse[],
  supportCertificates: readonly LocatedOfficeCertificate[], checkedAt: number, checkResponder?: OfficeRevocationCheck): OfficeCertificateRevocationCheck {
  const bySerial = new Map<string, Array<{ response: LocatedOcspResponse; row: OfficeOcspCertificateStatus }>>()
  for (const response of responses) {
    if (response.material.info.producedAt > checkedAt) continue
    for (const row of response.material.info.statuses) {
      const entries = bySerial.get(row.serialNumber)
      if (entries) entries.push({ response, row })
      else bySerial.set(row.serialNumber, [{ response, row }])
    }
  }
  interface AuthorizedResponse { evidence?: OfficeRevocationEvidence }
  const cache = new WeakMap<LocatedOcspResponse, Map<string, Promise<AuthorizedResponse | undefined>>>()
  const certify = (response: LocatedOcspResponse, issuer: LocatedOfficeCertificate, capture: boolean): Promise<AuthorizedResponse | undefined> => {
    const fingerprint = `${issuer.material.info.fingerprintSha256}/${capture}`
    const known = cache.get(response) ?? new Map<string, Promise<AuthorizedResponse | undefined>>()
    cache.set(response, known)
    const existing = known.get(fingerprint)
    if (existing) return existing
    const { material, bytes } = response
    const result = (async () => {
      const algorithm = material.info.algorithm
      if (!algorithm || material.info.producedAt > checkedAt) return undefined
      const candidates = [issuer, ...material.certificates.map(item => ({ material: item, bytes })), ...supportCertificates]
      const distinct = new Map(candidates.map(signer => [signer.material.info.fingerprintSha256, signer]))
      for (const signer of distinct.values()) {
        if (!hasResponderIdentity(material.info, signer)) continue
        const value = algorithm.name === 'ECDSA'
          ? material.ecdsaSignatures.find(signature => signature.coordinateBytes === ecdsaCoordinateBytes(signer))?.bytes
          : material.signatureValue
        if (!value) continue
        try {
          const evidence = capture ? officeRevocationEvidence([signer]) : undefined
          if (await verifyOfficeSignatureValue(crypto, signer, algorithm, signatureMaterialBytes(bytes, value),
            signatureMaterialBytes(bytes, material.signedResponse))
            && await validResponder(crypto, signer, issuer, material.info.producedAt, checkResponder, evidence)) return { evidence }
        } catch { /* Check another authorized certificate with the same ResponderID. */ }
      }
      return undefined
    })()
    known.set(fingerprint, result)
    return result
  }
  return async (child, issuer, asOf, evidence) => {
    let latest: { update: number; produced: number; status: 'good' | 'unknown'; response: LocatedOcspResponse; authorization: AuthorizedResponse } | undefined
    for (const { response, row } of bySerial.get(officeCertificateSerialKey(child.material.info.serialNumber)) ?? []) {
      const info = response.material.info
      if (!matchesCertificate(row, child, issuer)) continue
      const historical = freshAt(row, info.producedAt, asOf)
      const confirmsEarlierRevocation = row.status === 'revoked' && row.revokedAt !== null && row.revokedAt <= asOf
        && (historical || freshAt(row, info.producedAt, checkedAt))
      if (!(historical || confirmsEarlierRevocation)) continue
      const authorization = await certify(response, issuer, !!evidence)
      if (!authorization) continue
      if (confirmsEarlierRevocation) return 'revoked'
      if (row.status === 'revoked') continue
      if (!latest || row.thisUpdate > latest.update || row.thisUpdate === latest.update
        && (info.producedAt > latest.produced || info.producedAt === latest.produced && row.status === 'unknown')) {
        latest = { update: row.thisUpdate, produced: info.producedAt, status: row.status, response, authorization }
      }
    }
    if (latest?.status === 'good' && evidence) {
      evidence.responses.add(latest.response)
      if (latest.authorization.evidence) addOfficeRevocationEvidence(evidence, latest.authorization.evidence)
    }
    return latest?.status ?? 'unknown'
  }
}
