import { certificateChain, verifyOfficeSignatureValue, ecdsaCoordinateBytes, sameMaterialBytes } from './office-signature-crypto.ts'
import type { LocatedOfficeCertificate } from './office-signature-crypto.ts'
import type { LocatedOcspResponse } from './office-signature-ocsp.ts'
import { signatureMaterialBytes } from './office-signature-material.ts'
import { OFFICE_CRL_ALL_REASONS } from './office-signature-types.ts'
import type { OfficeRevocationListMaterial, OfficeRevokedCertificate, OfficeSignatureRevocation } from './office-signature-types.ts'

export interface LocatedRevocationList { material: OfficeRevocationListMaterial; bytes: Uint8Array; source?: Uint8Array }
export interface OfficeRevocationResult { status: OfficeSignatureRevocation; errors: string[] }
export interface OfficeRevocationEvidence {
  certificates: Set<LocatedOfficeCertificate>
  lists: Set<LocatedRevocationList>
  responses: Set<LocatedOcspResponse>
}
export function officeRevocationEvidence(certificates: readonly LocatedOfficeCertificate[] = []): OfficeRevocationEvidence {
  return { certificates: new Set(certificates), lists: new Set(), responses: new Set() }
}
export function addOfficeRevocationEvidence(target: OfficeRevocationEvidence, source: OfficeRevocationEvidence): void {
  for (const certificate of source.certificates) target.certificates.add(certificate)
  for (const list of source.lists) target.lists.add(list)
  for (const response of source.responses) target.responses.add(response)
}
export type OfficeRevocationCheck = (path: readonly LocatedOfficeCertificate[], asOf: number, evidence?: OfficeRevocationEvidence) => Promise<OfficeRevocationResult>
export type OfficeCertificateRevocationCheck = (child: LocatedOfficeCertificate, issuer: LocatedOfficeCertificate, asOf: number,
  evidence?: OfficeRevocationEvidence) => Promise<'good' | 'revoked' | 'unknown'>

const compareHex = (left: string, right: string) => left.length - right.length || (left === right ? 0 : left < right ? -1 : 1)
export const officeCertificateSerialKey = (serial: string) => serial.replace(/^(?:00)+(?=..)/, '')
const scope = (info: CrlInfo) => info.issuingPointDigest ?? ''

function newer(left: OfficeRevocationListMaterial['info'], right: OfficeRevocationListMaterial['info']): number {
  if (left.number && right.number) return compareHex(left.number, right.number) || left.thisUpdate - right.thisUpdate
  return Number(!!left.number) - Number(!!right.number) || left.thisUpdate - right.thisUpdate
}

function applicable(list: LocatedRevocationList, issuer: LocatedOfficeCertificate, child: LocatedOfficeCertificate, asOf: number): boolean {
  const info = list.material.info, parent = issuer.material.info
  return parent.crlSigningAllowed === true && info.algorithm !== null && info.unsupportedConstraints.length === 0
    && info.thisUpdate <= asOf && info.nextUpdate !== null && info.nextUpdate >= asOf
    && (info.authorityKeyId === null || parent.extensions.subjectKeyId === null || info.authorityKeyId === parent.extensions.subjectKeyId)
    && (info.authoritySerial === null || officeCertificateSerialKey(info.authoritySerial) === officeCertificateSerialKey(parent.serialNumber))
    && (!info.authorityIssuers.length || !!parent.issuerNameId && info.authorityIssuers.includes(parent.issuerNameId))
    && (!info.onlyUserCertificates || !child.material.info.isCa) && (!info.onlyCaCertificates || child.material.info.isCa)
    && sameMaterialBytes(signatureMaterialBytes(list.bytes, list.material.issuerName), signatureMaterialBytes(issuer.bytes, issuer.material.subjectName))
}

type CrlInfo = OfficeRevocationListMaterial['info']
interface ApplicableCrl {
  info: CrlInfo
  reasons: number
  list: LocatedRevocationList
  delegatedEvidence?: OfficeRevocationEvidence
}

function applicableReasons(info: CrlInfo, child: LocatedOfficeCertificate, delegated: boolean): number {
  const points = child.material.info.extensions.crlDistributionPoints ?? []
  if (!points.length) return delegated || info.scopeNames.length ? 0 : info.reasons
  let covered = 0
  for (const point of points) {
    const issuerMatches = point.direct ? !delegated : info.indirect && point.issuerNames?.includes(info.issuerNameId)
    if (issuerMatches && (!info.scopeNames.length || point.names.some(name => info.scopeNames.includes(name)))) {
      covered |= info.reasons & point.reasons
    }
  }
  return covered
}

function inspectLists(candidates: ApplicableCrl[], serial: string, issuerNameId: string | undefined, asOf: number,
  evidence?: OfficeRevocationEvidence): { covered: boolean; revoked: boolean } {
  candidates.sort((left, right) => newer(right.info, left.info))
  const scopes = new Set<string>()
  let covered = 0
  const effectiveDate = (row: OfficeRevokedCertificate) => row.reason === 8 ? row.revokedAt : Math.min(row.revokedAt, row.invalidityDate ?? row.revokedAt)
  const reasonsBit = (reason: number) => reason === 0 ? OFFICE_CRL_ALL_REASONS : 1 << (reason >= 9 ? reason - 2 : reason)
  const record = (candidate: ApplicableCrl) => {
    if (!evidence) return
    evidence.lists.add(candidate.list)
    if (candidate.delegatedEvidence) addOfficeRevocationEvidence(evidence, candidate.delegatedEvidence)
  }
  for (const candidate of candidates) {
    const { info: base, reasons } = candidate
    const listScope = `${base.issuerNameId}/${scope(base)}`
    if (base.deltaBase !== null || scopes.has(listScope)) continue
    scopes.add(listScope)
    const delta = candidates.find(({ info }) => info.deltaBase && info.number && base.number
      && info.issuerNameId === base.issuerNameId && scope(info) === scope(base)
      && info.authoritySerial === base.authoritySerial && info.authorityIssuers.join(',') === base.authorityIssuers.join(',')
      && info.authorityKeyId === base.authorityKeyId && info.thisUpdate >= base.thisUpdate
      && compareHex(info.deltaBase, base.number) <= 0 && compareHex(info.number, base.number) > 0)
    const applies = (row: OfficeRevokedCertificate) => row.serialNumber === serial
      && (!base.indirect || !!issuerNameId && row.issuerNames.includes(issuerNameId))
    const original = base.revoked.find(applies)
    const update = delta?.info.revoked.find(row => applies(row) && effectiveDate(row) <= asOf)
    const entry = update?.reason === 8 && original?.reason !== 6 ? original : update ?? original
    record(candidate)
    if (delta) record(delta)
    if (entry && entry.reason !== 8 && (reasonsBit(entry.reason) & reasons) && effectiveDate(entry) <= asOf) {
      return { covered: true, revoked: true }
    }
    covered |= reasons
  }
  return { covered: covered === OFFICE_CRL_ALL_REASONS, revoked: false }
}

export function createOfficeRevocationCheck(crypto: SubtleCrypto, lists: readonly LocatedRevocationList[], errors: readonly string[] = [],
  checkedAt?: number, supportCertificates: readonly LocatedOfficeCertificate[] = [], ocsp?: OfficeCertificateRevocationCheck,
  onlineOcsp?: OfficeCertificateRevocationCheck): OfficeRevocationCheck {
  const cache = new WeakMap<LocatedOfficeCertificate, Map<LocatedRevocationList, Promise<boolean>>>()
  const authenticate = (list: LocatedRevocationList, issuer: LocatedOfficeCertificate): Promise<boolean> => {
    const known = cache.get(issuer) ?? new Map<LocatedRevocationList, Promise<boolean>>()
    cache.set(issuer, known)
    const existing = known.get(list)
    if (existing) return existing
    const check = (async () => {
      const { material, bytes } = list
      const algorithm = material.info.algorithm
      if (!algorithm) return false
      const signature = algorithm.name === 'ECDSA'
        ? material.ecdsaSignatures.find(item => item.coordinateBytes === ecdsaCoordinateBytes(issuer))?.bytes
        : material.signatureValue
      return !!signature && verifyOfficeSignatureValue(crypto, issuer, algorithm,
        signatureMaterialBytes(bytes, signature), signatureMaterialBytes(bytes, material.signedList))
    })().catch(() => false)
    known.set(list, check)
    return check
  }
  const delegatePaths = new Map<string, Promise<{ trusted: boolean; evidence?: OfficeRevocationEvidence }>>()
  const checkDelegate = (issuer: LocatedOfficeCertificate, path: readonly LocatedOfficeCertificate[], time: number,
    capture: boolean): Promise<{ trusted: boolean; evidence?: OfficeRevocationEvidence }> => {
    const anchor = path.at(-1)!
    const key = `${issuer.material.info.fingerprintSha256}/${anchor.material.info.fingerprintSha256}/${time}/${capture}`
    let result = delegatePaths.get(key)
    if (!result) {
      const direct = createOfficeRevocationCheck(crypto, lists.filter(list => !list.material.info.indirect), [], checkedAt)
      result = certificateChain(crypto, issuer, [...supportCertificates, ...path], [anchor], time, null, direct, capture)
        .then(result => ({ trusted: result.trust === 'trusted' && (
          issuer.material.info.fingerprintSha256 === anchor.material.info.fingerprintSha256 || result.revocation?.status === 'good'),
          evidence: result.evidence }))
      delegatePaths.set(key, result)
    }
    return result
  }
  return async (path, asOf, evidence) => {
    let covered = 0
    for (let index = 0; index + 1 < path.length; index++) {
      const child = path[index]!, issuer = path[index + 1]!
      const atSigning: ApplicableCrl[] = [], current: ApplicableCrl[] = []
      for (const list of lists) {
        const info = list.material.info
        const delegates = info.indirect && applicableReasons(info, child, true) ? [...supportCertificates, ...path] : []
        for (const signer of [issuer, ...delegates]) {
          const delegated = signer.material.info.fingerprintSha256 !== issuer.material.info.fingerprintSha256
          if (delegated && signer.material.info.subjectNameId !== info.issuerNameId) continue
          const reasons = applicableReasons(info, child, delegated)
          if (!reasons) continue
          const historical = applicable(list, signer, child, asOf)
          const fresh = checkedAt !== undefined && checkedAt > asOf && applicable(list, signer, child, checkedAt)
          if (!(historical || fresh) || !await authenticate(list, signer)) continue
          const delegate = delegated ? await checkDelegate(signer, path, info.thisUpdate, !!evidence) : undefined
          if (delegate && !delegate.trusted) continue
          const candidate = { info, reasons, list, delegatedEvidence: delegate?.evidence }
          if (historical) atSigning.push(candidate)
          if (fresh) current.push(candidate)
          break
        }
      }
      const serial = officeCertificateSerialKey(child.material.info.serialNumber)
      const issuerNameId = child.material.info.issuerNameId
      const history = inspectLists(atSigning, serial, issuerNameId, asOf, evidence)
      // Current evidence can reveal earlier compromise, even when a current
      // list cannot prove historical coverage for an expired certificate.
      const crlRevoked = history.revoked || inspectLists(current, serial, issuerNameId, asOf, evidence).revoked
      let response = crlRevoked ? 'revoked' : await ocsp?.(child, issuer, asOf, evidence)
      if (!history.covered && (!response || response === 'unknown')) response = await onlineOcsp?.(child, issuer, asOf, evidence)
      if (response === 'revoked') {
        return { status: 'revoked', errors: [`SIGNATURE_CERTIFICATE_REVOKED: ${child.material.info.subject} (${child.material.info.serialNumber})`] }
      }
      if (history.covered || response === 'good') covered++
    }
    if (covered > 0 && covered === path.length - 1) return { status: 'good', errors: [] }
    return { status: 'unknown', errors: [...errors, 'SIGNATURE_REVOCATION_UNKNOWN: 缺少覆盖完整证书链的有效吊销证据。'] }
  }
}
