import type { OfficeSignatureCertificate } from './office-signature-types.ts'

// RFC 9336 documents the legacy code/email purposes used for document signing.
// Native Microsoft, Adobe and standards-track document purposes are explicit.
export const OFFICE_DOCUMENT_KEY_PURPOSES: ReadonlySet<string> = new Set([
  '1.3.6.1.5.5.7.3.36', '1.3.6.1.4.1.311.10.3.12', '1.2.840.113583.1.1.5', '1.3.6.1.5.5.7.3.3', '1.3.6.1.5.5.7.3.4',
])
const handledCritical = new Set(['2.5.29.15', '2.5.29.19', '2.5.29.14', '2.5.29.35', '2.5.29.37', '2.5.29.16', '2.5.29.17', '2.5.29.18', '2.5.29.31', '1.3.6.1.5.5.7.48.1.5'])

/** Each issuing CA can only narrow the leaf's permitted purposes. */
export function certificateDocumentPurposes(certificate: OfficeSignatureCertificate, previous: ReadonlySet<string> = OFFICE_DOCUMENT_KEY_PURPOSES): Set<string> {
  const usage = certificate.extensions.extendedKeyUsage
  if (usage === null || usage.includes('2.5.29.37.0')) return new Set(previous)
  return new Set([...previous].filter(purpose => usage.includes(purpose)))
}
export function certificateConstraintErrors(certificate: OfficeSignatureCertificate): string[] {
  const unsupported = [...new Set([...certificate.extensions.unsupportedConstraints,
    ...certificate.criticalExtensions.filter(oid => !handledCritical.has(oid) || !certificate.extensions.handledCritical.includes(oid))])]
  return unsupported.length ? ['SIGNATURE_UNSUPPORTED_CERTIFICATE_EXTENSION: ' + unsupported.join(', ')] : []
}
export function certificateAuthorityMatches(child: OfficeSignatureCertificate, issuer: OfficeSignatureCertificate): boolean {
  const authority = child.extensions, parent = issuer.extensions
  if (authority.authorityKeyId !== null && parent.subjectKeyId !== null && authority.authorityKeyId !== parent.subjectKeyId) return false
  if (authority.authoritySerial !== null && authority.authoritySerial !== issuer.serialNumber) return false
  if (authority.authorityIssuers.length && !authority.authorityIssuers.includes(issuer.issuer)) return false
  return true
}
/** PrivateKeyUsagePeriod constrains creating signatures, not the later public
 * verification of historical signatures within the certificate's validity. */
export function certificateCanSignNow(certificate: OfficeSignatureCertificate, now: number): boolean {
  const period = certificate.extensions
  return now >= certificate.notBefore && now <= certificate.notAfter && certificate.digitalSignatureAllowed
    && certificateDocumentPurposes(certificate).size > 0
    && (period.privateKeyNotBefore === null || now >= period.privateKeyNotBefore)
    && (period.privateKeyNotAfter === null || now <= period.privateKeyNotAfter)
    && certificateConstraintErrors(certificate).length === 0
}
