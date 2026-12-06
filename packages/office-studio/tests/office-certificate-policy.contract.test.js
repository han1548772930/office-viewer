import assert from 'node:assert/strict'
import { test } from 'vitest'
import { certificateAuthorityMatches, certificateCanSignNow, certificateConstraintErrors, certificateDocumentPurposes } from '../src/features/signatures/office-certificate-policy.ts'
const microsoft = '1.3.6.1.4.1.311.10.3.12', document = '1.3.6.1.5.5.7.3.36'
const certificate = () => ({ serialNumber: '01', issuer: 'CN=Root', notBefore: 10, notAfter: 100, digitalSignatureAllowed: true, criticalExtensions: [],
  extensions: { subjectKeyId: 'aa', authorityKeyId: null, authoritySerial: null, authorityIssuers: [], extendedKeyUsage: null,
    privateKeyNotBefore: null, privateKeyNotAfter: null, handledCritical: ['2.5.29.15', '2.5.29.19'], unsupportedConstraints: [] } })
test('chain EKUs narrow purposes and do not allow a different document purpose to widen an issuer restriction', () => {
  const leaf = certificate(), issuer = certificate()
  leaf.extensions.extendedKeyUsage = [microsoft, document]
  issuer.extensions.extendedKeyUsage = [document]
  const purposes = certificateDocumentPurposes(issuer, certificateDocumentPurposes(leaf))
  assert.deepEqual([...purposes], [document])
  issuer.extensions.extendedKeyUsage = [microsoft]
  assert.equal(certificateDocumentPurposes(issuer, purposes).size, 0)
  issuer.extensions.extendedKeyUsage = ['2.5.29.37.0']
  assert.deepEqual([...certificateDocumentPurposes(issuer, purposes)], [document])
  leaf.extensions.extendedKeyUsage = ['1.3.6.1.5.5.7.3.1']
  assert.equal(certificateCanSignNow(leaf, 50), false, 'TLS server authentication alone cannot sign Office content')
})
test('key identifier, serial and issuing name each independently constrain parent selection', () => {
  const child = certificate(), parent = certificate()
  Object.assign(child.extensions, { authorityKeyId: 'aa', authoritySerial: '01', authorityIssuers: ['CN=Root'] })
  assert.equal(certificateAuthorityMatches(child, parent), true)
  parent.extensions.subjectKeyId = 'bb'; assert.equal(certificateAuthorityMatches(child, parent), false)
  parent.extensions.subjectKeyId = 'aa'; parent.serialNumber = '02'; assert.equal(certificateAuthorityMatches(child, parent), false)
  parent.serialNumber = '01'; parent.issuer = 'CN=Other'; assert.equal(certificateAuthorityMatches(child, parent), false)
})
test('unhandled constraints remain unsupported even when noncritical or incorrectly advertised as handled', () => {
  const cert = certificate(); cert.criticalExtensions = ['2.5.29.37']
  cert.extensions.extendedKeyUsage = [document]
  assert.equal(certificateConstraintErrors(cert).length, 1)
  cert.extensions.handledCritical.push('2.5.29.37'); assert.deepEqual(certificateConstraintErrors(cert), [])
  cert.extensions.unsupportedConstraints = ['2.5.29.30']; assert.equal(certificateConstraintErrors(cert).length, 1)
  cert.extensions.unsupportedConstraints = []; cert.criticalExtensions = ['1.2.3.99']; cert.extensions.handledCritical.push('1.2.3.99')
  assert.equal(certificateConstraintErrors(cert).length, 1, 'unknown critical fields cannot be whitelisted by a DTO claim')
})
test('new signing checks certificate and private-key usage intervals inclusively', () => {
  const cert = certificate(); cert.extensions.privateKeyNotBefore = 30; cert.extensions.privateKeyNotAfter = 70
  for (const time of [30, 50, 70]) assert.equal(certificateCanSignNow(cert, time), true)
  for (const time of [9, 29, 71, 101]) assert.equal(certificateCanSignNow(cert, time), false)
  cert.digitalSignatureAllowed = false; assert.equal(certificateCanSignNow(cert, 50), false)
})
