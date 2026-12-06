import assert from 'node:assert/strict'
import { webcrypto } from 'node:crypto'
import { test } from 'vitest'
import { createOfficeRevocationCheck } from '../src/features/signatures/office-signature-revocation.ts'
import { verifyOfficeTimestamp } from '../src/features/signatures/office-signature-timestamp.ts'
import { requestOfficeTimestamp } from '../src/features/signatures/office-signature-tsa-request.ts'
import { OFFICE_CRL_ALL_REASONS } from '../src/features/signatures/office-signature-types.ts'

const subtle = webcrypto.subtle
const rsa = { name: 'RSASSA-PKCS1-v1_5', hash: 'SHA-256' }
const algorithm = { ...rsa, saltLength: null, maskHash: null }
const usage = '1.3.6.1.5.5.7.3.8'

function pack(...parts) {
  const bytes = new Uint8Array(parts.reduce((length, part) => length + part.byteLength, 0))
  let cursor = 0
  const spans = parts.map(part => {
    const span = { byteOffset: cursor, byteLength: part.byteLength }
    bytes.set(part, cursor)
    cursor += part.byteLength
    return span
  })
  return { bytes, spans }
}

async function signingKey() {
  return subtle.generateKey({ ...rsa, modulusLength: 2048, publicExponent: Uint8Array.of(1, 0, 1) }, false, ['sign', 'verify'])
}

async function certificate(key, { subject, serial, timestamp = false, ca = false, crlSigningAllowed = false }) {
  const name = new TextEncoder().encode(subject)
  const nameId = Buffer.from(await subtle.digest('SHA-256', name)).toString('hex')
  const { bytes, spans: [publicKey, subjectName] } = pack(new Uint8Array(await subtle.exportKey('spki', key.publicKey)), name)
  return {
    bytes,
    material: {
      info: { subject, issuer: subject, subjectNameId: nameId, issuerNameId: nameId, serialNumber: serial, fingerprintSha256: serial.padStart(64, '0'),
        publicKeyAlgorithm: '1.2.840.113549.1.1.1', namedCurve: null, notBefore: 10, notAfter: 200,
        digitalSignatureAllowed: true, certificateSigningAllowed: ca, crlSigningAllowed, isCa: ca,
        pathLengthConstraint: null, criticalExtensions: timestamp ? ['2.5.29.37'] : [],
        extensions: { subjectKeyId: null, authorityKeyId: null, authoritySerial: null, authorityIssuers: [],
          extendedKeyUsage: timestamp ? [usage] : null, privateKeyNotBefore: null, privateKeyNotAfter: null,
          handledCritical: timestamp ? ['2.5.29.37'] : [], unsupportedConstraints: [] } },
      der: subjectName, publicKey, signedCertificate: subjectName, certificateSignature: subjectName,
      issuerName: subjectName, subjectName, ecdsaSignatures: [],
    },
  }
}

async function revocationList(key, issuer, overrides = {}) {
  const content = Uint8Array.of(48, 2, 2, 0)
  const signature = new Uint8Array(await subtle.sign(rsa, key.privateKey, content))
  const name = new TextEncoder().encode(issuer)
  const issuerNameId = Buffer.from(await subtle.digest('SHA-256', name)).toString('hex')
  const { bytes, spans: [signedList, signatureValue, issuerName] } = pack(content, signature, name)
  return { bytes, material: { signedList, signatureValue, issuerName, ecdsaSignatures: [],
    info: { issuer, issuerNameId, thisUpdate: 50, nextUpdate: 120, number: '03', algorithm, authorityKeyId: null, deltaBase: null,
      authoritySerial: null, authorityIssuers: [], onlyUserCertificates: false, onlyCaCertificates: false, indirect: false,
      scopeNames: [], issuingPointDigest: null, reasons: OFFICE_CRL_ALL_REASONS,
      unsupportedConstraints: [], entriesScanned: 0, revoked: [], ...overrides } } }
}

test('issuer authentication, complete coverage, historical compromise and delta removal determine revocation', async () => {
  const key = await signingKey(), wrongKey = await signingKey()
  const issuer = await certificate(key, { subject: 'Fixture CA', serial: '02', ca: true, crlSigningAllowed: true })
  const child = await certificate(wrongKey, { subject: 'Fixture signer', serial: '89' })
  const revoked = await revocationList(key, 'Fixture CA', { entriesScanned: 1,
    revoked: [{ serialNumber: '89', revokedAt: 90, invalidityDate: 70, reason: 1, issuerNames: [] }] })
  const unrelated = await revocationList(wrongKey, 'Fixture CA')
  const hold = await revocationList(key, 'Fixture CA', { entriesScanned: 1,
    revoked: [{ serialNumber: '89', revokedAt: 90, invalidityDate: null, reason: 6, issuerNames: [] }] })
  const delta = await revocationList(key, 'Fixture CA', { number: '04', deltaBase: '03', thisUpdate: 105, entriesScanned: 1,
    revoked: [{ serialNumber: '89', revokedAt: 105, invalidityDate: null, reason: 8, issuerNames: [] }] })
  assert.equal((await createOfficeRevocationCheck(subtle, [unrelated])([child, issuer], 100)).status, 'unknown')
  assert.equal((await createOfficeRevocationCheck(subtle, [revoked])([child, issuer], 75)).status, 'revoked')
  assert.equal((await createOfficeRevocationCheck(subtle, [revoked])([child, issuer], 130)).status, 'unknown')
  assert.equal((await createOfficeRevocationCheck(subtle, [hold, delta])([child, issuer], 110)).status, 'good')
  assert.equal((await createOfficeRevocationCheck(subtle, [revoked, delta])([child, issuer], 110)).status, 'revoked')
  assert.equal((await createOfficeRevocationCheck(subtle, [delta])([child, issuer], 110)).status, 'unknown')
})

test('only a trusted timestamp authority with a dedicated certificate and matching public signature can establish time', async () => {
  const key = await signingKey()
  const signer = await certificate(key, { subject: 'Fixture TSA', serial: '04', timestamp: true })
  const attr = Uint8Array.of(49, 2, 2, 0)
  const value = new Uint8Array(await subtle.sign(rsa, key.privateKey, attr))
  const { bytes, spans: [, signedAttributes, signatureValue] } = pack(signer.bytes, attr, value)
  const token = { bytes, material: { certificates: [signer.material], signerIndex: 0, algorithm,
    generatedAtMs: 80000, signedAttributes, signatureValue, ecdsaSignatures: [], revocationLists: [] } }
  assert.equal((await verifyOfficeTimestamp(subtle, token, [], 90000)).trust, 'untrusted')
  assert.equal((await verifyOfficeTimestamp(subtle, token, [signer], 70000)).trust, 'invalid')
  const trusted = await verifyOfficeTimestamp(subtle, token, [signer], 90000)
  assert.equal(trusted.trust, 'trusted')
  assert.equal(trusted.generatedAtMs, 80000)
  bytes[signatureValue.byteOffset] ^= 1
  assert.equal((await verifyOfficeTimestamp(subtle, token, [signer], 90000)).trust, 'invalid')
})

test('CRL distribution points and reason masks must cover the actual certificate', async () => {
  const key = await signingKey()
  const issuer = await certificate(key, { subject: 'Fixture CA', serial: '02', ca: true, crlSigningAllowed: true })
  const child = await certificate(key, { subject: 'Fixture signer', serial: '89' })
  child.material.info.extensions.crlDistributionPoints = [
    { names: ['86010a'], reasons: 2, direct: true },
    { names: ['86010b'], reasons: OFFICE_CRL_ALL_REASONS & ~2, direct: true },
  ]
  const first = await revocationList(key, 'Fixture CA', { issuingPointDigest: 'a'.repeat(64), scopeNames: ['86010a'], reasons: 2 })
  const second = await revocationList(key, 'Fixture CA', { issuingPointDigest: 'b'.repeat(64), scopeNames: ['86010b'], reasons: OFFICE_CRL_ALL_REASONS & ~2 })
  const wrongScope = await revocationList(key, 'Fixture CA', { issuingPointDigest: 'c'.repeat(64), scopeNames: ['86010c'] })
  assert.equal((await createOfficeRevocationCheck(subtle, [first, wrongScope])([child, issuer], 100)).status, 'unknown')
  assert.equal((await createOfficeRevocationCheck(subtle, [first, second])([child, issuer], 100)).status, 'good')
})

test('an indirect CRL requires a trusted delegate and identifies the issuer of each revoked serial', async () => {
  const caKey = await signingKey(), delegateKey = await signingKey()
  const ca = await certificate(caKey, { subject: 'Fixture CA', serial: '02', ca: true, crlSigningAllowed: true })
  const delegate = await certificate(delegateKey, { subject: 'CRL delegate', serial: '03', crlSigningAllowed: true })
  const child = await certificate(delegateKey, { subject: 'Fixture signer', serial: '04' })
  const issuer = new TextEncoder().encode(ca.material.info.subject)
  const signed = Uint8Array.of(48, 3, 2, 1, 5)
  const signature = new Uint8Array(await subtle.sign(rsa, caKey.privateKey, signed))
  const { bytes, spans: [, issuerName, signedCertificate, certificateSignature] } = pack(delegate.bytes, issuer, signed, signature)
  delegate.bytes = bytes
  Object.assign(delegate.material, { issuerName, signedCertificate, certificateSignature })
  Object.assign(delegate.material.info, { issuer: ca.material.info.subject, issuerNameId: ca.material.info.subjectNameId, verificationAlgorithm: algorithm })
  child.material.info.issuerNameId = ca.material.info.subjectNameId
  child.material.info.extensions.crlDistributionPoints = [
    { names: ['86010a'], reasons: OFFICE_CRL_ALL_REASONS, direct: false, issuerNames: [delegate.material.info.subjectNameId] },
  ]
  const direct = await revocationList(caKey, 'Fixture CA')
  const indirect = await revocationList(delegateKey, 'CRL delegate', {
    issuingPointDigest: 'd'.repeat(64), scopeNames: ['86010a'], indirect: true, entriesScanned: 1,
    revoked: [{ serialNumber: '04', revokedAt: 70, invalidityDate: null, reason: 1, issuerNames: ['f'.repeat(64)] }],
  })
  assert.equal((await createOfficeRevocationCheck(subtle, [indirect], [], 100, [delegate])([child, ca], 100)).status, 'unknown')
  assert.equal((await createOfficeRevocationCheck(subtle, [indirect, direct], [], 100, [delegate])([child, ca], 100)).status, 'good')
  indirect.material.info.revoked[0].issuerNames = [ca.material.info.subjectNameId]
  assert.equal((await createOfficeRevocationCheck(subtle, [indirect, direct], [], 100, [delegate])([child, ca], 100)).status, 'revoked')
})

test('the TSA transport sends only the DER query and rejects an oversize or non-TSP reply', async () => {
  const request = Uint8Array.of(48, 2, 2, 1)
  const reply = await requestOfficeTimestamp('https://tsa.example.test/stamp', request, 4, async (url, options) => {
    assert.equal(url, 'https://tsa.example.test/stamp')
    assert.equal(options.method, 'POST')
    assert.equal(options.body, request)
    assert.equal(options.credentials, 'omit')
    assert.equal(options.redirect, 'error')
    assert.equal(options.headers['Content-Type'], 'application/timestamp-query')
    return new Response(Uint8Array.of(48, 1, 0), { headers: { 'Content-Type': 'application/timestamp-reply' } })
  })
  assert.deepEqual(reply.bytes, Uint8Array.of(48, 1, 0))
  await assert.rejects(() => requestOfficeTimestamp('https://tsa.example.test/stamp', request, 2,
    async () => new Response(Uint8Array.of(48, 1, 0))), error => error.code === 'SIGNATURE_TIMESTAMP_BUDGET')
  await assert.rejects(() => requestOfficeTimestamp('https://tsa.example.test/stamp', request, 100,
    async () => new Response('<html></html>', { headers: { 'Content-Type': 'text/html' } })),
  error => error.code === 'SIGNATURE_TIMESTAMP_RESPONSE')
})
