import assert from 'node:assert/strict'
import { test } from 'vitest'
import { applyPdfSignerPins, isPdfNativeSignatureReports, verifyNativePdfSignatureRecords } from '../src/features/pdf/pdf-signature-verification.ts'

const rsa = { name: 'RSASSA-PKCS1-v1_5', hash: 'SHA-256' }

async function fixture() {
  const subtle = globalThis.crypto.subtle
  const keys = await subtle.generateKey({ ...rsa, modulusLength: 2048, publicExponent: Uint8Array.of(1, 0, 1) }, false, ['sign', 'verify'])
  const key = new Uint8Array(await subtle.exportKey('spki', keys.publicKey))
  const attributes = Uint8Array.of(49, 3, 2, 1, 1)
  const signature = new Uint8Array(await subtle.sign(rsa, keys.privateKey, attributes))
  const bytes = new Uint8Array(key.length + signature.length + attributes.length)
  bytes.set(key)
  bytes.set(signature, key.length)
  bytes.set(attributes, key.length + signature.length)
  const record = {
    id: 'pdf-signature-6-0', fieldName: 'Approval', signerName: null, certSubject: 'CN=Fixture', certIssuer: 'CN=Fixture',
    subFilter: 'adbe.pkcs7.detached', signingTime: null, status: 'pending', digestValid: true, signedBytes: 850, currentRevision: true, detail: '',
    proof: { algorithm: { ...rsa, saltLength: null, maskHash: null }, publicKeyAlgorithm: '1.2.840.113549.1.1.1', namedCurve: null,
      publicKey: { byteOffset: 0, byteLength: key.length }, signature: { byteOffset: key.length, byteLength: signature.length },
      signedAttributes: { byteOffset: key.length + signature.length, byteLength: attributes.length } },
  }
  return { subtle, bytes, record }
}

test('PDF signature proof verifies a real RSA signature and reports certificate trust separately', async () => {
  const { subtle, bytes, record } = await fixture()
  const current = await verifyNativePdfSignatureRecords([record], bytes, 1000, subtle)
  assert.equal(current[0]?.status, 'valid')
  assert.equal(current[0]?.cryptographicValid, true)
  assert.equal(current[0]?.trust, 'untrusted')
  assert.equal(isPdfNativeSignatureReports(current, 1000), true)

  const prior = await verifyNativePdfSignatureRecords([{ ...record, currentRevision: false }], bytes, 1000, subtle)
  assert.equal(prior[0]?.status, 'modified')
  assert.equal(prior[0]?.digestValid, true)
  assert.equal(prior[0]?.cryptographicValid, true)
  assert.equal(prior[0]?.currentRevision, false)

  const damaged = bytes.slice()
  damaged[record.proof.signature.byteOffset] = damaged[record.proof.signature.byteOffset]! ^ 1
  const invalid = await verifyNativePdfSignatureRecords([record], damaged, 1000, subtle)
  assert.equal(invalid[0]?.status, 'invalid')
  assert.equal(invalid[0]?.cryptographicValid, false)
})

test('PDF signature verification rejects inconsistent proof spans and an unavailable signing algorithm stays unsupported', async () => {
  const { subtle, bytes, record } = await fixture()
  const absent = await verifyNativePdfSignatureRecords([record], bytes, 1000)
  assert.equal(absent[0]?.status, 'unsupported')
  assert.equal(absent[0]?.cryptographicValid, null)
  await assert.rejects(verifyNativePdfSignatureRecords([{ ...record,
    proof: { ...record.proof, publicKey: { byteOffset: 1, byteLength: bytes.length } },
  }], bytes, 1000, subtle), { code: 'WASM_PROTOCOL_MISMATCH' })
  assert.equal(isPdfNativeSignatureReports([{ ...absent[0]!, status: 'valid' }], 1000), false)
})

test('only the configured DER fingerprint can establish a direct PDF signer pin after proof', async () => {
  const { subtle, bytes, record } = await fixture()
  const cert = { fingerprintSha256: 'ac'.repeat(32), notBefore: 80, notAfter: 100, digitalSignatureAllowed: true, supportedConstraints: true }
  const verify = (patch = {}) => verifyNativePdfSignatureRecords([{ ...record, proof: { ...record.proof, ...cert, ...patch } }], bytes, 1000, subtle)
  const reports = await verify(), pins = [cert.fingerprintSha256]
  assert.equal(applyPdfSignerPins(reports, [], 90)[0]?.trust, 'untrusted')
  assert.equal(applyPdfSignerPins(reports, pins, 80)[0]?.trust, 'pinned')
  assert.equal(applyPdfSignerPins(reports, pins, 101)[0]?.trust, 'invalid')
  assert.equal(applyPdfSignerPins(await verify({ digitalSignatureAllowed: false }), pins, 90)[0]?.trust, 'invalid')
  assert.equal(applyPdfSignerPins(await verify({ supportedConstraints: false }), pins, 90)[0]?.trust, 'unsupported')
  assert.equal(isPdfNativeSignatureReports(applyPdfSignerPins(reports, pins, 90), 1000), false)
  await assert.rejects(verify({ notAfter: 79 }), { code: 'WASM_PROTOCOL_MISMATCH' })
  bytes[record.proof.signature.byteOffset] = bytes[record.proof.signature.byteOffset]! ^ 1
  assert.equal(applyPdfSignerPins(await verify(), pins, 90)[0]?.trust, 'notEvaluated')
})
