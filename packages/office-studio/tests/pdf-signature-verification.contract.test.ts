import assert from 'node:assert/strict'
import { test } from 'vitest'
import { pdfCertificatePins, applyPdfSignerPins, isPdfNativeSignatureReports, verifyNativePdfSignatureRecords } from '../src/features/pdf/pdf-signature-verification.ts'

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
  assert.match(current[0]!.signatureSha256!, /^[a-f0-9]{64}$/)
  assert.equal(isPdfNativeSignatureReports([{ ...current[0], timestamp: 'verified', verifiedAtMs: 10 }], 1000), false)

  const prior = await verifyNativePdfSignatureRecords([{ ...record, currentRevision: false }], bytes, 1000, subtle)
  assert.equal(prior[0]?.status, 'modified')
  assert.equal(prior[0]?.digestValid, true)
  assert.equal(prior[0]?.cryptographicValid, true)
  assert.equal(prior[0]?.currentRevision, false)
  assert.equal(prior[0]?.signatureSha256, current[0]?.signatureSha256)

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
  const blocked = applyPdfSignerPins(reports, pins, 90, [], pins)
  assert.equal(blocked[0]?.trust, 'blocked')
  assert.equal(blocked[0]?.cryptographicValid, true)
  assert.equal(isPdfNativeSignatureReports(blocked, 1000), false)
  const authority = 'bc'.repeat(32)
  assert.equal(applyPdfSignerPins([{ ...reports[0]!, authorityFingerprint: authority }], pins, 90, [authority], [authority])[0]?.trust, 'blocked')
  assert.equal(applyPdfSignerPins(reports, pins, 101)[0]?.trust, 'invalid')
  assert.equal(applyPdfSignerPins(await verify({ digitalSignatureAllowed: false }), pins, 90)[0]?.trust, 'invalid')
  assert.equal(applyPdfSignerPins(await verify({ supportedConstraints: false }), pins, 90)[0]?.trust, 'unsupported')
  assert.equal(isPdfNativeSignatureReports(applyPdfSignerPins(reports, pins, 90), 1000), false)
  await assert.rejects(verify({ notAfter: 79 }), { code: 'WASM_PROTOCOL_MISMATCH' })
  bytes[record.proof.signature.byteOffset] = bytes[record.proof.signature.byteOffset]! ^ 1
  assert.equal(applyPdfSignerPins(await verify(), pins, 90)[0]?.trust, 'notEvaluated')
})

test('authority pins require a verified path, a CA and a host decision separate from CMS validity', async () => {
  const { subtle, bytes, record } = await fixture()
  const ca = await subtle.generateKey({ ...rsa, modulusLength: 2048, publicExponent: Uint8Array.of(1, 0, 1) }, false, ['sign', 'verify'])
  const issuerKey = new Uint8Array(await subtle.exportKey('spki', ca.publicKey))
  const leafKey = bytes.slice(0, record.proof.publicKey.byteLength)
  const issuerSignature = new Uint8Array(await subtle.sign(rsa, ca.privateKey, leafKey))
  const chunks = [bytes]
  let size = bytes.length
  const append = (part: Uint8Array<ArrayBuffer>) => {
    const result = { byteOffset: size, byteLength: part.byteLength }
    chunks.push(part)
    size += part.length
    return result
  }
  const certificate = (isCa: boolean, key: Uint8Array<ArrayBuffer>) => ({
    info: {
      fingerprintSha256: (isCa ? 'ab' : 'cd').repeat(32), subject: isCa ? 'CA' : 'Signer', issuer: 'CA', serialNumber: isCa ? '01' : '02',
      notBefore: 0, notAfter: 253402300799, digitalSignatureAllowed: true, certificateSigningAllowed: isCa, isCa,
      publicKeyAlgorithm: record.proof.publicKeyAlgorithm, verificationAlgorithm: record.proof.algorithm,
      certificateSignatureAlgorithm: '1.2.840.113549.1.1.11', namedCurve: null, criticalExtensions: [], pathLengthConstraint: null,
      extensions: { subjectKeyId: null, authorityKeyId: null, authoritySerial: null, authorityIssuers: [], extendedKeyUsage: null,
        privateKeyNotBefore: null, privateKeyNotAfter: null, unsupportedConstraints: [], handledCritical: [] },
    },
    der: append(key), publicKey: append(key), signedCertificate: append(key), certificateSignature: append(issuerSignature),
    subjectName: append(Uint8Array.of(isCa ? 1 : 2)), issuerName: append(Uint8Array.of(1)), ecdsaSignatures: [],
  })
  const leaf = certificate(false, leafKey), root = certificate(true, issuerKey)
  const output = new Uint8Array(size)
  let offset = 0
  for (const chunk of chunks) { output.set(chunk, offset); offset += chunk.length }
  const proof = { ...record.proof, ...leaf.info, supportedConstraints: true, certificates: [leaf, root] }
  const pins = pdfCertificatePins([root.info.fingerprintSha256.toUpperCase(), root.info.fingerprintSha256])
  assert.deepEqual(pins, [root.info.fingerprintSha256])
  assert.throws(() => pdfCertificatePins(Array(1)), TypeError)
  const verify = (authorities: readonly string[]) => verifyNativePdfSignatureRecords([{ ...record, proof }], output, 1000, subtle, authorities)
  assert.equal((await verify([]))[0]?.authorityFingerprint, undefined)
  const chain = await verify(pins)
  assert.equal(chain[0]?.authorityFingerprint, pins[0])
  assert.equal(chain[0]?.trust, 'untrusted')
  assert.equal(isPdfNativeSignatureReports(chain, 1000), true)
  assert.equal(applyPdfSignerPins(chain, [], 100)[0]?.trust, 'untrusted')
  const trusted = applyPdfSignerPins(chain, [], 100, pins)
  assert.equal(trusted[0]?.trust, 'authorityPinned')
  assert.equal(isPdfNativeSignatureReports(trusted, 1000), false)
  root.info.certificateSigningAllowed = false
  assert.equal((await verify(pins))[0]?.authorityFingerprint, undefined)
  root.info.certificateSigningAllowed = true
  output[leaf.certificateSignature.byteOffset] = output[leaf.certificateSignature.byteOffset]! ^ 1
  const damaged = await verify(pins)
  assert.equal(damaged[0]?.status, 'valid')
  assert.equal(damaged[0]?.authorityFingerprint, undefined)
  root.issuerName.byteOffset--
  await assert.rejects(verify(pins), { code: 'WASM_PROTOCOL_MISMATCH' })
})
