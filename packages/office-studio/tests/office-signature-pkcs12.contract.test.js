import assert from 'node:assert/strict'
import { webcrypto } from 'node:crypto'
import { test } from 'vitest'
import { decodePkcs12SigningIdentity } from '../src/features/signatures/office-signature-pkcs12.ts'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'

const stats = () => ({ inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0, rustBufferClones: 0, controlDtoConversions: 1, jsonConversions: 0 })
const control = () => createWasmTaskControl('officeSignature', 'pkcs12-proof', 'unit', 7)
async function fixture() {
  const algorithm = { name: 'RSASSA-PKCS1-v1_5', modulusLength: 2048, publicExponent: new Uint8Array([1, 0, 1]), hash: 'SHA-256' }
  const [matching, unrelated] = await Promise.all([webcrypto.subtle.generateKey(algorithm, true, ['sign', 'verify']), webcrypto.subtle.generateKey(algorithm, true, ['sign', 'verify'])])
  const key = new Uint8Array(await webcrypto.subtle.exportKey('pkcs8', matching.privateKey))
  const keys = await Promise.all([unrelated, matching].map(pair => webcrypto.subtle.exportKey('spki', pair.publicKey)))
  const context = control(), copies = [], boundary = stats()
  let freed = 0, certificateFreed = 0
  const owner = {
    copy_key(index) { assert.equal(index, 0); const copy = key.slice(); copies.push(copy); boundary.outputCopies++; boundary.outputBytes += copy.length; return copy },
    copy_certificate(index) { return new Uint8Array([index + 1]) },
    metadata() { return { context, keyNames: ['signer'], certificateLengths: [1, 1], macVerified: true, workingBytes: 8192, transfer: { ...boundary } } },
    free() { freed++ },
  }
  const module = {
    async decode_signature_pkcs12() { return owner },
    async inspect_signature_certificates(der, expected) {
      const index = der[0] - 1, publicKey = new Uint8Array(keys[index]), bytes = new Uint8Array(publicKey.length + 1)
      bytes[0] = index + 1; bytes.set(publicKey, 1)
      const span = { byteOffset: 0, byteLength: 1 }
      return {
        copy_material: () => bytes.slice(), free() { certificateFreed++ },
        metadata: () => ({ context: expected, byteLength: bytes.length, reports: [], signatures: [], transfer: stats(), materialAssembly: { copies: 1, bytes: bytes.length },
          certificates: [{ der: span, publicKey: { byteOffset: 1, byteLength: publicKey.length }, signedCertificate: span,
            certificateSignature: span, subjectName: span, issuerName: span, ecdsaSignatures: [],
            info: { subject: `candidate ${index}`, issuer: 'issuer', serialNumber: `${index + 1}`, fingerprintSha256: String(index + 1).repeat(64),
              extensions: { subjectKeyId: null, authorityKeyId: null, authoritySerial: null, authorityIssuers: [], extendedKeyUsage: null,
                privateKeyNotBefore: null, privateKeyNotAfter: null, handledCritical: ['2.5.29.15', '2.5.29.19'], unsupportedConstraints: [] },
              publicKeyAlgorithm: '1.2.840.113549.1.1.1', namedCurve: null, certificateSignatureAlgorithm: '1.2.840.113549.1.1.11',
              verificationAlgorithm: { name: 'RSASSA-PKCS1-v1_5', hash: 'SHA-256', saltLength: null, maskHash: null },
              notBefore: 0, notAfter: 4102444800, digitalSignatureAllowed: true, certificateSigningAllowed: false,
              isCa: false, pathLengthConstraint: null, criticalExtensions: [] } }] }),
      }
    },
  }
  return { context, key, copies, owner, module, freed: () => freed, certificateFreed: () => certificateFreed,
    writer: { module, memory: new WebAssembly.Memory({ initial: 1 }) } }
}

test('PFX chooses the certificate proved by the key, preserves the chain, and clears every probe copy', async () => {
  const sample = await fixture(), boundaries = [], assembly = { copies: 0, bytes: 0 }
  const identity = await decodePkcs12SigningIdentity(sample.writer, new Uint8Array([1]), new Uint8Array(), 0, sample.context,
    value => boundaries.push(value), assembly)
  assert.deepEqual(identity.privateKey, sample.key)
  assert.ok(new TextDecoder().decode(identity.certificates).startsWith('-----BEGIN CERTIFICATE-----\nAg==\n'))
  assert.equal((new TextDecoder().decode(identity.certificates).match(/BEGIN CERTIFICATE/g) ?? []).length, 2)
  assert.equal(sample.copies.length, 3, 'two actual public-key probes followed by one selected key copy')
  assert.ok(sample.copies.slice(0, -1).every(copy => copy.every(byte => byte === 0)))
  assert.equal(sample.freed(), 1); assert.equal(sample.certificateFreed(), 2)
  assert.equal(boundaries.at(-1).outputCopies, 3)
  assert.ok(assembly.bytes > 0); identity.privateKey.fill(0)
})

test('invalid PFX selection and metadata release owners without publishing private keys', async () => {
  const sample = await fixture()
  await assert.rejects(decodePkcs12SigningIdentity(sample.writer, new Uint8Array([1]), new Uint8Array(), 1, sample.context, () => {}, { copies: 0, bytes: 0 }),
    error => error.code === 'SIGNATURE_INVALID_KEY')
  assert.equal(sample.freed(), 1); assert.equal(sample.copies.length, 0)
  sample.owner.metadata = () => ({ context: { ...sample.context, baseRevision: 8 } })
  await assert.rejects(decodePkcs12SigningIdentity(sample.writer, new Uint8Array([1]), new Uint8Array(), 0, sample.context, () => {}, { copies: 0, bytes: 0 }))
  assert.equal(sample.freed(), 2); assert.equal(sample.copies.length, 0)
})

test('metadata or cleanup failure after key selection wipes the unpublished final key', async () => {
  const sample = await fixture(), original = sample.owner.metadata
  sample.owner.metadata = () => { if (sample.copies.length === 3) throw new Error('metadata failed'); return original() }
  await assert.rejects(decodePkcs12SigningIdentity(sample.writer, new Uint8Array([1]), new Uint8Array(), 0, sample.context, () => {}, { copies: 0, bytes: 0 }), /metadata failed/)
  assert.equal(sample.freed(), 1)
  assert.ok(sample.copies.every(copy => copy.every(byte => byte === 0)), 'selected but unpublished key is cleared too')
})
