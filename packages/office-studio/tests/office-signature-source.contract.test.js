import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { officePackageBase64, officePackageBytes, normalizeOfficeSignedPackageSource,
  officeSignatureContentEquivalent, hasOfficeSignatures } from '../src/features/signatures/office-signature-source.ts'
import { officeSignaturePrivateKeyBytes } from '../src/features/signatures/office-signature-key-input.ts'
import { assertOfficeSignatureContentWrite, discardChangedUnsignedSignatureSource,
  withOfficeSignaturePublication } from '../src/features/signatures/office-signature-publication.ts'

// Source/command contracts only; real certificate/Office acceptance is separate.
const source = (partNames = ['_xmlsignatures/sig1.xml']) => ({ version: 1, format: 'xlsx', packageBase64: 'AQID',
  packageSha256: 'a'.repeat(64), partNames, graphErrors: [] })
test('base64 chunks preserve tails and budget boundaries without retaining a WASM view', () => {
  for (const length of [1, 2, 3, 24575, 24576, 24577, 65537]) {
    const bytes = Uint8Array.from({ length }, (_, index) => index % 251)
    const decoded = officePackageBytes({ ...source(), packageBase64: officePackageBase64(bytes) }, length)
    assert.deepEqual(decoded, bytes); assert.notEqual(decoded.buffer, bytes.buffer)
    assert.throws(() => officePackageBytes({ ...source(), packageBase64: officePackageBase64(bytes) }, length - 1))
  }
  for (const part of ['../sig.xml', '/sig.xml', 'a\\sig.xml', 'a//sig.xml'])
    assert.throws(() => normalizeOfficeSignedPackageSource({ ...source(), partNames: [part] }))
})

test('signed author edits are rejected while formula cache updates remain derived', () => {
  const model = createBlankWorkbook(); model.id = 'signature-source'; model.nativeSignature = source()
  model.sheets[0].cells.A1 = { id: 'a1', row: 0, col: 0, value: 1, display: '1', formula: '=1', style: {} }
  const studio = { getWorkbookModel: () => model, getDocumentModel: () => undefined }
  const cached = structuredClone(model); cached.sheets[0].cells.A1.value = 2; cached.sheets[0].cells.A1.display = '2'
  assert.equal(officeSignatureContentEquivalent(model, cached), true)
  assert.doesNotThrow(() => assertOfficeSignatureContentWrite(studio, model.id, cached))
  cached.sheets[0].cells.A1.formula = '=2'
  assert.throws(() => assertOfficeSignatureContentWrite(studio, model.id, cached), error => error.code === 'SIGNATURE_CONTENT_LOCKED')
  cached.sheets[0].cells.A1.formula = '=1'; cached.nativeSignature = source([])
  assert.throws(() => assertOfficeSignatureContentWrite(studio, model.id, cached))
  withOfficeSignaturePublication(studio, cached, () => {
    assert.doesNotThrow(() => assertOfficeSignatureContentWrite(studio, model.id, cached))
    assert.throws(() => assertOfficeSignatureContentWrite(studio, model.id, structuredClone(cached)), 'reentry cannot borrow another candidate permission')
  })
  assert.throws(() => assertOfficeSignatureContentWrite(studio, model.id, cached), 'publication permission is released after the callback')
})

test('malformed origins retain the editing lock and unsigned cached bytes expire on author editing', () => {
  const model = createBlankWorkbook(); model.nativeSignature = { ...source([]), graphErrors: ['orphan signature origin'] }
  assert.equal(hasOfficeSignatures(model), true)
  model.nativeSignature.graphErrors = []
  const copy = structuredClone(model); copy.sheets[0].name = 'changed'
  discardChangedUnsignedSignatureSource(model, copy)
  assert.equal(copy.nativeSignature, undefined); assert.ok(model.nativeSignature)
})

test('private key framing accepts PKCS8 only and returns independently clearable PEM bytes', () => {
  const bytes = new Uint8Array([0x30, 1, 0])
  assert.equal(officeSignaturePrivateKeyBytes(bytes), bytes)
  const pem = new TextEncoder().encode('-----BEGIN PRIVATE KEY-----\nMAEA\n-----END PRIVATE KEY-----')
  const decoded = officeSignaturePrivateKeyBytes(pem); assert.deepEqual(decoded, bytes)
  decoded.fill(0); assert.equal(new TextDecoder().decode(pem).startsWith('-----BEGIN'), true)
  assert.throws(() => officeSignaturePrivateKeyBytes(new TextEncoder().encode('-----BEGIN RSA PRIVATE KEY-----\nMAEA\n-----END RSA PRIVATE KEY-----')))
  const encrypted = new TextEncoder().encode('-----BEGIN ENCRYPTED PRIVATE KEY-----\nMAEA\n-----END ENCRYPTED PRIVATE KEY-----')
  assert.deepEqual(officeSignaturePrivateKeyBytes(encrypted), bytes)
  assert.throws(() => officeSignaturePrivateKeyBytes(new TextEncoder().encode('-----BEGIN ENCRYPTED PRIVATE KEY-----\nMAEA\n-----END PRIVATE KEY-----')))
})
