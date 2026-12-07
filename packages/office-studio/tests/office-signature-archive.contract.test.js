import assert from 'node:assert/strict'
import { test } from 'vitest'
import { FOffice } from '../src/api/facade.ts'
import { CalculationMode } from '../src/api/formula-public-contract.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { officePackageBase64, officePackageSha256 } from '../src/features/signatures/office-signature-source.ts'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'

const partName = '_xmlsignatures/sig1.xml'
const otherPart = '_xmlsignatures/sig2.xml'
const request = { partName, timestampAuthorityUrl: 'https://tsa.example.test/stamp' }
const trust = { trustedTimestampCertificates: [new Uint8Array([1])] }
const initialTime = '2026-12-04T12:00:00.000Z'
const archiveTime = '2026-12-05T12:00:00.000Z'
const metrics = { elapsedMs: 1, boundary: { inputCopies: 1, inputBytes: 3, outputCopies: 1,
  outputBytes: 3, rustBufferClones: 0, controlDtoConversions: 1, jsonConversions: 0 },
transport: { inputTransfers: 1, inputBytes: 3, outputTransfers: 1, outputBytes: 3, structuredResultMessages: 1 } }

// Command and publication contract through replaceable services. Native file
// bytes, RFC 3161 binding and WASM owner behavior have independent fixtures.
async function fixture(t) {
  const baseline = createBlankWorkbook()
  baseline.id = 'signature-archive'
  const originalBytes = Uint8Array.of(80, 75, 1)
  const candidateBytes = Uint8Array.of(80, 75, 2)
  const partNames = [partName, otherPart]
  const source = async bytes => ({ version: 1, format: 'xlsx', packageBase64: officePackageBase64(bytes),
    packageSha256: await officePackageSha256(bytes), partNames, graphErrors: [] })
  const original = await source(originalBytes)
  const candidate = await source(candidateBytes)
  baseline.nativeSignature = original
  let canonicalModel
  const state = { allowManage: true, archiveCalls: 0, beforeReply: async () => {}, trustArchive: true, useOriginal: false, externalReferences: undefined }
  const report = (part, archived) => ({ partName: part, signatureId: part, signingTime: null, purpose: null, signatureAlgorithm: null,
    status: 'valid', cryptographicValid: true, certificateValid: true, trust: 'trusted', timestampTrust: 'trusted',
    trustedTimestamp: initialTime, timestampAuthority: 'Fixture TSA', validationTimestamps: archived ? [
      state.trustArchive ? { kind: 'archive', trust: 'trusted', time: archiveTime, authority: 'Fixture TSA', errors: [] }
        : { kind: 'archive', trust: 'invalid', errors: ['Invalid test token'] },
    ] : [], revocation: 'notChecked', signerCertificateIndex: null, certificates: [], verifiedAt: archiveTime,
    integrityValid: true, coverageComplete: true, errors: [], unsignedParts: [], unsignedRelationships: [], references: [] })
  const studio = new OfficeStudio({ initialFormulaComputing: CalculationMode.NO_CALCULATION,
    signatureFactory: () => ({
      async archive(bytes, input, options) {
        state.archiveCalls++
        assert.deepEqual(bytes, originalBytes)
        assert.deepEqual(input, request)
        const context = createWasmTaskControl('officeSignature', 'archive', options.unitId, options.baseRevision, options.budget)
        await state.beforeReply()
        state.externalReferences = options.externalReferences
        return { context, bytes: state.useOriginal ? originalBytes : candidateBytes,
          packageSha256: state.useOriginal ? original.packageSha256 : candidate.packageSha256,
          signatures: [report(partName, true), report(otherPart, false)], archivedPartName: partName,
          materialAssembly: { copies: 0, bytes: 0 }, metrics }
      },
      inspect() { throw new Error('Unexpected inspect call') },
      sign() { throw new Error('Archive must not request a document signing key') },
      remove() { throw new Error('Archive must not remove an existing signature') },
      dispose() {},
    }),
    parserFactory: () => ({ async parse(file, options) {
      const bytes = new Uint8Array(await file.arrayBuffer())
      const fromOriginal = bytes[2] === originalBytes[2]
      assert.deepEqual(bytes, fromOriginal ? originalBytes : candidateBytes)
      const model = structuredClone(canonicalModel)
      model.nativeSignature = structuredClone(fromOriginal ? original : candidate)
      options.isCurrent?.(createWasmTaskControl('parse', 'archive-parser', options.unitId, options.baseRevision ?? 0, options.budget))
      return { kind: 'workbook', format: 'xlsx', model, fileName: file.name, size: file.size,
        parserVersion: 'contract', diagnostics: [], stats: {}, capabilities: [] }
    }, dispose() {} }),
  })
  t.onTestFinished(() => studio.dispose())
  canonicalModel = studio.createWorkbook(baseline, true)
  studio.registerProtectionPermissionProvider(baseline.id, () => ({ createProtect: true, manageProtect: state.allowManage }))
  const workbook = FOffice.newAPI(studio).getActiveWorkbook()
  return { studio, workbook, original, candidate, state, current: () => studio.getWorkbookModel(baseline.id),
    history: () => studio.editor.history.units[baseline.id].undo.length }
}

test('an archive operation publishes one source-only history entry and supports undo and redo', async t => {
  const { studio, workbook, state, current, original, candidate, history } = await fixture(t)
  const sheets = structuredClone(current().sheets)
  const start = history()
  const outcome = await workbook.archiveSignature(request, trust)
  assert.equal(outcome.archivedPartName, partName)
  assert.equal(outcome.bytes, undefined)
  assert.deepEqual(current().nativeSignature, candidate)
  assert.deepEqual(current().sheets, sheets)
  assert.equal(history(), start + 1)
  state.allowManage = false
  assert.throws(() => studio.undo('workbook', workbook.id), error => error.code === 'PERMISSION_DENIED')
  assert.deepEqual(current().nativeSignature, candidate)
  state.allowManage = true
  assert.equal(studio.undo('workbook', workbook.id), true)
  assert.deepEqual(current().nativeSignature, original)
  assert.equal(studio.redo('workbook', workbook.id), true)
  assert.deepEqual(current().nativeSignature, candidate)
  assert.equal(state.archiveCalls, 1, 'history replays original packages without another TSA request')
})

test('loss of permission and cancellation during archive preparation leave source and history intact', async t => {
  for (const reason of ['permission', 'cancel']) {
    const { workbook, state, current, original, history } = await fixture(t)
    const controller = new AbortController()
    const start = history()
    state.beforeReply = async () => {
      if (reason === 'permission') state.allowManage = false
      else controller.abort()
    }
    await assert.rejects(() => workbook.archiveSignature(request, { signal: controller.signal, ...trust }),
      error => error.code === (reason === 'permission' ? 'PERMISSION_DENIED' : 'SIGNATURE_CANCELLED'))
    assert.equal(state.archiveCalls, 1)
    assert.deepEqual(current().nativeSignature, original)
    assert.equal(history(), start)
  }
})

test('an untrusted token or unchanged source from a replaceable service cannot add a history entry', async t => {
  const { workbook, state, current, original, history } = await fixture(t)
  const start = history()
  state.trustArchive = false
  await assert.rejects(() => workbook.archiveSignature(request, trust), error => error.code === 'SIGNATURE_VERIFICATION_FAILED')
  state.trustArchive = true
  state.useOriginal = true
  await assert.rejects(() => workbook.archiveSignature(request, trust), error => error.code === 'SIGNATURE_VERIFICATION_FAILED')
  assert.deepEqual(current().nativeSignature, original)
  assert.equal(history(), start)
})

test('archive captures the detached reference bytes outside public command data', async t => {
  const { workbook, state, current, candidate, history } = await fixture(t)
  const uri = 'https://files.example.invalid/report.xml'
  const original = Uint8Array.of(2, 4, 6)
  const externalReferences = [{ uri, bytes: original }]
  const start = history()
  state.beforeReply = async () => { original.fill(0); externalReferences[0].uri = 'changed.xml' }
  await workbook.archiveSignature(request, { ...trust, externalReferences })
  assert.deepEqual(state.externalReferences, [{ uri, bytes: Uint8Array.of(2, 4, 6) }])
  assert.deepEqual(current().nativeSignature, candidate)
  assert.equal(history(), start + 1)
  await assert.rejects(async () => workbook.archiveSignature(request, { ...trust,
    externalReferences: [{ uri, bytes: original }, { uri, bytes: original }] }), error => error.code === 'SIGNATURE_INVALID_INPUT')
  assert.equal(state.archiveCalls, 1)
})
