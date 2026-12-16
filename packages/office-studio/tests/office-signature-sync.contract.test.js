import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { CalculationMode } from '../src/api/formula-public-contract.ts'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { assertSyncPolicyChange } from '../src/features/collaboration/sync-permissions.ts'
import { canonicalSyncContent } from '../src/features/collaboration/sync-content-model.ts'
import { withConfirmedSyncPublication } from '../src/features/collaboration/sync-confirmed-publication.ts'
import { SyncUnitSession } from '../src/features/collaboration/sync-unit-session.ts'

const signature = { version: 1, format: 'xlsx', packageBase64: 'AQID', packageSha256: 'a'.repeat(64),
  partNames: ['_xmlsignatures/sig1.xml'], graphErrors: [] }
function policy(manage) {
  return { ownerUserId: 'owner', canManage: manage, capabilities: { view: true, edit: true, manage }, grants: [
    { userId: 'editor', scope: { kind: 'unit' }, actions: ['view', 'edit'], deny: false },
  ] }
}

test('synchronized source changes require Manage even when whole-document editing is granted', () => {
  const before = canonicalSyncContent(createBlankWorkbook()), after = structuredClone(before); after.nativeSignature = signature
  assert.throws(() => assertSyncPolicyChange(policy(false), 'editor', before, after), error => error.code === 'PERMISSION_DENIED')
  assert.doesNotThrow(() => assertSyncPolicyChange(policy(true), 'editor', before, after))
  after.sheets[0].name = 'changed after signing'
  assert.throws(() => assertSyncPolicyChange(policy(true), 'owner', before, after), error => error.code === 'SIGNATURE_CONTENT_LOCKED')
})

test('unsigned retained sources may expire during ordinary author editing', () => {
  const before = canonicalSyncContent(createBlankWorkbook()); before.nativeSignature = { ...signature, partNames: [] }
  const after = structuredClone(before); delete after.nativeSignature; after.sheets[0].name = 'edited'
  assert.doesNotThrow(() => assertSyncPolicyChange(policy(false), 'editor', before, after))
})

test('confirmed remote signature transitions preserve author data and do not add a local history entry', t => {
  const studio = new OfficeStudio({ initialFormulaComputing: CalculationMode.NO_CALCULATION })
  t.onTestFinished(() => studio.dispose())
  const baseline = createBlankWorkbook(); baseline.id = 'signature-sync'
  const model = studio.createWorkbook(baseline, true), before = studio.getSynchronizedContent(model.id)
  const signed = structuredClone(before); signed.nativeSignature = signature
  const expected = () => ({ modelRevision: studio.getWorkbookRevision(model.id), historyGeneration: studio.editor.history.captureSavepoint(model.id).generation })
  studio.applySynchronizedContent(signed, expected())
  assert.deepEqual(studio.getWorkbookModel(model.id).nativeSignature, signature)
  const edited = structuredClone(signed); edited.sheets[0].name = 'forbidden'
  assert.throws(() => studio.applySynchronizedContent(edited, expected()), error => error.code === 'SIGNATURE_CONTENT_LOCKED')
  studio.applySynchronizedContent(before, expected())
  assert.equal(studio.getWorkbookModel(model.id).nativeSignature, undefined)
  assert.equal(studio.editor.history.units[model.id]?.undo.length ?? 0, 0)
})

test('authenticated restoration publishes a whole signed version and retires its exact permit', t => {
  const studio = new OfficeStudio({ initialFormulaComputing: CalculationMode.NO_CALCULATION })
  t.onTestFinished(() => studio.dispose())
  const baseline = createBlankWorkbook(); baseline.id = 'restore-signature'; baseline.nativeSignature = signature
  const model = studio.createWorkbook(baseline, true), current = studio.getSynchronizedContent(model.id)
  const historical = structuredClone(current)
  historical.sheets[0].name = 'Historical author'; historical.nativeSignature = { ...signature, packageSha256: 'b'.repeat(64) }
  const expected = () => ({ modelRevision: studio.getWorkbookRevision(model.id), historyGeneration: studio.editor.history.captureSavepoint(model.id).generation })
  assert.throws(() => studio.applySynchronizedContent(historical, expected()), error => error.code === 'SIGNATURE_CONTENT_LOCKED')
  withConfirmedSyncPublication(studio, historical, () => {
    const impostor = structuredClone(historical)
    assert.throws(() => studio.applySynchronizedContent(impostor, expected()), error => error.code === 'SIGNATURE_CONTENT_LOCKED')
    assert.throws(() => studio.applySynchronizedContent(historical, { ...expected(), localHistory: true }), error => error.code === 'SIGNATURE_CONTENT_LOCKED')
    studio.applySynchronizedContent(historical, expected())
  })
  assert.equal(studio.getWorkbookModel(model.id).sheets[0].name, 'Historical author')
  assert.equal(studio.getWorkbookModel(model.id).nativeSignature.packageSha256, 'b'.repeat(64))
  historical.sheets[0].name = 'tampered after scope'
  assert.throws(() => studio.applySynchronizedContent(historical, expected()), error => error.code === 'SIGNATURE_CONTENT_LOCKED')
  assert.equal(studio.editor.history.units[model.id]?.undo.length ?? 0, 0)
  const unsigned = structuredClone(current); unsigned.nativeSignature = { ...signature, partNames: [] }; unsigned.sheets[0].name = 'Unsigned source'
  withConfirmedSyncPublication(studio, unsigned, () => studio.applySynchronizedContent(unsigned, expected()))
  assert.deepEqual(studio.getWorkbookModel(model.id).nativeSignature, unsigned.nativeSignature)
})

test('a restored signed snapshot cannot carry an unconfirmed author edit through publication', async () => {
  const confirmed = canonicalSyncContent(createBlankWorkbook()); confirmed.nativeSignature = signature
  let publications = 0
  const session = new SyncUnitSession({ client: {}, journal: {}, unitId: confirmed.id, userId: 'owner',
    host: { assertCurrent() {}, read: () => confirmed, publish() { publications++ } },
    validatePending: (before, after) => assertSyncPolicyChange(policy(true), 'owner', before, after),
  })
  // Isolate the session's real optimistic publication boundary from networking.
  session.confirmed = { protocolVersion: 1, unitId: confirmed.id, revision: 1, timestamp: 1, model: confirmed }
  session.displayed = confirmed
  session.pending = [{ transactionId: 'pending', mutations: [{ kind: 'set',
    path: [{ kind: 'key', value: 'sheets' }, { kind: 'id', value: confirmed.sheets[0].id }, { kind: 'key', value: 'name' }], value: 'unconfirmed edit' }] }]
  await assert.rejects(session.publish(), error => error.code === 'SIGNATURE_CONTENT_LOCKED')
  assert.equal(publications, 0); session.dispose()
})


test('activating signed workbooks keeps each author/source pair and rejects later content edits', t => {
  const studio = new OfficeStudio({ initialFormulaComputing: CalculationMode.NO_CALCULATION })
  t.onTestFinished(() => studio.dispose())
  const baseline = createBlankWorkbook(); baseline.id = 'signed-activation'; baseline.nativeSignature = signature
  const plain = studio.activeWorkbookId, plainBefore = structuredClone(studio.getWorkbookModel(plain))
  studio.createWorkbook(baseline, false)
  const signedBefore = structuredClone(studio.getWorkbookModel(baseline.id))
  for (const id of [baseline.id, plain, baseline.id]) {
    studio.activateWorkbook(id)
    assert.equal(studio.getWorkbookModel(id).id, id)
    assert.equal(studio.getWorkbookRevision(id), 0)
    assert.equal(studio.editor.history.units[id]?.undo.length ?? 0, 0)
  }
  assert.deepEqual(studio.getWorkbookModel(plain), plainBefore)
  assert.deepEqual(studio.getWorkbookModel(baseline.id), signedBefore)
  assert.throws(() => studio.commitWorkbook(baseline.id, 'change signed author', draft => { draft.sheets[0].name = 'Changed' }),
    error => error.code === 'SIGNATURE_CONTENT_LOCKED')
  assert.deepEqual(studio.getWorkbookModel(baseline.id), signedBefore)
})
