import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { CalculationMode } from '../src/api/formula-public-contract.ts'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { assertSyncPolicyChange } from '../src/features/collaboration/sync-permissions.ts'
import { canonicalSyncContent } from '../src/features/collaboration/sync-content-model.ts'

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
