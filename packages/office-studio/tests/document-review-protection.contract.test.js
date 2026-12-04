import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, runText } from '../src/features/document/model/document-model.ts'
import { prepareDocumentRevisionCandidate, reconcileDocumentRevisionsAfterEdit } from '../src/features/document/model/document-revisions.ts'
import { applyAuthorizedDocumentReviewProtection, assertDocumentReviewProtectionPublication, isDocumentReviewOnly,
  nativeDocumentReviewProtection, prepareDocumentReviewProtectionCommit } from '../src/features/document/model/document-review-protection.ts'
import { readDocumentReview, resolveDocumentRevisions, setDocumentRevisionTracking } from '../src/features/document/services/document-review.ts'
import { replaceSelectionText } from '../src/features/document/services/document-text-replacement.ts'
import { verifyDocumentReviewProtectionPassword, wordReviewVerifier } from '../src/features/document/services/document-review-password.ts'
import { applyImportedDocumentRevisions } from '../src/parser/document-native-revisions.ts'

const editor = { documentId: 'review', userId: 'author' }
const lockedSettings = { edit: 'trackedChanges', enforcement: '1' }
const select = (start, end) => ({ anchor: { blockId: 'p', offset: start }, focus: { blockId: 'p', offset: end } })
function fixture(protection = lockedSettings) {
  const model = createBlankDocument()
  model.id = editor.documentId
  model.blocks = [{ ...createParagraph('A old text'), id: 'p' }]
  applyImportedDocumentRevisions(model, { version: 1, tracking: false, revisions: [], protection }, () => { throw new Error('No imported text runs expected') })
  return model
}
function commit(before, update, actor = { ...editor, trackingOverride: false }) {
  const candidate = cloneModel(before)
  const revisionActor = prepareDocumentRevisionCandidate(candidate, actor)
  update(candidate)
  reconcileDocumentRevisionsAfterEdit(before, candidate, revisionActor)
  const publication = prepareDocumentReviewProtectionCommit(before, candidate)
  assertDocumentReviewProtectionPublication(before, candidate, publication)
  return { candidate, publication }
}

test('native review-only requires tracked UTF-16 replacement despite the local preference and allows content history', () => {
  const model = fixture(), { candidate, publication } = commit(model, draft => replaceSelectionText(draft, select(2, 5), '🙂'))
  assert.equal(runText(candidate.blocks[0].runs), 'A 🙂 text')
  const state = readDocumentReview(candidate, editor, true, false)
  assert.deepEqual([state.tracking, state.globalTracking, state.localTracking], [true, false, false])
  assert.deepEqual(state.items.map(item => [item.kind, item.text, item.selection.anchor.offset, item.selection.focus.offset, item.editable]),
    [['deletion', 'old', 2, 2, false], ['insertion', '🙂', 2, 4, false]])
  assert.throws(() => setDocumentRevisionTracking(candidate, false, editor), /仅允许记录修订/)
  assert.throws(() => resolveDocumentRevisions(candidate, 'accept', { all: true }, editor), /仅允许记录修订/)
  assert.throws(() => resolveDocumentRevisions(candidate, 'reject', { id: state.items[1].id }, editor), /仅允许记录修订/)
  const undo = cloneModel(model)
  assert.doesNotThrow(() => assertDocumentReviewProtectionPublication(candidate, undo, publication))
  assert.equal(isDocumentReviewOnly(undo), true)
  assert.throws(() => assertDocumentReviewProtectionPublication(candidate, cloneModel(model)), /仅允许记录修订/)
})

test('unsafe edits cannot smuggle formatting, paragraph moves or raw protection and revision changes into a protected commit', () => {
  const model = fixture()
  const mutate = update => assert.throws(() => commit(model, update), /仅允许记录修订|文档保护命令/)
  mutate(draft => { draft.blocks.unshift(createParagraph('another paragraph')) })
  mutate(draft => { draft.blocks[0].runs[0].bold = true })
  mutate(draft => { draft.metadata.documentReviewProtection.enforcement = '0' })
  mutate(draft => { draft.metadata.documentRevisions = { version: 1, tracking: true, changes: [], unresolved: [] } })
  mutate(draft => { replaceSelectionText(draft, select(2, 5), 'new'); draft.blocks[0].runs[0].bold = true })
  const edited = commit(model, draft => replaceSelectionText(draft, select(2, 2), 'a')).candidate
  assert.throws(() => commit(edited, draft => replaceSelectionText(draft, select(2, 3), ''), { ...editor, userId: 'someone-else' }), /仅允许记录修订/)
  const cancelled = commit(edited, draft => replaceSelectionText(draft, select(2, 3), '')).candidate
  assert.equal(runText(cancelled.blocks[0].runs), 'A old text')
  assert.deepEqual(readDocumentReview(cancelled, editor, true).items, [])
})

test('explicitly disabled native mode and view-only permissions remain independent; historical callbacks cannot change the lock', () => {
  const model = fixture({ edit: 'trackedChanges', enforcement: '0' })
  assert.equal(isDocumentReviewOnly(model), false)
  assert.equal(isDocumentReviewOnly(fixture({ edit: 'trackedChanges' })), true, 'match Word and ONLYOFFICE when enforcement is omitted')
  const locked = commit(model, draft => applyAuthorizedDocumentReviewProtection(draft, nativeDocumentReviewProtection(model), lockedSettings))
  assert.throws(() => assertDocumentReviewProtectionPublication(locked.candidate, cloneModel(model), locked.publication), /文档保护命令/)
  assert.equal(isDocumentReviewOnly(locked.candidate), true)
  const permissionRules = [{ id: 'no-edit', scope: 'document', action: 'edit', effect: 'deny', userIds: ['author'] }]
  assert.throws(() => setDocumentRevisionTracking({ ...model, permissionRules }, true, editor))
  assert.throws(() => assertDocumentReviewProtectionPublication(locked.candidate, cloneModel(model)), /不能覆盖/)
})

// Fixed bytes generated from Method 2's published XOR table and a separate SHA-512 implementation.
const salt = 'AAECAwQFBgcICQoLDA0ODw=='
const suffix = 'wtvoDNux5SBVx6GMKd1efNVkaPqWxoK+ZDkep7XLp71/9uhk5007vB1zzxdmK2vg+eQEebLsWlnNTj1BPXJHGg=='
const rawPrefix = 'Y4aemUR1AkFMRmYo2m5mopkuSefOZ92bRmbBATuoRyNz7vQ2xNrFW8GBcjNnUdRy4iiOkA6SnomrYT/EF8s0MA=='
const owner = { unitId: 'review', revision: 2, assertCurrent() {} }
const client = {
  submit({ input, params }) {
    let hash = createHash('sha512').update(input).digest()
    for (let i = 0; i < params.spinCount; ++i) {
      const count = Buffer.alloc(4); count.writeUInt32LE(i)
      hash = createHash('sha512').update(hash).update(count).digest()
    }
    return { promise: Promise.resolve({ output: { kind: 'officePassword', hash } }) }
  },
}

test('Word legacy salt suffix and ONLYOFFICE raw named verifiers both require the correct password', async () => {
  assert.equal(wordReviewVerifier('password'), 'AF837A14')
  const legacy = { cryptAlgorithmSid: '14', cryptSpinCount: '4', salt, hash: suffix }
  const named = { algorithmName: 'SHA-512', spinCount: '4', saltValue: salt, hashValue: rawPrefix }
  for (const credential of [legacy, named]) {
    assert.equal(await verifyDocumentReviewProtectionPassword(client, credential, 'password', owner, {}), true)
    assert.equal(await verifyDocumentReviewProtectionPassword(client, credential, 'wrong', owner, {}), false)
    assert.equal(await verifyDocumentReviewProtectionPassword(client, credential, '', owner, {}), false)
  }
  await assert.rejects(verifyDocumentReviewProtectionPassword(client, { cryptAlgorithmSid: '429' }, '', owner, {}), /验证参数/)
})
