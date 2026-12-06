import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, runText } from '../src/features/document/model/document-model.ts'
import { setDocumentNoteBodyMarkers } from '../src/features/document/model/document-note-body-marker.ts'
import { prepareDocumentRevisionCandidate, reconcileDocumentRevisionsAfterEdit, transferDocumentRevisionTextEdits } from '../src/features/document/model/document-revisions.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { documentModelForStoredBlockHost, applyDocumentBlockHostModel } from '../src/features/document/services/document-block-host.ts'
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

for (const kind of ['footnote', 'endnote']) test(kind + ' insertion remains a tracked structural edit under review-only protection', () => {
  const model = fixture()
  const { candidate, publication } = commit(model, draft => {
    // The public command prepares a separate plan before it publishes into the
    // history candidate. Both the exact edit journal and protection proof move.
    const plan = cloneModel(draft)
    insertDocumentNote(plan, select(2, 2), kind, { noteId: 'review-note', text: 'Tracked note', customMark: '' })
    Object.assign(draft, plan)
    transferDocumentRevisionTextEdits(plan, draft)
  })
  const state = readDocumentReview(candidate, editor, true)
  assert.deepEqual(state.items.map(item => [item.scope, item.kind, item.text, item.editable]),
    [['note', 'insertion', 'Tracked note', false]])
  assert.equal(runText(candidate.blocks[0].runs), 'A old text', 'an empty reference still records the structural edit')
  for (const decision of ['accept', 'reject']) assert.throws(() => resolveDocumentRevisions(candidate, decision, { all: true }, editor), /仅允许记录修订/)
  assert.doesNotThrow(() => assertDocumentReviewProtectionPublication(candidate, cloneModel(model), publication))
})

test('the note insertion proof cannot authorize subsequent content edits, settings or a forged persisted proof', () => {
  const model = fixture(), insert = draft => insertDocumentNote(draft, select(2, 2), 'footnote', { noteId: 'review-note', text: 'Tracked note' })
  for (const update of [
    draft => { insert(draft); draft.blocks[0].runs[0].text = 'changed' },
    draft => { insert(draft); draft.blocks[0].runs[0].bold = true },
    draft => { insert(draft); draft.footnotes['review-note'].text = 'unsealed' },
    draft => { insert(draft); draft.metadata.footnoteSettings = { start: 7 } },
    draft => { insert(draft); const snapshot = cloneModel(draft); Object.assign(snapshot.metadata, { noteInsertionProof: true }); Object.assign(draft, snapshot) },
  ]) assert.throws(() => commit(model, update), /仅允许记录修订/)
  for (const options of [{ settings: null }, { sectionId: 'section' }, { suppressEndnotes: false }, { decorationContentControls: {} }]) {
    assert.throws(() => commit(model, draft => insertDocumentNote(draft, select(2, 2), 'footnote', options)), /仅允许记录修订/)
  }
  const plan = cloneModel(model); insert(plan)
  assert.throws(() => commit(model, draft => Object.assign(draft, cloneModel(plan))), /仅允许记录修订/,
    'copying persisted content cannot recreate the nonpersistent proof')
})

test('review-only tracks note-body symbol removal and text while rejecting source/style tampering and other authors pending symbols', () => {
  const model = fixture(), host = { kind: 'note', noteKind: 'footnote', noteId: 'n' }
  insertDocumentNote(model, select(2, 2), 'footnote', { noteId: 'n', text: 'AB' })
  const block = model.footnotes.n.content.blocks[0], word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  const marker = { id: 'symbol', offset: 1, noteReferenceCount: 0, source: { version: 1, sourceXml: `<w:footnoteRef xmlns:w="${word}"/>`,
    sourceFormat: { version: 1, propertiesXml: '<w:rPr/>', namespaces: { w: word } } } }
  const writeSymbol = draft => {
    const scoped = documentModelForStoredBlockHost(draft, host)
    setDocumentNoteBodyMarkers(scoped.blocks[0], { version: 1, kind: 'footnote', markers: [cloneModel(marker)] })
    applyDocumentBlockHostModel(draft, host, scoped, { stored: true })
  }
  writeSymbol(model)
  const remove = draft => {
    const scoped = documentModelForStoredBlockHost(draft, host), point = { blockId: block.id, offset: 1 }
    replaceSelectionText(scoped, { anchor: point, focus: point }, '', undefined, { sourceBodyMarkerCounts: { start: 0, end: 1 } })
    applyDocumentBlockHostModel(draft, host, scoped, { stored: true })
  }
  const deleted = commit(model, remove).candidate
  assert.deepEqual(readDocumentReview(deleted, editor, true).items.map(item => [item.scope, item.kind, item.editable]), [['bodyMarker', 'deletion', false]])
  const changedText = commit(deleted, draft => {
    const scoped = documentModelForStoredBlockHost(draft, host), point = { blockId: block.id, offset: 0 }
    replaceSelectionText(scoped, { anchor: point, focus: point }, 'new')
    applyDocumentBlockHostModel(draft, host, scoped, { stored: true })
  }).candidate
  assert.equal(changedText.footnotes.n.text, 'newAB')
  for (const malicious of [
    draft => { draft.footnotes.n.customMark = 'changed' },
    draft => { draft.footnotes.n.content.blocks[0].style.align = 'right' },
    draft => { draft.footnotes.n.content.blocks[0].runs[0].bold = true },
    draft => { draft.footnotes.n.text = 'forged cache' },
  ]) assert.throws(() => commit(model, draft => { remove(draft); malicious(draft) }), /仅允许记录修订/)
  const inserted = commit(deleted, writeSymbol).candidate
  assert.throws(() => commit(inserted, remove, { ...editor, userId: 'other' }), /仅允许记录修订/)
  for (const decision of ['accept', 'reject']) assert.throws(() => resolveDocumentRevisions(deleted, decision, { all: true }, editor), /仅允许记录修订/)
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
