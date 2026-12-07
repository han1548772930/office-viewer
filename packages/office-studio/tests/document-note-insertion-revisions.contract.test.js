import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, createRun, runText } from '../src/features/document/model/document-model.ts'
import { documentPendingRevisionCount, documentRevisionState, reconcileDocumentRevisionsAfterEdit, setDocumentRevisionState } from '../src/features/document/model/document-revisions.ts'
import { deleteDocumentNote, insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { createDocumentRevisionPreview, readDocumentReview, resolveDocumentRevisions } from '../src/features/document/services/document-review.ts'
import { applyImportedDocumentRevisions } from '../src/parser/document-native-revisions.ts'

// Deferred contracts. Native save/reopen is drafted separately in Rust.
const actor = { documentId: 'note-insertion', userId: 'author', author: 'Mira', date: '2026-12-05T12:00:00Z' }
function fixture(tracking = true) {
  const model = createBlankDocument(); model.id = actor.documentId
  model.blocks = [{ ...createParagraph('Before After'), id: 'p' }]
  setDocumentRevisionState(model, { version: 1, tracking, changes: [], unresolved: [] })
  return model
}
const point = { blockId: 'p', offset: 7 }, selection = { anchor: point, focus: point }

for (const kind of ['footnote', 'endnote']) test(kind + ' insertion is one structural revision with owned text and a rejectable reference', () => {
  const before = fixture(), model = cloneModel(before)
  insertDocumentNote(model, selection, kind, { noteId: 'added', text: 'Owned note 😀', customMark: '' })
  reconcileDocumentRevisionsAfterEdit(before, model, actor)
  const state = documentRevisionState(model)
  assert.equal(documentPendingRevisionCount(state), 1); assert.equal(state.changes.length, 0)
  assert.equal(state.notes[0].noteKind, kind)
  const review = readDocumentReview(model, actor, true)
  assert.equal(review.items[0].scope, 'note'); assert.equal(review.items[0].text, 'Owned note 😀')
  assert.equal(review.items[0].selection.anchor.offset, 7); assert.equal(review.items[0].selection.focus.offset, 7)
  const restored = createDocumentRevisionPreview(model, 'original')
  assert.equal(restored[kind + 's'].added, undefined)
  assert.equal(runText(restored.blocks[0].runs), 'Before After')
  assert.ok(model[kind + 's'].added, 'projection leaves the author model intact')
  const snapshot = JSON.parse(JSON.stringify(model))
  resolveDocumentRevisions(snapshot, 'reject', { id: state.notes[0].id }, actor)
  assert.equal(snapshot[kind + 's'].added, undefined); assert.equal(documentPendingRevisionCount(documentRevisionState(snapshot)), 0)
  resolveDocumentRevisions(model, 'accept', { all: true }, actor)
  assert.ok(model[kind + 's'].added); assert.equal(documentPendingRevisionCount(documentRevisionState(model)), 0)
})

test('rejecting an inserted note removes its owned pending text while retaining unrelated paragraph revisions', () => {
  const before = fixture(), model = cloneModel(before)
  insertDocumentNote(model, selection, 'footnote', { noteId: 'added', text: 'Owned' })
  reconcileDocumentRevisionsAfterEdit(before, model, actor)
  const state = documentRevisionState(model), blockId = model.footnotes.added.content.blocks[0].id
  setDocumentRevisionState(model, { ...state, changes: [
    { id: 'inside', kind: 'insertion', blockId, author: 'Mira', startOffset: 0, endOffset: 5 },
    { id: 'outside', kind: 'insertion', blockId: 'p', author: 'Mira', startOffset: 8, endOffset: 13,
      startNoteReferenceCount: 1, endNoteReferenceCount: 1 },
  ] })
  resolveDocumentRevisions(model, 'reject', { id: state.notes[0].id }, actor)
  assert.equal(model.footnotes.added, undefined)
  assert.deepEqual(documentRevisionState(model).changes.map(change => [change.id, change.startOffset, change.endOffset]), [['outside', 7, 12]])
})

test('native insertion around an automatic reference is promoted even though its raw visible text is empty', () => {
  const model = fixture(false), reference = { ...createRun('1'), id: 'ref', metadata: { note: { type: 'footnote', noteId: 'added' } } }
  model.blocks[0].runs = [createRun('A'), reference, createRun('B')]
  model.blocks[0].metadata.source = { details: { inlines: [
    { type: 'text', text: 'A' }, { type: 'text', text: '', noteReference: { kind: 'footnote', nativeId: 7 } }, { type: 'text', text: 'B' },
  ] } }
  model.blocks[0].runs.forEach((run, index) => { run.metadata = { ...run.metadata, officeParsedRunSource: { version: 1, index } } })
  model.footnotes = { added: { id: 'added', text: 'Owned', referenceBlockId: 'p', referenceRunId: 'ref' } }
  applyImportedDocumentRevisions(model, { version: 1, tracking: false, revisions: [{ id: 'native', kind: 'insertion', scope: 'text', text: '',
    author: 'Mira', childStart: 1, childEnd: 2,
    sourceRefs: [{ nodeId: 'p', partName: 'word/document.xml', story: 'body', start: 1, end: 1, offsetEncoding: 'utf-16' }] }] }, () => { throw new Error('No plain text revision') })
  const state = documentRevisionState(model)
  assert.equal(state.unresolved.length, 0); assert.equal(state.changes.length, 0); assert.equal(state.notes[0].noteId, 'added')
  resolveDocumentRevisions(model, 'reject', { all: true }, actor)
  assert.equal(runText(model.blocks[0].runs), 'AB'); assert.equal(model.footnotes.added, undefined)
})

test('deleting an unaccepted inserted note cancels that graph and its text revisions in the same candidate', () => {
  const source = fixture(), before = cloneModel(source)
  insertDocumentNote(before, selection, 'footnote', { noteId: 'added', text: 'Owned' })
  reconcileDocumentRevisionsAfterEdit(source, before, actor)
  const state = documentRevisionState(before)
  setDocumentRevisionState(before, { ...state, changes: [{ id: 'inside', kind: 'insertion',
    blockId: before.footnotes.added.content.blocks[0].id, author: 'Mira', startOffset: 0, endOffset: 5 }] })
  const after = cloneModel(before)
  deleteDocumentNote(after, 'footnote', 'added')
  reconcileDocumentRevisionsAfterEdit(before, after, actor)
  assert.equal(documentPendingRevisionCount(documentRevisionState(after)), 0)
  assert.equal(runText(after.blocks[0].runs), 'Before After')
})

test('note graph permissions deny structural acceptance and rejection before either changes the model', () => {
  const before = fixture(), model = cloneModel(before)
  insertDocumentNote(model, selection, 'footnote', { noteId: 'added', text: 'Owned' })
  reconcileDocumentRevisionsAfterEdit(before, model, actor)
  model.permissionRules = [{ id: 'note-lock', scope: 'entity', targetId: 'footnote:added', action: 'edit', effect: 'deny', userIds: ['author'] }]
  const source = structuredClone(model)
  for (const decision of ['accept', 'reject']) assert.throws(() => resolveDocumentRevisions(model, decision, { all: true }, actor))
  assert.deepEqual(model, source)
})
