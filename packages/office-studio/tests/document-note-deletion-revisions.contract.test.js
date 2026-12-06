import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, createRun, runText } from '../src/features/document/model/document-model.ts'
import { documentRevisionState, reconcileDocumentRevisionsAfterEdit, setDocumentRevisionState } from '../src/features/document/model/document-revisions.ts'
import { setNativeDocumentReviewProtection } from '../src/features/document/model/document-review-protection.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { prepareDocumentNoteMutation } from '../src/features/document/notes/document-note-mutations.ts'
import { createDocumentRevisionPreview, readDocumentReview, resolveDocumentRevisions } from '../src/features/document/services/document-review.ts'
import { setDocumentBookmarks, documentBookmarkMetadata } from '../src/features/document/model/document-bookmark-anchors.ts'
import { replaceSelectionText } from '../src/features/document/services/document-text-replacement.ts'
import { applyImportedDocumentRevisions } from '../src/parser/document-native-revisions.ts'
import { permissionTargetsForChangedNoteRevisions } from '../src/features/document/permissions/document-note-permissions.ts'

const actor = { documentId: 'note-deletion', userId: 'user', author: 'Mira', date: '2026-12-05T12:00:00Z' }
const point = (offset) => ({ anchor: { blockId: 'p', offset }, focus: { blockId: 'p', offset } })
function fixture(kind, customMark) {
  const model = createBlankDocument()
  model.id = actor.documentId
  model.blocks = [{ ...createParagraph('abcdef'), id: 'p' }]
  insertDocumentNote(model, point(3), kind, { noteId: 'note', text: 'Restorable note', customMark })
  setDocumentRevisionState(model, { version: 1, tracking: true, changes: [], unresolved: [] })
  return model
}

for (const [kind, customMark] of [['footnote', ''], ['endnote', '※']]) test(kind + ' deletion survives a snapshot and can be rejected after a separate author edit', () => {
  const before = fixture(kind, customMark)
  const { model: removed } = prepareDocumentNoteMutation(before, { type: 'delete', kind, noteId: 'note' }, actor)
  reconcileDocumentRevisionsAfterEdit(before, removed, actor)
  const [change] = documentRevisionState(removed).noteDeletions
  assert.equal(documentRevisionState(removed).changes.length, 0)
  assert.equal(removed[kind + 's'].note, undefined)
  assert.equal(change.anchor.offset, 3)
  assert.equal(readDocumentReview(removed, actor, true).items[0].text, 'Restorable note')
  assert.equal(createDocumentRevisionPreview(removed, 'original')[kind + 's'].note.text, 'Restorable note')
  assert.equal(createDocumentRevisionPreview(removed, 'final')[kind + 's'].note, undefined)
  const reopened = JSON.parse(JSON.stringify(removed))
  replaceSelectionText(reopened, point(0), '🙂')
  reconcileDocumentRevisionsAfterEdit(removed, reopened, { ...actor, trackingOverride: false })
  assert.equal(documentRevisionState(reopened).noteDeletions[0].anchor.offset, 5)
  resolveDocumentRevisions(reopened, 'reject', { id: change.id }, actor)
  assert.equal(runText(reopened.blocks[0].runs), '🙂abc' + customMark + 'def')
  assert.equal(reopened[kind + 's'].note.text, 'Restorable note')
  resolveDocumentRevisions(removed, 'accept', { id: change.id }, actor)
  assert.equal(removed[kind + 's'].note, undefined)
  assert.deepEqual(documentRevisionState(removed).noteDeletions, [])
})

test('the actual note deletion command records the change under tracked-only protection', () => {
  const before = fixture('footnote', '*')
  setNativeDocumentReviewProtection(before, { edit: 'trackedChanges', enforcement: '1' })
  const { model } = prepareDocumentNoteMutation(before, { type: 'delete', kind: 'footnote', noteId: 'note' }, actor)
  reconcileDocumentRevisionsAfterEdit(before, model, actor)
  assert.equal(documentRevisionState(model).noteDeletions.length, 1)
  assert.equal(readDocumentReview(model, actor, true).items[0].editable, false)
  const tampered = prepareDocumentNoteMutation(before, { type: 'delete', kind: 'footnote', noteId: 'note' }, actor).model
  tampered.name = 'Outside the sealed operation'
  assert.throws(() => reconcileDocumentRevisionsAfterEdit(before, tampered, actor))
})

test('rejection restores a note bookmark while retaining a later unrelated bookmark', () => {
  const before = fixture('footnote', '*'), noteBlock = before.footnotes.note.content.blocks[0].id
  const host = { kind: 'note', noteKind: 'footnote', noteId: 'note' }
  const saved = { id: 'saved', name: 'Saved', host, start: { blockId: noteBlock, offset: 0 }, end: { blockId: noteBlock, offset: 3 } }
  setDocumentBookmarks(before, [saved])
  const { model } = prepareDocumentNoteMutation(before, { type: 'delete', kind: 'footnote', noteId: 'note' }, actor)
  reconcileDocumentRevisionsAfterEdit(before, model, actor)
  assert.deepEqual(documentBookmarkMetadata(model.metadata), [])
  const later = { id: 'later', name: 'Later', start: { blockId: 'p', offset: 1 }, end: { blockId: 'p', offset: 2 } }
  setDocumentBookmarks(model, [later])
  resolveDocumentRevisions(model, 'reject', { all: true }, actor)
  assert.deepEqual(documentBookmarkMetadata(model.metadata), [later, saved])
})

test('restoring adjacent empty references preserves source order after either restoration order', () => {
  const original = fixture('footnote', '')
  const stateBeforeInsertion = documentRevisionState(original)
  insertDocumentNote(original, point(3), 'footnote', { noteId: 'second', text: 'Another note', customMark: '' })
  setDocumentRevisionState(original, stateBeforeInsertion)
  const order = original.blocks[0].runs.flatMap(run => run.metadata?.note?.noteId ?? [])
  const deleteNote = (model, noteId) => {
    const plan = prepareDocumentNoteMutation(model, { type: 'delete', kind: 'footnote', noteId }, actor)
    reconcileDocumentRevisionsAfterEdit(model, plan.model, actor)
    return plan.model
  }
  const final = deleteNote(deleteNote(original, order[1]), order[0])
  for (const reverse of [true, false]) {
    const model = cloneModel(final)
    const ids = documentRevisionState(model).noteDeletions.map(change => change.id)
    if (reverse) ids.reverse()
    for (const id of ids) resolveDocumentRevisions(model, 'reject', { id }, actor)
    assert.deepEqual(model.blocks[0].runs.flatMap(run => run.metadata?.note?.noteId ?? []), order)
  }
})

test('metadata-only acceptance and its history replay retain the deleted note ACL scope', () => {
  const original = fixture('footnote', '*')
  const before = prepareDocumentNoteMutation(original, { type: 'delete', kind: 'footnote', noteId: 'note' }, actor).model
  reconcileDocumentRevisionsAfterEdit(original, before, actor)
  const accepted = cloneModel(before)
  resolveDocumentRevisions(accepted, 'accept', { all: true }, actor)
  for (const [from, to] of [[before, accepted], [accepted, before]]) {
    const targets = permissionTargetsForChangedNoteRevisions(from, to)
    assert.ok(targets.some(target => target.scope === 'entity' && target.id === 'footnote:note'))
  }
})

test('a retained native deletion needs a unique matching note definition and restores the custom label', () => {
  const model = fixture('endnote', '')
  const note = model.endnotes.note
  model.endnotes = { '42': { ...note, id: '42', referenceBlockId: '', referenceRunId: '',
    customMark: undefined, metadata: { officeNoteSource: { version: 1, nativeId: 42, noteType: 'normal' } } } }
  model.blocks[0].runs = [createRun('abcdef')]
  model.blocks[0].metadata.source = { details: { inlines: [{ type: 'text', text: 'abcdef' }] } }
  model.blocks[0].runs[0].metadata = { officeParsedRunSource: { version: 1, index: 0 } }
  const input = { version: 1, tracking: false, revisions: [{ id: 'native', kind: 'deletion', scope: 'text', text: '※', author: 'Mira',
    sourceRefs: [{ nodeId: 'p', partName: 'word/document.xml', story: 'body', start: 3, end: 3, offsetEncoding: 'utf-16' }] }],
    boundaries: [{ id: 'native', startOffset: 3, endOffset: 3, startNoteReferenceCount: 0, endNoteReferenceCount: 0,
      startBodyMarkerCount: 0, endBodyMarkerCount: 0, bodyMarkerTotal: 0,
      deletedNoteReference: { type: 'text', text: '※', noteReference: { kind: 'endnote', id: 42, customMark: '※', customMarkFollows: true, sourceXml: '<w:endnoteReference/>' } } }] }
  const normalizeRun = (value, id) => ({ ...createRun(value.text), id, metadata: { noteReference: value.noteReference } })
  const mismatched = cloneModel(model)
  mismatched.endnotes['42'].metadata.officeNoteSource.nativeId = 43
  applyImportedDocumentRevisions(mismatched, input, normalizeRun)
  assert.equal(documentRevisionState(mismatched).unresolved.length, 1)
  assert.ok(mismatched.endnotes['42'])
  applyImportedDocumentRevisions(model, input, normalizeRun)
  assert.equal(documentRevisionState(model).unresolved.length, 0)
  assert.equal(model.endnotes['42'], undefined)
  resolveDocumentRevisions(model, 'reject', { all: true }, actor)
  assert.equal(model.endnotes['42'].customMark, '※')
  assert.equal(runText(model.blocks[0].runs), 'abc※def')
})
