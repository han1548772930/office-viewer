import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, runText } from '../src/features/document/model/document-model.ts'
import { documentRevisionState, reconcileDocumentRevisionsAfterEdit, setDocumentRevisionState } from '../src/features/document/model/document-revisions.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { documentModelForStoredBlockHost, applyDocumentBlockHostModel } from '../src/features/document/services/document-block-host.ts'
import { replaceSelectionText } from '../src/features/document/services/document-text-replacement.ts'
import { createDocumentRevisionPreview, readDocumentReview, resolveDocumentRevisions } from '../src/features/document/services/document-review.ts'
import { applyImportedDocumentRevisions } from '../src/parser/document-native-revisions.ts'
import { prepareDocumentNoteMutation } from '../src/features/document/notes/document-note-mutations.ts'
import { setNativeDocumentReviewProtection } from '../src/features/document/model/document-review-protection.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'

const actor = { documentId: 'marker-revisions', userId: 'author', author: 'Mira', date: '2026-12-05T12:00:00Z' }
const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const source = { version: 1, sourceXml: `<w:footnoteRef xmlns:w="${word}"/>`, sourceFormat: { version: 1, propertiesXml: '<w:rPr/>', namespaces: { w: word } } }
const host = { kind: 'note', noteKind: 'footnote', noteId: 'n' }
function fixture(markers = [{ id: 'mark', offset: 1, noteReferenceCount: 0, source }]) {
  const model = createBlankDocument(); model.id = actor.documentId
  model.blocks = [{ ...createParagraph('Body'), id: 'p' }]
  const point = { blockId: 'p', offset: 2 }
  insertDocumentNote(model, { anchor: point, focus: point }, 'footnote', { noteId: 'n', text: 'ABCD' })
  const block = model.footnotes.n.content.blocks[0]; block.id = 'note-p'
  block.metadata.officeNoteBodyMarkers = { version: 1, kind: 'footnote', markers: cloneModel(markers) }
  setDocumentRevisionState(model, { version: 1, tracking: true, changes: [], unresolved: [] })
  return model
}
const block = model => model.footnotes.n.content.blocks[0]
function edit(before, update) {
  const after = cloneModel(before); update(after); reconcileDocumentRevisionsAfterEdit(before, after, actor); return after
}
function remove(model, start = 0, end = 1) {
  const scoped = documentModelForStoredBlockHost(model, host), point = { blockId: 'note-p', offset: 1 }
  replaceSelectionText(scoped, { anchor: point, focus: point }, '', undefined, { sourceBodyMarkerCounts: { start, end } })
  applyDocumentBlockHostModel(model, host, scoped, { stored: true })
}

test('a marker-only deletion is independently rejectable, rebases with text, and survives an ordinary snapshot', () => {
  const original = fixture(), removed = edit(original, remove)
  assert.equal(runText(block(removed).runs), 'ABCD')
  assert.equal(documentRevisionState(removed).changes.length, 0)
  assert.deepEqual(readDocumentReview(removed, actor, true).items.map(item => [item.scope, item.kind]), [['bodyMarker', 'deletion']])
  const after = edit(removed, draft => {
    const scoped = documentModelForStoredBlockHost(draft, host), point = { blockId: 'note-p', offset: 0 }
    replaceSelectionText(scoped, { anchor: point, focus: point }, '🙂')
    applyDocumentBlockHostModel(draft, host, scoped, { stored: true })
  })
  assert.equal(documentRevisionState(after).bodyMarkers[0].anchor.offset, 3)
  const textOnly = cloneModel(after)
  resolveDocumentRevisions(textOnly, 'reject', { id: documentRevisionState(textOnly).changes[0].id }, actor)
  assert.equal(documentRevisionState(textOnly).bodyMarkers[0].anchor.offset, 1, 'review decisions also rebase the pending deleted symbol')
  const restored = JSON.parse(JSON.stringify(after)), id = documentRevisionState(restored).bodyMarkers[0].id
  resolveDocumentRevisions(restored, 'reject', { id }, actor)
  assert.deepEqual(block(restored).metadata.officeNoteBodyMarkers.markers.map(marker => [marker.id, marker.offset]), [['mark', 3]])
  assert.equal(documentRevisionState(restored).changes.length, 1, 'the unrelated author insertion remains pending')
  resolveDocumentRevisions(removed, 'accept', { all: true }, actor)
  assert.deepEqual(block(removed).metadata.officeNoteBodyMarkers.markers, [])
  assert.deepEqual(block(createDocumentRevisionPreview(after, 'original')).metadata.officeNoteBodyMarkers.markers.map(marker => marker.offset), [1])
})

test('multiple same-point removals restore source order and a move has independent old/new marker identities', () => {
  const original = fixture(['a', 'b', 'c'].map(id => ({ id, offset: 1, noteReferenceCount: 0, source })))
  const removed = edit(original, draft => remove(draft, 0, 2))
  resolveDocumentRevisions(removed, 'reject', { all: true }, actor)
  assert.deepEqual(block(removed).metadata.officeNoteBodyMarkers.markers.map(marker => marker.id), ['a', 'b', 'c'])
  const moved = edit(fixture(), draft => { block(draft).metadata.officeNoteBodyMarkers.markers[0].offset = 3 })
  assert.deepEqual(documentRevisionState(moved).bodyMarkers.map(change => change.kind), ['deletion', 'insertion'])
  assert.notEqual(block(moved).metadata.officeNoteBodyMarkers.markers[0].id, 'mark')
  resolveDocumentRevisions(moved, 'reject', { all: true }, actor)
  assert.deepEqual(block(moved).metadata.officeNoteBodyMarkers.markers.map(marker => [marker.id, marker.offset]), [['mark', 1]])
})

test('a newly inserted symbol can be cancelled without recording a phantom deletion', () => {
  const original = fixture([]), inserted = edit(original, draft => {
    block(draft).metadata.officeNoteBodyMarkers.markers.push({ id: 'added', offset: 1, noteReferenceCount: 0, source })
  })
  assert.equal(documentRevisionState(inserted).bodyMarkers[0].kind, 'insertion')
  const removed = edit(inserted, remove)
  assert.deepEqual(documentRevisionState(removed).bodyMarkers ?? [], [])
})

test('native proof promotes a pure deleted automatic symbol without manufacturing deleted text', () => {
  const model = fixture([])
  applyImportedDocumentRevisions(model, { version: 1, tracking: false, revisions: [{ id: 'removed', kind: 'deletion', scope: 'text', author: 'Mira', text: '',
    sourceRefs: [{ nodeId: 'note-p', partName: 'word/footnotes.xml', story: 'footnote', start: 1, end: 1, offsetEncoding: 'utf-16' }] }],
    boundaries: [{ id: 'removed', startOffset: 1, endOffset: 1, startNoteReferenceCount: 0, endNoteReferenceCount: 0,
      startBodyMarkerCount: 0, endBodyMarkerCount: 0, bodyMarkerTotal: 0, deletedBodyMarker: { id: 'mark', source } }] }, () => { throw new Error('No text revision') })
  assert.equal(documentRevisionState(model).unresolved.length, 0)
  assert.equal(documentRevisionState(model).bodyMarkers[0].kind, 'deletion')
  resolveDocumentRevisions(model, 'reject', { all: true }, actor)
  assert.deepEqual(block(model).metadata.officeNoteBodyMarkers.markers.map(marker => marker.id), ['mark'])
})

test('cross-paragraph marker movement keeps each native boundary and is independently rejectable', () => {
  const before = fixture(), note = before.footnotes.n
  const second = { ...createParagraph('🙂EF'), id: 'note-second' }
  note.content = projectDocumentStoryBlocks({ ...note.content, blocks: [...note.content.blocks, second] }, 'display').content
  note.text = runText(note.content.runs)
  const plan = prepareDocumentNoteMutation(before, { type: 'edit-body-marker', kind: 'footnote', noteId: 'n', markerId: 'mark',
    destination: { blockId: second.id, offset: 2, noteReferenceCount: 0, bodyMarkerCount: 0 } }, actor)
  reconcileDocumentRevisionsAfterEdit(before, plan.model, actor)
  const revisions = documentRevisionState(plan.model)
  assert.deepEqual(revisions.bodyMarkers.map(change => [change.kind, change.blockId ?? change.anchor.blockId]),
    [['deletion', 'note-p'], ['insertion', 'note-second']])
  const scoped = documentModelForStoredBlockHost(plan.model, host)
  assert.equal(scoped.blocks[1].metadata.officeNoteBodyMarkers.markers[0].offset, 2)
  resolveDocumentRevisions(plan.model, 'reject', { all: true }, actor)
  assert.deepEqual(block(plan.model).metadata.officeNoteBodyMarkers.markers.map(marker => marker.id), ['mark'])
  assert.deepEqual(plan.model.footnotes.n.content.blocks[1].metadata.officeNoteBodyMarkers.markers, [])
})

test('tracked-only marker deletion is authorized through the real note command transaction', () => {
  const before = fixture()
  setNativeDocumentReviewProtection(before, { edit: 'trackedChanges', enforcement: '1' })
  const request = { type: 'edit-body-marker', kind: 'footnote', noteId: 'n', markerId: 'mark' }
  const { model } = prepareDocumentNoteMutation(before, request, actor)
  reconcileDocumentRevisionsAfterEdit(before, model, actor)
  assert.equal(documentRevisionState(model).changes.length, 0)
  assert.equal(documentRevisionState(model).bodyMarkers[0].kind, 'deletion')
  assert.equal(readDocumentReview(model, actor, true).items[0].editable, false)
  const blank = fixture([])
  const inserted = edit(blank, draft => { block(draft).metadata.officeNoteBodyMarkers.markers.push({ id: 'mark', offset: 1, noteReferenceCount: 0, source }) })
  setNativeDocumentReviewProtection(inserted, { edit: 'trackedChanges', enforcement: '1' })
  const other = { ...actor, userId: 'different-author' }
  const removal = prepareDocumentNoteMutation(inserted, request, other).model
  assert.throws(() => reconcileDocumentRevisionsAfterEdit(inserted, removal, other))
})

test('moving an automatic body symbol into another footnote keeps independent native ownership and rejects as one edit', () => {
  const before = fixture(), insertion = { blockId: 'p', offset: 0 }
  insertDocumentNote(before, { anchor: insertion, focus: insertion }, 'footnote', { noteId: 'other', text: 'Other note' })
  const destination = before.footnotes.other.content.blocks[0]
  destination.id = 'other-note'
  setDocumentRevisionState(before, { version: 1, tracking: true, changes: [], unresolved: [] })
  const plan = prepareDocumentNoteMutation(before, { type: 'edit-body-marker', kind: 'footnote', noteId: 'n', markerId: 'mark',
    destination: { blockId: destination.id, offset: 2, noteReferenceCount: 0, bodyMarkerCount: 0 } }, actor)
  reconcileDocumentRevisionsAfterEdit(before, plan.model, actor)
  const revisions = documentRevisionState(plan.model)
  assert.deepEqual(revisions.bodyMarkers.map(change => [change.kind, change.noteId]), [['deletion', 'n'], ['insertion', 'other']])
  assert.equal(revisions.changes.length, 0)
  assert.deepEqual(block(plan.model).metadata.officeNoteBodyMarkers.markers, [])
  const marker = plan.model.footnotes.other.content.blocks[0].metadata.officeNoteBodyMarkers.markers[0]
  assert.equal(marker.offset, 2)
  assert.notEqual(marker.id, 'mark')
  assert.deepEqual(marker.source, source, 'font and native source stay independent from the destination note label')
  resolveDocumentRevisions(plan.model, 'reject', { all: true }, actor)
  assert.deepEqual(block(plan.model).metadata.officeNoteBodyMarkers.markers.map(item => [item.id, item.offset]), [['mark', 1]])
  assert.deepEqual(plan.model.footnotes.other.content.blocks[0].metadata.officeNoteBodyMarkers.markers, [])
})

test('a cross-note body symbol checks destination ACL before publishing any source change', () => {
  const before = fixture(), insertion = { blockId: 'p', offset: 0 }
  insertDocumentNote(before, { anchor: insertion, focus: insertion }, 'footnote', { noteId: 'other', text: 'Other note' })
  const destination = before.footnotes.other.content.blocks[0]
  before.permissionRules = [{ id: 'destination', scope: 'entity', targetId: 'footnote:other', action: 'edit', effect: 'deny', userIds: ['author'] }]
  const snapshot = cloneModel(before)
  assert.throws(() => prepareDocumentNoteMutation(before, { type: 'edit-body-marker', kind: 'footnote', noteId: 'n', markerId: 'mark',
    destination: { blockId: destination.id, offset: 0, noteReferenceCount: 0, bodyMarkerCount: 0 } }, actor))
  assert.deepEqual(before, snapshot)
  delete before.permissionRules
  insertDocumentNote(before, { anchor: insertion, focus: insertion }, 'endnote', { noteId: 'end', text: 'Endnote' })
  before.permissionRules = [{ id: 'end-destination', scope: 'entity', targetId: 'endnote:end', action: 'edit', effect: 'deny', userIds: ['author'] }]
  const endSnapshot = cloneModel(before)
  assert.throws(() => prepareDocumentNoteMutation(before, { type: 'edit-body-marker', kind: 'footnote', noteId: 'n', markerId: 'mark',
    destination: { blockId: before.endnotes.end.content.blocks[0].id, offset: 0, noteReferenceCount: 0, bodyMarkerCount: 0 } }, actor))
  assert.deepEqual(before, endSnapshot)
})

for (const reverse of [false, true]) test(`${reverse ? 'endnote to footnote' : 'footnote to endnote'} symbol movement retains independent kinds and native source`, () => {
  const before = fixture(), point = { blockId: 'p', offset: 0 }
  insertDocumentNote(before, { anchor: point, focus: point }, 'endnote', { noteId: 'end', text: 'Endnote' })
  const foot = block(before), end = before.endnotes.end.content.blocks[0]
  end.id = 'end-body'
  const originalSource = { ...source, sourceXml: `<w:${reverse ? 'endnote' : 'footnote'}Ref xmlns:w="${word}"/>` }
  if (reverse) {
    foot.metadata.officeNoteBodyMarkers.markers = []
    end.metadata.officeNoteBodyMarkers = { version: 1, kind: 'endnote', markers: [{ id: 'mark', offset: 1, noteReferenceCount: 0, source: originalSource }] }
  }
  const [sourceKind, sourceId, targetKind, targetId, destination] = reverse
    ? ['endnote', 'end', 'footnote', 'n', foot] : ['footnote', 'n', 'endnote', 'end', end]
  setDocumentRevisionState(before, { version: 1, tracking: true, changes: [], unresolved: [] })
  const plan = prepareDocumentNoteMutation(before, { type: 'edit-body-marker', kind: sourceKind, noteId: sourceId, markerId: 'mark',
    destination: { blockId: destination.id, offset: 2, noteReferenceCount: 0, bodyMarkerCount: 0 } }, actor)
  reconcileDocumentRevisionsAfterEdit(before, plan.model, actor)
  const changes = documentRevisionState(plan.model).bodyMarkers
  assert.deepEqual(changes.map(change => [change.kind, change.noteKind, change.noteId]), [
    ['deletion', sourceKind, sourceId], ['insertion', targetKind, targetId],
  ])
  const target = plan.model[`${targetKind}s`][targetId].content.blocks[0]
  assert.equal(target.metadata.officeNoteBodyMarkers.kind, targetKind)
  assert.deepEqual(target.metadata.officeNoteBodyMarkers.markers[0].source, originalSource)
  assert.equal(plan.model.footnotes.n.referenceRunId, before.footnotes.n.referenceRunId)
  assert.equal(plan.model.endnotes.end.referenceRunId, before.endnotes.end.referenceRunId)
  const accepted = JSON.parse(JSON.stringify(plan.model))
  resolveDocumentRevisions(accepted, 'accept', { all: true }, actor)
  assert.equal(accepted[`${targetKind}s`][targetId].content.blocks[0].metadata.officeNoteBodyMarkers.markers.length, 1)
  const restored = JSON.parse(JSON.stringify(plan.model))
  resolveDocumentRevisions(restored, 'reject', { all: true }, actor)
  assert.deepEqual(restored[`${sourceKind}s`][sourceId].content.blocks[0].metadata.officeNoteBodyMarkers.markers,
    [{ id: 'mark', offset: 1, noteReferenceCount: 0, source: originalSource }])
  assert.deepEqual(restored[`${targetKind}s`][targetId].content.blocks[0].metadata.officeNoteBodyMarkers.markers, [])
})
