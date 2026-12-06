import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, runText } from '../src/features/document/model/document-model.ts'
import { documentRevisionState, reconcileDocumentRevisionsAfterEdit, setDocumentRevisionState } from '../src/features/document/model/document-revisions.ts'
import { documentNoteReferenceRecords } from '../src/features/document/notes/document-note-references.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { prepareDocumentNoteMutation } from '../src/features/document/notes/document-note-mutations.ts'
import { documentNoteMoveOrigin } from '../src/features/document/services/document-review-note-movements.ts'
import { createDocumentRevisionPreview, readDocumentReview, resolveDocumentRevisions } from '../src/features/document/services/document-review.ts'
import { applyDocumentBlockHostModel, documentModelForStoredBlockHost } from '../src/features/document/services/document-block-host.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { setNativeDocumentReviewProtection } from '../src/features/document/model/document-review-protection.ts'
import { replaceSelectionText } from '../src/features/document/services/document-text-replacement.ts'
import { permissionTargetsForChangedNoteRevisions } from '../src/features/document/permissions/document-note-permissions.ts'
import { nativeDocumentNoteMoveGroup, pairImportedDocumentNoteMoves } from '../src/parser/document-native-note-movements.ts'

// Deferred contracts: execute with the complete validation phase.
const actor = { documentId: 'note-movement', userId: 'author', author: 'Mira', date: '2026-12-06T04:00:00Z' }
const headerHost = { kind: 'story', sectionId: 'first', story: 'header' }
const at = (blockId, offset) => ({ anchor: { blockId, offset }, focus: { blockId, offset } })
const reference = (model, kind = 'footnote', id = 'n') => documentNoteReferenceRecords(model).find(entry => entry.kind === kind && entry.note.id === id)

function fixture(kind = 'footnote', customMark = '') {
  const model = createBlankDocument(); model.id = actor.documentId
  model.blocks = [{ ...createParagraph('abcdef'), id: 'source' }, { ...createParagraph('🙂target'), id: 'target' }]
  insertDocumentNote(model, at('source', 3), kind, { noteId: 'n', text: 'Owned note', customMark })
  const header = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [{ ...createParagraph('Header'), id: 'header' }] }).content
  model.sectionHeaderFooters = { first: { header: 'Header', storyContent: { header }, linkToPrevious: false } }
  setDocumentRevisionState(model, { version: 1, tracking: true, changes: [], unresolved: [] })
  return model
}

function move(before, destination, kind = 'footnote', context = actor) {
  const plan = prepareDocumentNoteMutation(before, { type: 'move', kind, noteId: 'n', destination }, context)
  reconcileDocumentRevisionsAfterEdit(before, plan.model, context)
  return plan.model
}

for (const [kind, customMark] of [['footnote', ''], ['endnote', '※']]) {
  test(kind + ' moves as one entity and rejects after source text edits without losing its note body', () => {
    const before = fixture(kind, customMark), originalReference = reference(before, kind)
    const after = move(before, { blockId: 'target', offset: 2 }, kind)
    const [change] = documentRevisionState(after).noteMoves
    assert.equal(documentRevisionState(after).changes.length, 0, 'generated reference text is not a text insertion/deletion')
    assert.equal(reference(after, kind).run.id, originalReference.run.id)
    assert.deepEqual(after[kind + 's'].n.content, before[kind + 's'].n.content)
    assert.equal(reference(after, kind).block.id, 'target')
    assert.equal(documentNoteMoveOrigin(after, change).startOffset, 3)
    const edited = cloneModel(after)
    replaceSelectionText(edited, at('source', 0), '🙂')
    reconcileDocumentRevisionsAfterEdit(after, edited, { ...actor, trackingOverride: false })
    assert.equal(documentRevisionState(edited).noteMoves[0].from.offset, 5)
    const snapshot = JSON.parse(JSON.stringify(edited))
    resolveDocumentRevisions(snapshot, 'reject', { id: change.id }, actor)
    assert.equal(reference(snapshot, kind).block.id, 'source')
    assert.equal(reference(snapshot, kind).offset, 5)
    assert.equal(runText(snapshot.blocks[1].runs), '🙂target')
    assert.equal(snapshot[kind + 's'].n.text, 'Owned note')
    const accepted = cloneModel(after)
    resolveDocumentRevisions(accepted, 'accept', { id: change.id }, actor)
    assert.equal(reference(accepted, kind).block.id, 'target')
    assert.deepEqual(documentRevisionState(accepted).noteMoves, [])
  })
}

test('cross-story movement keeps the actual destination for review and reopens to a rejectable source host', () => {
  const before = fixture(), plan = prepareDocumentNoteMutation(before, { type: 'move', kind: 'footnote', noteId: 'n',
    destination: { blockId: 'header', offset: 2, host: headerHost } }, actor)
  assert.deepEqual(plan.host, headerHost)
  assert.equal(plan.selection.anchor.blockId, 'header')
  const after = plan.model
  reconcileDocumentRevisionsAfterEdit(before, after, actor)
  const [change] = documentRevisionState(after).noteMoves
  const [item] = readDocumentReview(after, actor, true).items
  assert.deepEqual(item.host, headerHost)
  assert.equal(item.moveOriginHost, undefined)
  assert.equal(item.selection.anchor.blockId, 'header')
  assert.equal(item.moveOrigin.anchor.blockId, 'source')
  assert.deepEqual(reference(after).host, headerHost)
  const edited = cloneModel(after), scoped = documentModelForStoredBlockHost(edited, headerHost)
  replaceSelectionText(scoped, at('header', 0), 'Later ')
  applyDocumentBlockHostModel(edited, headerHost, scoped, { stored: true })
  reconcileDocumentRevisionsAfterEdit(after, edited, { ...actor, trackingOverride: false })
  const original = createDocumentRevisionPreview(edited, 'original')
  assert.equal(reference(original).block.id, 'source')
  assert.equal(runText(original.sectionHeaderFooters.first.storyContent.header.blocks[0].runs), 'Later Header')
  resolveDocumentRevisions(edited, 'reject', { id: change.id }, actor)
  assert.equal(reference(edited).block.id, 'source')
  assert.equal(runText(edited.sectionHeaderFooters.first.storyContent.header.blocks[0].runs), 'Later Header')
})

test('a second move from a header keeps the first original boundary and a foreign author cannot replace it', () => {
  const original = fixture(), first = move(original, { blockId: 'header', offset: 2, host: headerHost })
  const second = move(first, { blockId: 'target', offset: 2 })
  assert.equal(documentRevisionState(second).noteMoves.length, 1)
  assert.equal(documentRevisionState(second).noteMoves[0].id, documentRevisionState(first).noteMoves[0].id)
  assert.equal(documentRevisionState(second).noteMoves[0].from.blockId, 'source')
  assert.throws(() => move(first, { blockId: 'target', offset: 2 }, 'footnote', { ...actor, userId: 'other' }))
  resolveDocumentRevisions(second, 'reject', { all: true }, actor)
  assert.equal(reference(second).block.id, 'source')
  assert.equal(runText(second.blocks[1].runs), '🙂target')
  assert.equal(runText(second.sectionHeaderFooters.first.storyContent.header.blocks[0].runs), 'Header')
})

test('moving a note into its own body cannot create a recursive note graph or mutate the caller', () => {
  const before = fixture(), snapshot = cloneModel(before), blockId = before.footnotes.n.content.blocks[0].id
  assert.throws(() => prepareDocumentNoteMutation(before, { type: 'move', kind: 'footnote', noteId: 'n',
    destination: { blockId, offset: 0, host: { kind: 'note', noteKind: 'footnote', noteId: 'n' } } }, actor), /自身正文或后代/)
  assert.deepEqual(before, snapshot)
})

test('returning an owned pending move to its original reference boundary cancels the move instead of saving phantom ranges', () => {
  const original = fixture(), moved = move(original, { blockId: 'header', offset: 2, host: headerHost })
  const restored = move(moved, { blockId: 'source', offset: 3, noteReferenceCount: 0, bodyMarkerCount: 0 })
  assert.deepEqual(documentRevisionState(restored).noteMoves ?? [], [])
  assert.equal(reference(restored).block.id, 'source')
  assert.equal(reference(restored).offset, 3)
  assert.equal(runText(restored.sectionHeaderFooters.first.storyContent.header.blocks[0].runs), 'Header')
})

test('both move endpoints keep their scoped permissions through metadata-only acceptance', () => {
  const before = fixture(), after = move(before, { blockId: 'header', offset: 2, host: headerHost })
  const change = documentRevisionState(after).noteMoves[0]
  const accepted = cloneModel(after)
  resolveDocumentRevisions(accepted, 'accept', { id: change.id }, actor)
  const targets = permissionTargetsForChangedNoteRevisions(after, accepted)
  for (const id of ['source', 'header']) assert.ok(targets.some(target => target.scope === 'paragraph' && target.id === id))
  for (const id of ['source', 'header']) {
    const protectedModel = cloneModel(after)
    protectedModel.permissionRules = [{ id: 'endpoint', scope: 'paragraph', targetId: id, action: 'edit', effect: 'deny', userIds: ['author'] }]
    const snapshot = cloneModel(protectedModel)
    for (const decision of ['accept', 'reject']) assert.throws(() => resolveDocumentRevisions(protectedModel, decision, { id: change.id }, actor))
    assert.deepEqual(protectedModel, snapshot)
  }
})

test('tracked-only protection authorizes the real cross-story note planner but rejects unrelated writes', () => {
  const before = fixture()
  setNativeDocumentReviewProtection(before, { edit: 'trackedChanges', enforcement: '1' })
  const request = { type: 'move', kind: 'footnote', noteId: 'n', destination: { blockId: 'header', offset: 2, host: headerHost } }
  const accepted = prepareDocumentNoteMutation(before, request, actor).model
  reconcileDocumentRevisionsAfterEdit(before, accepted, actor)
  assert.equal(documentRevisionState(accepted).noteMoves.length, 1)
  const tampered = prepareDocumentNoteMutation(before, request, actor).model
  tampered.name = 'Unsealed unrelated edit'
  assert.throws(() => reconcileDocumentRevisionsAfterEdit(before, tampered, actor))
})

test('native names pair pure note references across parts while ambiguous names remain unresolved', () => {
  const model = fixture(), old = reference(model)
  model.footnotes['7'] = { ...model.footnotes.n, id: '7', metadata: { officeNoteSource: { version: 1, nativeId: 7 } } }
  delete model.footnotes.n
  old.run.metadata.note.noteId = '7'
  const originalRun = cloneModel(old.run)
  const after = prepareDocumentNoteMutation(model, { type: 'move', kind: 'footnote', noteId: '7',
    destination: { blockId: 'header', offset: 2, host: headerHost } }, actor).model
  reconcileDocumentRevisionsAfterEdit(model, after, actor)
  // The direct native pairing draft uses parser-native IDs instead of the UI note alias.
  const live = reference(after, 'footnote', '7')
  const fromGroup = nativeDocumentNoteMoveGroup({ kind: 'move_from', moveName: 'pair', sourceRefs: [{ partName: 'word/document.xml', story: 'body' }] })
  const toGroup = nativeDocumentNoteMoveGroup({ kind: 'move_to', moveName: 'pair', sourceRefs: [{ partName: 'word/header1.xml', story: 'header' }] })
  assert.equal(fromGroup, toGroup)
  const from = { group: fromGroup, id: 'from', native: {}, author: 'Mira', side: 'from',
    note: { noteKind: 'footnote', noteId: '7', reference: originalRun }, origin: { blockId: 'source', offset: 3, noteReferenceCount: 0, bodyMarkerCount: 0 } }
  const to = { group: toGroup, id: 'to', native: {}, author: 'Mira', side: 'to', reference: live, customMark: undefined }
  const paired = pairImportedDocumentNoteMoves(after, [from, to], new Map([[fromGroup, 2]]), new Set())
  assert.equal(paired.movements.length, 1)
  assert.equal(paired.movements[0].from.blockId, 'source')
  assert.equal(paired.movements[0].blockId, 'header')
  const ambiguous = pairImportedDocumentNoteMoves(after, [from, to], new Map([[fromGroup, 4]]), new Set())
  assert.equal(ambiguous.movements.length, 0)
  assert.equal(ambiguous.unsupported.length, 2)
})
