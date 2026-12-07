import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, runText } from '../src/features/document/model/document-model.ts'
import { documentPendingRevisionCount, documentRevisionState, reconcileDocumentRevisionsAfterEdit, setDocumentRevisionState } from '../src/features/document/model/document-revisions.ts'
import { documentNoteRevisionArchivedBlock, documentNoteRevisionArchiveOwners } from '../src/features/document/model/document-note-revision-archives.ts'
import { insertDocumentNote } from '../src/features/document/notes/document-note-editing.ts'
import { documentNoteReferenceRecords } from '../src/features/document/notes/document-note-references.ts'
import { prepareDocumentNoteMutation } from '../src/features/document/notes/document-note-mutations.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { applyDocumentBlockHostModel, documentModelForStoredBlockHost } from '../src/features/document/services/document-block-host.ts'
import { replaceSelectionText } from '../src/features/document/services/document-text-replacement.ts'
import { createDocumentRevisionPreview, readDocumentReview, resolveDocumentRevisions } from '../src/features/document/services/document-review.ts'
import { applyImportedDocumentRevisions } from '../src/parser/document-native-revisions.ts'
import { nativeDocumentReviewProtection, setNativeDocumentReviewProtection } from '../src/features/document/model/document-review-protection.ts'

// Deferred: real model, review, source ownership and native file checks run in
// unified validation. ONLYOFFICE core Annotations.cpp retains nested move/del.
const actor = { documentId: 'archived-note-movement', userId: 'author', author: 'Mira', date: '2026-12-06T10:00:00Z' }
const ownerHost = { kind: 'note', noteKind: 'footnote', noteId: 'owner' }
const headerHost = { kind: 'story', sectionId: 'first', story: 'header' }
const at = (blockId, offset) => ({ anchor: { blockId, offset }, focus: { blockId, offset } })
const references = model => documentNoteReferenceRecords(model)
const movedReference = (model, kind) => references(model).find(entry => entry.kind === kind && entry.note.id === 'moved')

function request(before, action, trackingOverride = true) {
  const plan = prepareDocumentNoteMutation(before, action, { ...actor, trackingOverride })
  reconcileDocumentRevisionsAfterEdit(before, plan.model, { ...actor, trackingOverride })
  return plan.model
}

function fixture(kind = 'footnote', mark = '') {
  let model = createBlankDocument(); model.id = actor.documentId
  model.blocks = [{ ...createParagraph('Body tail'), id: 'body' }]
  insertDocumentNote(model, at('body', 4), 'footnote', { noteId: 'owner', text: 'abcd', customMark: 'A' })
  insertDocumentNote(model, at('body', 9), kind, { noteId: 'moved', text: 'Moved body', customMark: mark })
  const sourceId = model.footnotes.owner.content.blocks[0].id
  model = request(model, { type: 'move', kind, noteId: 'moved', destination: { blockId: sourceId, offset: 2, host: ownerHost } }, false)
  const original = cloneModel(model)
  model.sectionHeaderFooters = { first: { header: 'Header', linkToPrevious: false, storyContent: {
    header: projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [{ ...createParagraph('Header'), id: 'header' }] }).content,
  } } }
  setDocumentRevisionState(model, { version: 1, tracking: true, changes: [], unresolved: [] })
  model = request(model, { type: 'move', kind, noteId: 'moved', destination: { blockId: 'header', offset: 3, host: headerHost } })
  const moveId = documentRevisionState(model).noteMoves[0].id
  model = request(model, { type: 'delete', kind: 'footnote', noteId: 'owner' })
  return { model, original, sourceId, moveId, deletionId: documentRevisionState(model).noteDeletions[0].id }
}

function typeWithoutTracking(before, host, blockId, offset, text) {
  const after = cloneModel(before), scoped = host ? documentModelForStoredBlockHost(after, host) : after
  replaceSelectionText(scoped, at(blockId, offset), text)
  if (host) applyDocumentBlockHostModel(after, host, scoped, { stored: true })
  reconcileDocumentRevisionsAfterEdit(before, after, { ...actor, trackingOverride: false })
  return after
}

for (const [kind, mark] of [['footnote', ''], ['endnote', '※']]) {
  test(`${kind} keeps its source-only archive and rejects a single move inside the pending deletion`, () => {
    const { model: initial, original, sourceId, moveId, deletionId } = fixture(kind, mark)
    let model = JSON.parse(JSON.stringify(initial))
    assert.equal(documentRevisionState(model).noteMoves[0].id, moveId)
    assert.equal(documentNoteRevisionArchivedBlock(model, sourceId).root.id, deletionId)
    assert.equal(documentRevisionState(model).noteDeletions[0].archive.revisions.noteMoves?.length ?? 0, 0)
    const info = readDocumentReview(model, actor, true).items.find(item => item.id === moveId)
    assert.equal(info.selection.anchor.blockId, 'header')
    assert.equal(info.moveOrigin.anchor.blockId, 'body')
    assert.equal(info.moveOriginHost, undefined)
    model = typeWithoutTracking(model, headerHost, 'header', 0, 'Later ')
    model = typeWithoutTracking(model, undefined, 'body', 0, '🙂')
    const bodyText = runText(model.blocks[0].runs)
    const result = resolveDocumentRevisions(model, 'reject', { id: moveId }, actor)
    assert.deepEqual(result.resolved, [moveId])
    assert.equal(movedReference(model, kind), undefined, 'the rejected destination now belongs to the still-deleted source')
    assert.equal(model[kind + 's'].moved, undefined)
    const deletion = documentRevisionState(model).noteDeletions[0]
    assert.equal(deletion.id, deletionId, 'rearchiving retains the original deletion identity')
    assert.equal(deletion.author, 'Mira')
    assert.deepEqual(deletion.archive.notes.map(entry => entry.note.id).sort(), ['moved', 'owner'])
    assert.equal(runText(model.blocks[0].runs), bodyText)
    assert.equal(runText(model.sectionHeaderFooters.first.storyContent.header.blocks[0].runs), 'Later Header')
    resolveDocumentRevisions(model, 'reject', { id: deletionId }, actor)
    assert.equal(movedReference(model, kind).block.id, sourceId)
    assert.equal(movedReference(model, kind).offset, 2)
    assert.equal(model[kind + 's'].moved.text, original[kind + 's'].moved.text)
    assert.equal(documentRevisionState(model).noteMoves?.length ?? 0, 0)
  })

  test(`${kind} preserves a reviewable target after the source deletion is accepted`, () => {
    const { model, moveId, deletionId } = fixture(kind, mark)
    resolveDocumentRevisions(model, 'accept', { id: deletionId }, actor)
    assert.equal(model.footnotes.owner, undefined)
    assert.equal(documentRevisionState(model).noteMoves?.length ?? 0, 0)
    const insertion = documentRevisionState(model).notes.find(entry => entry.id === moveId)
    assert.equal(insertion.noteId, 'moved')
    assert.equal(insertion.blockId, 'header')
    assert.equal(readDocumentReview(model, actor, true).items.find(item => item.id === moveId).scope, 'note')
    resolveDocumentRevisions(model, 'reject', { id: moveId }, actor)
    assert.equal(model[kind + 's'].moved, undefined)
    assert.equal(runText(model.sectionHeaderFooters.first.storyContent.header.blocks[0].runs), 'Header')
  })

  for (const decision of ['accept', 'reject']) test(`${kind} ${decision}s all archive-dependent movements in topology order`, () => {
    const { model, sourceId, moveId, deletionId } = fixture(kind, mark)
    const result = resolveDocumentRevisions(model, decision, { all: true }, actor)
    assert.ok(result.resolved.includes(moveId))
    assert.ok(result.resolved.includes(deletionId))
    assert.equal(documentRevisionState(model).noteMoves?.length ?? 0, 0)
    assert.equal(documentRevisionState(model).noteDeletions?.length ?? 0, 0)
    assert.equal(documentRevisionState(model).notes?.length ?? 0, 0)
    assert.equal(movedReference(model, kind).block.id, decision === 'accept' ? 'header' : sourceId)
    assert.equal(model.footnotes.owner !== undefined, decision === 'reject')
  })

  test(`${kind} retains a deleted moved entity and rebases its external origin before restoring it`, () => {
    let { model, sourceId, moveId, deletionId } = fixture(kind, mark)
    resolveDocumentRevisions(model, 'reject', { id: deletionId }, actor)
    model = request(model, { type: 'delete', kind, noteId: 'moved' })
    const targetDeletionId = documentRevisionState(model).noteDeletions[0].id
    assert.equal(documentRevisionState(model).noteMoves?.length ?? 0, 0)
    assert.equal(documentRevisionState(model).noteDeletions[0].archive.revisions.noteMoves[0].id, moveId)
    model = typeWithoutTracking(model, ownerHost, sourceId, 0, '🙂')
    const saved = documentRevisionState(model).noteDeletions[0].archive.revisions.noteMoves[0]
    assert.equal(saved.from.offset, 4)
    resolveDocumentRevisions(model, 'reject', { id: targetDeletionId }, actor)
    assert.equal(documentRevisionState(model).noteMoves[0].from.offset, 4)
    resolveDocumentRevisions(model, 'reject', { id: moveId }, actor)
    assert.equal(movedReference(model, kind).offset, 4)
    assert.equal(runText(model.sectionHeaderFooters.first.storyContent.header.blocks[0].runs), 'Header')
  })

  test(`${kind} rejects all when both source and moved target have separate deletion archives`, () => {
    let { model, sourceId, moveId } = fixture(kind, mark)
    model = request(model, { type: 'delete', kind, noteId: 'moved' })
    assert.equal(documentRevisionState(model).noteDeletions.length, 2)
    assert.equal(documentRevisionState(model).noteMoves?.length ?? 0, 0)
    const result = resolveDocumentRevisions(model, 'reject', { all: true }, actor)
    assert.ok(result.resolved.includes(moveId), 'newly exposed retained moves are resolved in the same transaction')
    assert.equal(movedReference(model, kind).block.id, sourceId)
    assert.equal(documentRevisionState(model).noteMoves?.length ?? 0, 0)
    assert.equal(documentRevisionState(model).noteDeletions?.length ?? 0, 0)
  })

  for (const decision of ['accept', 'reject']) test(`${kind} ${decision}s a target-archived movement directly and preserves later endpoint edits`, () => {
    let { model, sourceId, moveId, deletionId } = fixture(kind, mark)
    resolveDocumentRevisions(model, 'reject', { id: deletionId }, actor)
    model = request(model, { type: 'delete', kind, noteId: 'moved' })
    const targetDeletionId = documentRevisionState(model).noteDeletions[0].id
    model = typeWithoutTracking(model, ownerHost, sourceId, 0, '🙂')
    model = typeWithoutTracking(model, headerHost, 'header', 0, 'Later ')
    const item = readDocumentReview(model, actor, true).items.find(item => item.id === moveId)
    assert.equal(item.scope, 'noteMove')
    assert.equal(item.text, 'Moved body')
    assert.equal(item.selection.anchor.blockId, 'header')
    assert.equal(item.selection.anchor.offset, 9)
    assert.equal(item.moveOrigin.anchor.blockId, sourceId)
    assert.equal(item.moveOrigin.anchor.offset, 4)
    assert.equal(documentPendingRevisionCount(documentRevisionState(model)), 2)
    assert.deepEqual(resolveDocumentRevisions(model, decision, { id: moveId }, actor).resolved, [moveId])
    const deletion = documentRevisionState(model).noteDeletions[0]
    assert.equal(deletion.id, targetDeletionId)
    assert.equal(deletion.author, 'Mira')
    assert.equal(deletion.archive.revisions.noteMoves?.length ?? 0, 0)
    assert.equal(movedReference(model, kind), undefined)
    assert.equal(readDocumentReview(model, actor, true).items.some(item => item.id === moveId), false)
    resolveDocumentRevisions(model, 'reject', { id: targetDeletionId }, actor)
    assert.equal(movedReference(model, kind).block.id, decision === 'accept' ? 'header' : sourceId)
    assert.equal(movedReference(model, kind).offset, decision === 'accept' ? 9 : 4)
    assert.equal(model[kind + 's'].moved.text, 'Moved body')
    assert.equal(runText(model.sectionHeaderFooters.first.storyContent.header.blocks[0].runs), decision === 'accept'
      ? `Later Hea${mark}der` : 'Later Header')
  })

  test(`${kind} directly rejects a doubly archived move and reseals its target before the newly owning source`, () => {
    let { model, sourceId, moveId, deletionId } = fixture(kind, mark)
    model = request(model, { type: 'delete', kind, noteId: 'moved' })
    const targetDeletionId = documentRevisionState(model).noteDeletions.find(change => change.noteId === 'moved').id
    const item = readDocumentReview(model, actor, true).items.find(item => item.id === moveId)
    assert.equal(item.moveOrigin.anchor.blockId, 'body')
    assert.equal(item.selection.anchor.blockId, 'header')
    assert.deepEqual(resolveDocumentRevisions(model, 'reject', { id: moveId }, actor).resolved, [moveId])
    const owners = documentNoteRevisionArchiveOwners(documentRevisionState(model).noteDeletions)
    assert.equal(owners.find(owner => owner.deletion.id === targetDeletionId).root.id, deletionId)
    assert.equal(owners.some(owner => owner.deletion.archive.revisions.noteMoves?.length), false)
    resolveDocumentRevisions(model, 'reject', { all: true }, actor)
    assert.equal(movedReference(model, kind).block.id, sourceId)
    assert.equal(model.footnotes.owner !== undefined, true)
    assert.equal(documentPendingRevisionCount(documentRevisionState(model)), 0)
  })

  test(`${kind} accepts all retained target movements and reports their actual review identities`, () => {
    let { model, moveId, deletionId } = fixture(kind, mark)
    model = request(model, { type: 'delete', kind, noteId: 'moved' })
    const result = resolveDocumentRevisions(model, 'accept', { all: true }, actor)
    assert.ok(result.resolved.includes(moveId))
    assert.ok(result.resolved.includes(deletionId))
    assert.equal(documentPendingRevisionCount(documentRevisionState(model)), 0)
    assert.equal(model[kind + 's'].moved, undefined)
    assert.equal(model.footnotes.owner, undefined)
  })

  for (const decision of ['accept', 'reject']) test(`${kind} ${decision}s the retained insertion after accepting its archived move source`, () => {
    let { model, moveId, deletionId } = fixture(kind, mark)
    model = request(model, { type: 'delete', kind, noteId: 'moved' })
    const targetDeletionId = documentRevisionState(model).noteDeletions.find(change => change.noteId === 'moved').id
    resolveDocumentRevisions(model, 'accept', { id: deletionId }, actor)
    const item = readDocumentReview(model, actor, true).items.find(item => item.id === moveId)
    assert.equal(item.scope, 'note')
    assert.equal(item.selection.anchor.blockId, 'header')
    assert.equal(documentRevisionState(model).noteDeletions[0].archive.revisions.notes[0].id, moveId)
    assert.deepEqual(resolveDocumentRevisions(model, decision, { id: moveId }, actor).resolved, [moveId])
    assert.equal(documentRevisionState(model).notes?.length ?? 0, 0)
    if (decision === 'accept') {
      assert.equal(documentRevisionState(model).noteDeletions[0].id, targetDeletionId)
      assert.equal(documentRevisionState(model).noteDeletions[0].archive.revisions.notes?.length ?? 0, 0)
      resolveDocumentRevisions(model, 'reject', { id: targetDeletionId }, actor)
      assert.equal(movedReference(model, kind).block.id, 'header')
    } else {
      assert.equal(documentRevisionState(model).noteDeletions?.length ?? 0, 0)
      assert.equal(model[kind + 's'].moved, undefined)
    }
  })

  test(`${kind} checks an archived movement's original paragraph before restoring any deletion chain`, () => {
    let { model, sourceId, moveId, deletionId } = fixture(kind, mark)
    resolveDocumentRevisions(model, 'reject', { id: deletionId }, actor)
    model = request(model, { type: 'delete', kind, noteId: 'moved' })
    model.permissionRules = [{ id: 'source-edit', scope: 'paragraph', targetId: sourceId, action: 'edit', effect: 'deny', userIds: ['author'] }]
    const snapshot = structuredClone(model)
    assert.equal(readDocumentReview(model, actor, true).items.find(item => item.id === moveId).editable, false)
    assert.throws(() => resolveDocumentRevisions(model, 'reject', { id: moveId }, actor))
    assert.deepEqual(model, snapshot)
    model.permissionRules[0].action = 'view'
    assert.equal(readDocumentReview(model, actor, true).items.some(item => item.id === moveId), false)
  })
}

function insertedDestinationFixture(kind, mark) {
  let model = createBlankDocument(); model.id = actor.documentId
  model.blocks = [{ ...createParagraph('Body tail'), id: 'body' }]
  insertDocumentNote(model, at('body', 4), kind, { noteId: 'moved', text: 'Existing body', customMark: mark })
  const original = cloneModel(model)
  setDocumentRevisionState(model, { version: 1, tracking: true, changes: [], unresolved: [] })
  model = request(model, { type: 'insert', kind: 'footnote', selection: at('body', 0), options: { noteId: 'owner', text: 'abcd', customMark: 'A' } })
  const insertionId = documentRevisionState(model).notes[0].id, targetId = model.footnotes.owner.content.blocks[0].id
  model = request(model, { type: 'move', kind, noteId: 'moved', destination: { blockId: targetId, offset: 2, host: ownerHost } })
  return { model, original, insertionId, moveId: documentRevisionState(model).noteMoves[0].id }
}

for (const [kind, mark] of [['footnote', ''], ['endnote', '※']]) {
  test(`${kind} rejects an inserted destination without deleting the existing note moved into it`, () => {
    let { model, original, insertionId, moveId } = insertedDestinationFixture(kind, mark)
    model = typeWithoutTracking(model, undefined, 'body', 0, '🙂')
    resolveDocumentRevisions(model, 'reject', { id: insertionId }, actor)
    assert.equal(model.footnotes.owner, undefined)
    assert.equal(movedReference(model, kind).block.id, 'body')
    assert.equal(movedReference(model, kind).offset, 6)
    assert.equal(model[kind + 's'].moved.text, 'Existing body')
    assert.equal(runText(model.blocks[0].runs), '🙂' + runText(original.blocks[0].runs))
    assert.equal(readDocumentReview(model, actor, true).items.some(item => item.id === moveId), false)
    assert.equal(documentPendingRevisionCount(documentRevisionState(model)), 0)
  })

  test(`${kind} keeps a later deletion after its inserted destination is rejected`, () => {
    let { model, original, insertionId } = insertedDestinationFixture(kind, mark)
    model = request(model, { type: 'delete', kind, noteId: 'moved' })
    const deletionId = documentRevisionState(model).noteDeletions[0].id
    resolveDocumentRevisions(model, 'reject', { id: insertionId }, actor)
    assert.equal(model.footnotes.owner, undefined)
    assert.equal(model[kind + 's'].moved, undefined)
    assert.equal(documentRevisionState(model).noteDeletions[0].id, deletionId)
    assert.equal(documentRevisionState(model).noteDeletions[0].anchor.blockId, 'body')
    resolveDocumentRevisions(model, 'reject', { id: deletionId }, actor)
    assert.equal(movedReference(model, kind).block.id, 'body')
    assert.equal(movedReference(model, kind).offset, 4)
    assert.equal(runText(model.blocks[0].runs), runText(original.blocks[0].runs))
  })

  test(`${kind} cannot reject an inserted destination through a protected external move source`, () => {
    const { model, insertionId } = insertedDestinationFixture(kind, mark)
    model.permissionRules = [{ id: 'source-edit', scope: 'paragraph', targetId: 'body', action: 'edit', effect: 'deny', userIds: ['author'] }]
    const snapshot = structuredClone(model)
    assert.throws(() => resolveDocumentRevisions(model, 'reject', { id: insertionId }, actor))
    assert.deepEqual(model, snapshot)
  })

  test(`${kind} deletes an unaccepted destination through the same complete cancellation transaction`, () => {
    const { model, original } = insertedDestinationFixture(kind, mark)
    const deleted = request(model, { type: 'delete', kind: 'footnote', noteId: 'owner' })
    assert.equal(deleted.footnotes.owner, undefined)
    assert.equal(movedReference(deleted, kind).block.id, 'body')
    assert.equal(movedReference(deleted, kind).offset, 4)
    assert.equal(runText(deleted.blocks[0].runs), runText(original.blocks[0].runs))
    assert.equal(documentPendingRevisionCount(documentRevisionState(deleted)), 0)
  })

  test(`${kind} deletes an unaccepted destination while retaining an existing note's later deletion`, () => {
    let { model } = insertedDestinationFixture(kind, mark)
    model = request(model, { type: 'delete', kind, noteId: 'moved' })
    const deletionId = documentRevisionState(model).noteDeletions[0].id
    model = request(model, { type: 'delete', kind: 'footnote', noteId: 'owner' })
    assert.equal(model.footnotes.owner, undefined)
    assert.equal(documentRevisionState(model).noteDeletions[0].id, deletionId)
    assert.equal(documentRevisionState(model).noteDeletions[0].anchor.blockId, 'body')
    resolveDocumentRevisions(model, 'reject', { id: deletionId }, actor)
    assert.equal(movedReference(model, kind).offset, 4)
  })

  test(`${kind} cancels its own inserted destination under tracked-only protection and retains the exact native settings`, () => {
    const { model } = insertedDestinationFixture(kind, mark)
    const settings = { edit: 'trackedChanges', enforcement: '1', salt: 'native-salt', hash: 'native-hash' }
    setNativeDocumentReviewProtection(model, settings)
    const deleted = request(model, { type: 'delete', kind: 'footnote', noteId: 'owner' }, false)
    assert.deepEqual(nativeDocumentReviewProtection(deleted), settings)
    assert.equal(movedReference(deleted, kind).offset, 4)
    assert.equal(deleted.footnotes.owner, undefined)
    assert.equal(documentPendingRevisionCount(documentRevisionState(deleted)), 0)
    assert.equal(readDocumentReview(deleted, actor, true).tracking, true)
  })

  test(`${kind} rechecks cancellation identity and rejects a changed prepared candidate`, () => {
    const { model } = insertedDestinationFixture(kind, mark)
    const action = { type: 'delete', kind: 'footnote', noteId: 'owner' }
    const plan = prepareDocumentNoteMutation(model, action, actor)
    assert.throws(() => reconcileDocumentRevisionsAfterEdit(model, plan.model, { ...actor, userId: 'other' }))
    const changed = prepareDocumentNoteMutation(model, action, actor)
    changed.model.blocks[0].runs[0].text += 'unrelated'
    assert.throws(() => reconcileDocumentRevisionsAfterEdit(model, changed.model, actor))
    const protectedModel = cloneModel(model)
    setNativeDocumentReviewProtection(protectedModel, { edit: 'trackedChanges', enforcement: '1' })
    assert.throws(() => prepareDocumentNoteMutation(protectedModel, action, { ...actor, userId: 'other' }))
  })
}

test('rejecting an inserted source preserves its external moved child as a pending insertion with the same identity', () => {
  const { model, moveId, deletionId } = fixture('endnote', '※')
  resolveDocumentRevisions(model, 'reject', { id: deletionId }, actor)
  const root = references(model).find(entry => entry.kind === 'footnote' && entry.note.id === 'owner')
  setDocumentRevisionState(model, { ...documentRevisionState(model), notes: [{ id: 'inserted-owner', kind: 'insertion', noteKind: 'footnote',
    noteId: 'owner', blockId: root.block.id, referenceRunId: root.run.id, author: 'Mira', authorId: 'author', date: actor.date }] })
  resolveDocumentRevisions(model, 'reject', { id: 'inserted-owner' }, actor)
  assert.equal(model.footnotes.owner, undefined)
  assert.equal(movedReference(model, 'endnote').block.id, 'header')
  assert.equal(documentRevisionState(model).notes[0].id, moveId)
  assert.equal(documentRevisionState(model).notes[0].author, 'Mira')
  assert.equal(readDocumentReview(model, actor, true).items.find(item => item.id === moveId).scope, 'note')
  resolveDocumentRevisions(model, 'reject', { id: moveId }, actor)
  assert.equal(model.endnotes.moved, undefined)
})

test('original preview follows the same source archive restoration and does not modify the document', () => {
  const { model, sourceId } = fixture('endnote', '※'), before = structuredClone(model)
  const preview = createDocumentRevisionPreview(model, 'original')
  assert.equal(movedReference(preview, 'endnote').block.id, sourceId)
  assert.equal(runText(preview.sectionHeaderFooters.first.storyContent.header.blocks[0].runs), 'Header')
  assert.deepEqual(model, before)
})

function nativeRetainedFixture(kind) {
  const model = createBlankDocument(); model.id = actor.documentId
  const paragraph = (id, text) => {
    const block = { ...createParagraph(text), id }
    block.metadata.source = { details: { inlines: [{ type: 'text', text }] } }
    block.runs[0].metadata = { officeParsedRunSource: { version: 1, index: 0 } }
    return block
  }
  model.blocks = [paragraph('native-body', 'abcdef')]
  model.sectionHeaderFooters = { first: { header: 'Header', linkToPrevious: false,
    storyContent: { header: { runs: [], paragraphs: [], blocks: [paragraph('native-header', 'Header')] } } } }
  model.endnotes = { '42': { id: '42', text: 'Native note', referenceBlockId: '', referenceRunId: '',
    content: { runs: [], paragraphs: [], blocks: [createParagraph('Native note')] },
    metadata: { officeNoteSource: { version: 1, nativeId: 42, noteType: 'normal' } } } }
  const note = { type: 'text', text: '※', noteReference: { kind: 'endnote', id: 42, customMark: '※', customMarkFollows: true,
    sourceXml: '<w:endnoteReference w:id="42" w:customMarkFollows="1"/>' } }
  const ref = (nodeId, story, offset) => [{ nodeId, story, partName: story === 'body' ? 'word/document.xml' : 'word/header1.xml',
    start: offset, end: offset, offsetEncoding: 'utf-16' }]
  const boundary = (id, offset, extra) => ({ id, startOffset: offset, endOffset: offset, startNoteReferenceCount: 0, endNoteReferenceCount: 0,
    startBodyMarkerCount: 0, endBodyMarkerCount: 0, bodyMarkerTotal: 0, ...extra })
  const deletion = { id: 'native-deletion', sourceId: '10', kind: 'deletion', scope: 'text', author: 'Reviewer', text: '※',
    sourceRefs: ref('native-header', 'header', 2) }
  const target = { id: 'native-target', sourceId: '20', kind, scope: 'text', author: 'Mira', text: '※',
    sourceRefs: ref('native-header', 'header', 2), ...(kind === 'move_to' ? { moveName: 'native-pair' } : {}) }
  const revisions = kind === 'move_to' ? [{ id: 'native-origin', sourceId: '30', kind: 'move_from', scope: 'text', author: 'Mira', text: '※',
    moveName: 'native-pair', sourceRefs: ref('native-body', 'body', 3) }, deletion, target] : [deletion, target]
  const boundaries = [boundary('native-deletion', 2, { deletedNoteReference: note }),
    boundary('native-target', 2, { parentDeletionSourceId: '10', retainedNoteReference: note,
      ...(kind === 'move_to' ? { moveName: 'native-pair', movedNoteReference: note } : {}) })]
  if (kind === 'move_to') boundaries.unshift(boundary('native-origin', 3, { moveName: 'native-pair', movedNoteReference: note }))
  const normalizeRun = (value, id) => ({ ...createParagraph(value.text).runs[0], id, metadata: { noteReference: value.noteReference } })
  return { model, input: { version: 1, tracking: false, revisions, boundaries }, normalizeRun }
}

test('native nested moveTo is restored from its explicit deletion owner and then rejected at the real source', () => {
  const { model, input, normalizeRun } = nativeRetainedFixture('move_to')
  applyImportedDocumentRevisions(model, input, normalizeRun)
  const state = documentRevisionState(model)
  assert.equal(state.unresolved.length, 0)
  assert.equal(state.noteDeletions[0].archive.revisions.noteMoves[0].id, 'native-origin')
  assert.equal(model.endnotes['42'], undefined)
  const result = resolveDocumentRevisions(model, 'reject', { all: true }, actor)
  assert.ok(result.resolved.includes('native-origin'))
  assert.equal(runText(model.blocks[0].runs), 'abc※def')
  assert.equal(runText(model.sectionHeaderFooters.first.storyContent.header.blocks[0].runs), 'Header')
})

test('native nested insertion remains pending after its deletion is individually rejected', () => {
  const { model, input, normalizeRun } = nativeRetainedFixture('insertion')
  applyImportedDocumentRevisions(model, input, normalizeRun)
  assert.equal(documentRevisionState(model).unresolved.length, 0)
  resolveDocumentRevisions(model, 'reject', { id: 'native-deletion' }, actor)
  assert.equal(documentRevisionState(model).notes[0].id, 'native-target')
  assert.equal(runText(model.sectionHeaderFooters.first.storyContent.header.blocks[0].runs), 'He※ader')
  resolveDocumentRevisions(model, 'reject', { id: 'native-target' }, actor)
  assert.equal(model.endnotes['42'], undefined)
  assert.equal(runText(model.sectionHeaderFooters.first.storyContent.header.blocks[0].runs), 'Header')
})

for (const decision of ['accept', 'reject']) test(`native nested insertion can be ${decision}ed directly through its pending outer deletion`, () => {
  const { model, input, normalizeRun } = nativeRetainedFixture('insertion')
  applyImportedDocumentRevisions(model, input, normalizeRun)
  const item = readDocumentReview(model, actor, true).items.find(item => item.id === 'native-target')
  assert.equal(item.scope, 'note')
  assert.equal(item.selection.anchor.blockId, 'native-header')
  assert.deepEqual(resolveDocumentRevisions(model, decision, { id: 'native-target' }, actor).resolved, ['native-target'])
  if (decision === 'accept') {
    assert.equal(documentRevisionState(model).noteDeletions[0].id, 'native-deletion')
    resolveDocumentRevisions(model, 'reject', { id: 'native-deletion' }, actor)
    assert.equal(model.endnotes['42'].text, 'Native note')
    assert.equal(runText(model.sectionHeaderFooters.first.storyContent.header.blocks[0].runs), 'He※ader')
  } else {
    assert.equal(documentPendingRevisionCount(documentRevisionState(model)), 0)
    assert.equal(model.endnotes['42'], undefined)
  }
})

test('a single retained text decision reseals its deleted note without losing the note insertion that remains pending', () => {
  const { model, input, normalizeRun } = nativeRetainedFixture('insertion')
  applyImportedDocumentRevisions(model, input, normalizeRun)
  const state = documentRevisionState(model), deletion = state.noteDeletions[0], blockId = deletion.archive.notes[0].note.content.blocks[0].id
  deletion.archive.revisions.changes.push({ id: 'retained-text', kind: 'insertion', blockId, author: 'Mira', startOffset: 0, endOffset: 6 })
  setDocumentRevisionState(model, state)
  assert.deepEqual(resolveDocumentRevisions(model, 'accept', { id: 'retained-text' }, actor).resolved, ['retained-text'])
  assert.equal(documentRevisionState(model).noteDeletions[0].id, 'native-deletion')
  assert.equal(documentRevisionState(model).noteDeletions[0].archive.revisions.notes[0].id, 'native-target')
  assert.equal(documentRevisionState(model).noteDeletions[0].archive.revisions.changes.length, 0)
  resolveDocumentRevisions(model, 'reject', { id: 'native-target' }, actor)
  assert.equal(documentPendingRevisionCount(documentRevisionState(model)), 0)
})
