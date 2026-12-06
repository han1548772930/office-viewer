import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, createRun } from '../src/features/document/model/document-model.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { documentRevisionState, documentRevisionTargets, setDocumentRevisionState } from '../src/features/document/model/document-revisions.ts'
import { resolveDocumentRevisions, readDocumentReview, createDocumentRevisionPreview } from '../src/features/document/services/document-review.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'

// Unrun ownership/command drafts. Independent Word roundtrip remains deferred.
const actor = { documentId: 'paragraph-owners', userId: 'reviewer' }
const paragraph = (id, text) => ({ ...createParagraph(text), id })
function fixture(story = false) {
  const model = createBlankDocument(); model.id = actor.documentId
  const owned = [paragraph('inserted', 'AxByC'), paragraph('tail', 'Tail')]
  model.blocks = [paragraph('intro', 'Intro'), ...(!story ? owned : [])]
  if (story) model.sectionHeaderFooters = { first: { header: 'AxByC\nTail', linkToPrevious: false,
    storyContent: { header: projectDocumentStoryBlocks({ blocks: owned, runs: [], paragraphs: [] }, 'display').content } } }
  setDocumentRevisionState(model, { version: 1, tracking: true, unresolved: [],
    paragraphs: [{ id: 'whole', kind: 'insertion', blockId: 'inserted', author: 'First author', authorId: 'first' },
      { id: 'before-whole', kind: 'deletion', block: paragraph('removed-source', 'Deleted source'), beforeBlockId: 'inserted', author: 'Previous author' }],
    changes: [{ id: 'inner-add', kind: 'insertion', blockId: 'inserted', startOffset: 1, endOffset: 2, author: 'Second author', authorId: 'second' },
      { id: 'inner-delete', kind: 'deletion', blockId: 'inserted', startOffset: 3, endOffset: 3, author: 'Third author', runs: [createRun('Old', { bold: true })] },
      { id: 'outside-add', kind: 'insertion', blockId: 'tail', startOffset: 0, endOffset: 1, author: 'Fourth author' }] })
  return model
}

for (const story of [false, true]) test(`rejecting a whole inserted paragraph removes owned inline revisions and reanchors a preceding deletion (story=${story})`, () => {
  const model = fixture(story), before = cloneModel(model)
  const result = resolveDocumentRevisions(model, 'reject', { id: 'whole' }, actor)
  assert.deepEqual(new Set(result.resolved), new Set(['whole', 'inner-add', 'inner-delete']))
  const state = documentRevisionState(model)
  assert.deepEqual(state.changes.map(change => change.id), ['outside-add'])
  assert.deepEqual(state.paragraphs.map(change => [change.id, change.beforeBlockId]), [['before-whole', 'tail']])
  assert.equal(documentRevisionTargets(model).has('inserted'), false)
  assert.ok(state.changes.every(change => documentRevisionTargets(model).has(change.blockId)))
  assert.deepEqual(new Set(readDocumentReview(model, actor, true).items.map(item => item.id)), new Set(['outside-add', 'before-whole']))
  assert.doesNotThrow(() => createDocumentRevisionPreview(model, 'original'))
  if (story) assert.deepEqual(model.blocks, before.blocks)
  else assert.deepEqual(model.sectionHeaderFooters, before.sectionHeaderFooters)
})

for (const story of [false, true]) test(`accepting the paragraph keeps the nested author revisions independently reviewable (story=${story})`, () => {
  const model = fixture(story), changes = cloneModel(documentRevisionState(model).changes)
  assert.deepEqual(resolveDocumentRevisions(model, 'accept', { id: 'whole' }, actor).resolved, ['whole'])
  assert.deepEqual(documentRevisionState(model).changes, changes)
  assert.ok(documentRevisionTargets(model).has('inserted'))
  assert.deepEqual(resolveDocumentRevisions(model, 'reject', { id: 'inner-add' }, actor).resolved, ['inner-add'])
  assert.ok(documentRevisionState(model).changes.some(change => change.id === 'inner-delete'))
})

test('a removed paragraph disposes only its owned unresolved records and preserves the source of a spanning record', () => {
  const model = fixture(), state = documentRevisionState(model)
  const spanning = { id: 'spanning', kind: 'formatting', scope: 'text', blockIds: ['inserted', 'tail'], source: { opaque: ['old source', 'retained source'] } }
  setDocumentRevisionState(model, { ...state, unresolved: [
    { id: 'owned-format', kind: 'formatting', scope: 'paragraph', blockIds: ['inserted'], source: { pPrChange: 'retained until owner removed' } },
    spanning, { id: 'unmapped', kind: 'unknown', scope: 'document', blockIds: [], source: { opaque: 'document' } }] })
  const result = resolveDocumentRevisions(model, 'reject', { id: 'whole' }, actor)
  assert.ok(result.resolved.includes('owned-format'))
  assert.deepEqual(documentRevisionState(model).unresolved.map(change => [change.id, change.blockIds]), [['spanning', ['tail']], ['unmapped', []]])
  assert.deepEqual(documentRevisionState(model).unresolved[0].source, spanning.source)
  assert.throws(() => resolveDocumentRevisions(model, 'accept', { all: true }, actor), /原生修订/)
})

test('rejecting a denied paragraph does not remove child revisions or change any content', () => {
  const model = fixture(true)
  model.permissionRules = [{ id: 'deny-owner', scope: 'paragraph', targetId: 'inserted', action: 'edit', effect: 'deny', userIds: [actor.userId] }]
  const before = cloneModel(model)
  assert.throws(() => resolveDocumentRevisions(model, 'reject', { id: 'whole' }, actor))
  assert.deepEqual(model, before)
})

test('the public review command publishes one history entry and preserves owned revisions through undo, redo and snapshot reopening', () => {
  const source = fixture(), studio = new OfficeStudio({ document: source, currentUserId: actor.userId })
  studio.activateDocument(source.id)
  const api = new FDocument(studio, source.id), before = cloneModel(api.getModel())
  try {
    const result = studio.executeCommandSync('doc.command.resolve-revisions', { unitId: source.id, decision: 'reject', scope: { id: 'whole' } })
    assert.deepEqual(new Set(result.resolved), new Set(['whole', 'inner-add', 'inner-delete']))
    assert.equal(studio.editor.history.units[source.id].undo.length, 1)
    const after = cloneModel(api.getModel())
    studio.undo('document', source.id)
    assert.deepEqual(api.getModel().blocks, before.blocks)
    assert.deepEqual(documentRevisionState(api.getModel()), documentRevisionState(before))
    studio.redo('document', source.id)
    assert.deepEqual(api.getModel().blocks, after.blocks)
    assert.deepEqual(documentRevisionState(api.getModel()), documentRevisionState(after))
    const saved = api.saveModel(), reopened = new OfficeStudio({ document: saved, currentUserId: actor.userId })
    try {
      const restored = new FDocument(reopened, source.id).getModel()
      assert.deepEqual(documentRevisionState(restored), documentRevisionState(after))
      assert.ok(documentRevisionState(restored).changes.every(change => documentRevisionTargets(restored).has(change.blockId)))
    } finally { reopened.dispose() }
  } finally { studio.dispose() }
})
