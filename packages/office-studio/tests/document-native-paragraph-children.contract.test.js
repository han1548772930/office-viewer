import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, createRun, runText } from '../src/features/document/model/document-model.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { documentRevisionState, documentRevisionTargetBlock, documentRevisionTargets, reconcileDocumentRevisionsAfterEdit } from '../src/features/document/model/document-revisions.ts'
import { setNativeDocumentReviewProtection } from '../src/features/document/model/document-review-protection.ts'
import { replaceSelectionText } from '../src/features/document/services/document-text-replacement.ts'
import { applyDocumentBlockHostModel, documentModelForStoredBlockHost } from '../src/features/document/services/document-block-host.ts'
import { applyImportedDocumentRevisions } from '../src/parser/document-native-revisions.ts'
import { resolveDocumentRevisions, createDocumentRevisionPreview } from '../src/features/document/services/document-review.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'

// Native ownership/decision drafts; execution and independent Office roundtrip are deferred.
const actor = { documentId: 'native-paragraph-children', userId: 'reviewer' }
const normalize = (value, id) => ({ ...createRun(value.text ?? '', { bold: value.style?.bold === true }), id,
  metadata: { source: value } })
const block = model => documentRevisionTargetBlock(model, documentRevisionTargets(model).get('inserted'))
function fixture(story = false, empty = false) {
  const model = createBlankDocument(); model.id = actor.documentId
  const text = empty ? '' : 'Ax🙂C'
  const ref = { nodeId: `native/${story ? 'word/header1.xml/story' : 'word/document.xml'}/0`,
    partName: story ? 'word/header1.xml' : 'word/document.xml', story: story ? 'header' : 'body', offsetEncoding: 'utf-16' }
  const sourceFormat = { propertiesXml: '<w:rPr><w:b/><w:lang w:val="ja-JP"/></w:rPr>', namespaces: { w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main' } }
  const nested = [...(!empty ? [{ sourceId: '3', kind: 'insertion', author: 'Second', text: 'x', start: 1, end: 2, runs: [{ text: 'x' }] }] : []),
    { sourceId: '4', kind: 'deletion', author: 'Third', text: 'Old', start: empty ? 0 : 4, end: empty ? 0 : 4,
      runs: [{ text: 'Old', sourceFormat }] }]
  const inserted = { ...createParagraph(text), id: 'inserted', metadata: { sourceRefs: [ref], source: { details: {
    officeWholeParagraphRevision: { markSourceId: '1', textSourceId: '2', runs: text ? [{ text }] : [], nested },
  } } } }
  const tail = { ...createParagraph('Tail'), id: 'tail' }
  model.blocks = story ? [{ ...createParagraph('Body'), id: 'body' }] : [inserted, tail]
  if (story) {
    const content = projectDocumentStoryBlocks({ blocks: [inserted, tail], runs: [], paragraphs: [] }, 'display').content
    content.metadata = { officeStoryBlockSource: { version: 1, partName: ref.partName } }
    model.sectionHeaderFooters = { first: { header: `${text}\nTail`, linkToPrevious: false, storyContent: { header: content } } }
  }
  const revisions = [
    { id: 'whole', sourceId: '1', kind: 'insertion', scope: 'paragraph_mark', author: 'First', sourceRefs: [{ ...ref, start: text.length, end: text.length }] },
    { id: 'outer', sourceId: '2', kind: 'insertion', scope: 'text', author: 'First', text, sourceRefs: [{ ...ref, start: 0, end: text.length }] },
    ...nested.map(child => ({ id: child.kind === 'insertion' ? 'inner-add' : 'inner-delete', sourceId: child.sourceId,
      kind: child.kind, scope: 'text', author: child.author, text: child.text,
      sourceRefs: [{ ...ref, start: child.start, end: child.end }],
      ...(child.kind === 'deletion' ? { content: [{ type: 'paragraph', children: [{ type: 'text', text: child.text, style: { bold: true } }] }] } : {}),
    })),
  ]
  return { model, native: { version: 1, tracking: true, revisions }, sourceFormat }
}

for (const story of [false, true]) for (const empty of [false, true]) {
  test(`native whole insertion keeps independent child authors and source formatting (story=${story}, empty=${empty})`, () => {
    const { model, native, sourceFormat } = fixture(story, empty)
    applyImportedDocumentRevisions(model, native, normalize)
    const state = documentRevisionState(model)
    assert.equal(state.unresolved.length, 0)
    assert.deepEqual(state.paragraphs.map(change => [change.id, change.author]), [['whole', 'First']])
    assert.deepEqual(state.changes.map(change => [change.id, change.author]), empty ? [['inner-delete', 'Third']] : [['inner-add', 'Second'], ['inner-delete', 'Third']])
    assert.deepEqual(state.changes.find(change => change.kind === 'deletion').runs[0].metadata.source.sourceFormat, sourceFormat)
    assert.equal(block(model).metadata.source.details.officeWholeParagraphRevision, undefined)
    assert.doesNotThrow(() => createDocumentRevisionPreview(model, 'original'))
    if (story) assert.equal(model.sectionHeaderFooters.first.storyContent.header.metadata.officeStoryRevisionSource.revisions.length, native.revisions.length)
    resolveDocumentRevisions(model, 'accept', { id: 'whole' }, actor)
    if (!empty) resolveDocumentRevisions(model, 'reject', { id: 'inner-add' }, actor)
    resolveDocumentRevisions(model, 'reject', { id: 'inner-delete' }, actor)
    assert.equal(runText(block(model).runs), empty ? 'Old' : 'A🙂OldC')
    assert.equal(documentRevisionState(model).changes.length, 0)
    if (story) assert.equal(runText(model.blocks[0].runs), 'Body')
  })

  test(`rejecting an imported whole insertion disposes exactly its child changes (story=${story}, empty=${empty})`, () => {
    const { model, native } = fixture(story, empty)
    applyImportedDocumentRevisions(model, native, normalize)
    const result = resolveDocumentRevisions(model, 'reject', { id: 'whole' }, actor)
    assert.deepEqual(new Set(result.resolved), new Set(empty ? ['whole', 'inner-delete'] : ['whole', 'inner-add', 'inner-delete']))
    assert.equal(documentRevisionTargets(model).has('inserted'), false)
    assert.equal(documentRevisionState(model).changes.length, 0)
  })
}

test('incomplete, ambiguous or changed child evidence keeps the entire native paragraph unresolved', () => {
  for (const damage of [
    source => { source.native.revisions[2].author = 'Wrong' },
    source => { source.native.revisions[2].sourceRefs[0].start = 2 },
    source => { source.native.revisions[2].sourceRefs[0].end = 3 },
    source => { source.native.revisions[3].content[0].children[0].text = 'Lost' },
    source => { source.native.revisions.push({ ...source.native.revisions[2], id: 'duplicate-source' }) },
    source => { delete source.model.blocks[0].metadata.source.details.officeWholeParagraphRevision.nested },
    source => { source.native.revisions.push({ ...source.native.revisions[2], id: 'unknown-format', kind: 'formatting', sourceId: '9' }) },
  ]) {
    const source = fixture(); damage(source)
    const before = cloneModel(source.model.blocks)
    applyImportedDocumentRevisions(source.model, source.native, normalize)
    assert.equal(documentRevisionState(source.model).paragraphs?.length ?? 0, 0)
    assert.equal(documentRevisionState(source.model).changes.length, 0)
    assert.equal(documentRevisionState(source.model).unresolved.length, source.native.revisions.length)
    assert.deepEqual(source.model.blocks, before)
  }
})

test('imported nested decisions use the public command, one history entry and durable reopening', () => {
  const { model, native } = fixture(true)
  applyImportedDocumentRevisions(model, native, normalize)
  const studio = new OfficeStudio({ document: model, currentUserId: actor.userId })
  studio.activateDocument(model.id)
  const api = new FDocument(studio, model.id), before = cloneModel(documentRevisionState(api.getModel()))
  try {
    studio.executeCommandSync('doc.command.resolve-revisions', { unitId: model.id, decision: 'accept', scope: { id: 'whole' } })
    assert.equal(studio.editor.history.units[model.id].undo.length, 1)
    assert.equal(documentRevisionState(api.getModel()).changes.length, 2)
    studio.undo('document', model.id)
    assert.deepEqual(documentRevisionState(api.getModel()), before)
    studio.redo('document', model.id)
    const reopened = new OfficeStudio({ document: api.saveModel(), currentUserId: actor.userId })
    try {
      const restored = new FDocument(reopened, model.id).getModel()
      assert.equal(documentRevisionState(restored).paragraphs?.length ?? 0, 0)
      assert.deepEqual(documentRevisionState(restored).changes.map(change => change.author), ['Second', 'Third'])
    } finally { reopened.dispose() }
  } finally { studio.dispose() }
})

function replace(model, start, end, text, story) {
  const host = { kind: 'story', sectionId: 'first', story: 'header' }
  const scoped = story ? documentModelForStoredBlockHost(model, host) : model
  replaceSelectionText(scoped, { anchor: { blockId: 'inserted', offset: start }, focus: { blockId: 'inserted', offset: end } }, text)
  if (story) applyDocumentBlockHostModel(model, host, scoped, { stored: true })
}

for (const story of [false, true]) test(`later tracked typing in a whole insertion retains its parent and existing authors (story=${story})`, () => {
  const { model, native } = fixture(story)
  applyImportedDocumentRevisions(model, native, normalize)
  const after = cloneModel(model)
  replace(after, 5, 5, '!', story)
  reconcileDocumentRevisionsAfterEdit(model, after, { ...actor, author: 'Fourth', date: '2026-12-06T00:00:00Z' })
  const state = documentRevisionState(after)
  assert.deepEqual(state.paragraphs, documentRevisionState(model).paragraphs)
  assert.deepEqual(state.changes.map(change => change.author), ['Second', 'Third', 'Fourth'])
  assert.equal(runText(block(after).runs), 'Ax🙂C!')
  const added = state.changes.find(change => change.author === 'Fourth')
  resolveDocumentRevisions(after, 'reject', { id: added.id }, actor)
  assert.equal(runText(block(after).runs), 'Ax🙂C')
  assert.equal(documentRevisionState(after).paragraphs[0].author, 'First')
  resolveDocumentRevisions(after, 'reject', { id: 'whole' }, actor)
  assert.equal(documentRevisionTargets(after).has('inserted'), false)
})

test('whole insertion text tracking rejects unrecorded edits, formatting changes and structural changes', () => {
  const { model, native } = fixture()
  applyImportedDocumentRevisions(model, native, normalize)
  const untracked = cloneModel(model)
  replace(untracked, 5, 5, '!', false)
  assert.throws(() => reconcileDocumentRevisionsAfterEdit(model, untracked, { ...actor, trackingOverride: false }), /整段插入/)
  for (const alter of [
    candidate => { candidate.blocks[0].runs[0].bold = true },
    candidate => { candidate.blocks[0].style.align = 'center' },
    candidate => { candidate.blocks[0].metadata.opaque = { changed: true } },
    candidate => { replace(candidate, 2, 2, '\n', false) },
  ]) {
    const candidate = cloneModel(model); alter(candidate)
    assert.throws(() => reconcileDocumentRevisionsAfterEdit(model, candidate, actor))
  }
})

test('review-only protection permits a recorded child insertion but cannot cancel another author whole insertion', () => {
  const { model, native } = fixture()
  applyImportedDocumentRevisions(model, native, normalize)
  setNativeDocumentReviewProtection(model, { edit: 'trackedChanges', enforcement: '1' })
  const inserted = cloneModel(model)
  replace(inserted, 5, 5, '!', false)
  reconcileDocumentRevisionsAfterEdit(model, inserted, { ...actor, author: 'Fourth' })
  assert.ok(documentRevisionState(inserted).changes.some(change => change.author === 'Fourth'))
  const deleted = cloneModel(model)
  replace(deleted, 0, 1, '', false)
  assert.throws(() => reconcileDocumentRevisionsAfterEdit(model, deleted, actor), /仅允许记录修订/)
})
