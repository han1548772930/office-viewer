import assert from 'node:assert/strict'
import { test } from 'vitest'
import { FDocument } from '../src/api/facade.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, createRun, runText } from '../src/features/document/model/document-model.ts'
import { documentPendingRevisionCount, documentRevisionState, setDocumentRevisionState } from '../src/features/document/model/document-revisions.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { createDocumentRevisionPreview, readDocumentReview, resolveDocumentRevisions } from '../src/features/document/services/document-review.ts'
import { applyImportedDocumentRevisions } from '../src/parser/document-native-revisions.ts'

const actor = { documentId: 'archived-paragraph', userId: 'reviewer' }
const emoji = '\u{1f642}'
const normalize = (value, id) => ({ ...createRun(value.text ?? '', { bold: value.style?.bold === true }), id,
  metadata: { source: value } })
const makeParagraph = (id, text = '') => ({ ...createParagraph(text), id })
const deletedFormat = { propertiesXml: '<w:rPr><w:b/><w:lang w:val="ja-JP"/></w:rPr>' }
const content = text => [{ type: 'paragraph', children: [{ type: 'text', text, style: { bold: true } }] }]
const blocksIn = (model, story) => story === 'body' ? model.blocks : model.sectionHeaderFooters.first.storyContent[story].blocks

function fixture(story = 'body', empty = false) {
  const model = createBlankDocument(); model.id = actor.documentId
  const partName = `word/${story === 'body' ? 'document' : `${story}1`}.xml`
  const ref = { nodeId: `docx:sample/${partName}/${story === 'body' ? '' : 'story/'}0`, partName, story, offsetEncoding: 'utf-16' }
  const hidden = { sourceId: '3', kind: 'deletion', author: 'Second', sourceAuthorId: 'source&2',
    text: 'Old', start: empty ? 0 : 3, end: empty ? 0 : 3, quotedStart: empty ? 0 : 3, runs: [{ text: 'Old', sourceFormat: deletedFormat }] }
  const added = { sourceId: '4', kind: 'insertion', author: 'Third', sourceAuthorId: 'source-3',
    text: 'x', start: 3, end: 4, quotedStart: 6, runs: [{ text: 'x' }] }
  const quoted = empty ? 'Old' : `A${emoji}OldxC`, nested = empty ? [hidden] : [hidden, added]
  const proof = { markSourceId: '1', textSourceId: '2', sourceAuthorId: 'source-1',
    runs: empty ? hidden.runs : [{ text: `A${emoji}` }, ...hidden.runs, ...added.runs, { text: 'C' }], nested }
  const retired = { ...makeParagraph('retired'), metadata: { sourceRefs: [ref],
    source: { details: { officeWholeParagraphRevision: proof } } } }
  const blocks = [retired, makeParagraph('tail', 'Tail')]
  model.blocks = story === 'body' ? blocks : [makeParagraph('body', 'Body')]
  if (story !== 'body') {
    const storyContent = projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] }, 'display').content
    storyContent.metadata = { officeStoryBlockSource: { version: 1, partName } }
    model.sectionHeaderFooters = { first: { [story]: '\nTail', storyContent: { [story]: storyContent } } }
  }
  const sourceRefs = [{ ...ref, start: 0, end: 0 }]
  const native = { version: 1, tracking: true, revisions: [
    { id: 'parent', sourceId: '1', author: 'First', kind: 'deletion', scope: 'paragraph_mark', sourceRefs },
    { id: 'outer', sourceId: '2', author: 'First', kind: 'deletion', scope: 'text', text: quoted, content: content(quoted), sourceRefs },
    ...nested.map(child => ({ id: child.kind === 'deletion' ? 'child-del' : 'child-ins', sourceId: child.sourceId,
      author: child.author, kind: child.kind, scope: 'text', text: child.text, content: content(child.text), sourceRefs: cloneModel(sourceRefs) })),
  ] }
  return { model, native, proof }
}

for (const story of ['body', 'header', 'footer']) test(`whole deletion restores pending children to their genuine ${story} ranges`, () => {
  const { model, native } = fixture(story)
  applyImportedDocumentRevisions(model, native, normalize)
  const state = documentRevisionState(model), owner = state.paragraphs[0]
  assert.deepEqual(state.unresolved, [])
  assert.deepEqual(state.changes, [])
  assert.equal(documentPendingRevisionCount(state), 3)
  assert.equal(runText(owner.block.runs), `A${emoji}xC`)
  assert.deepEqual(owner.children.map(change => [change.id, change.startOffset, change.endOffset, change.sourceAuthorId]),
    [['child-del', 3, 3, 'source&2'], ['child-ins', 3, 4, 'source-3']])
  assert.deepEqual(owner.children[0].runs[0].metadata.source.sourceFormat, deletedFormat)
  assert.deepEqual(blocksIn(model, story).map(block => block.id), ['tail'])
  const items = readDocumentReview(model, actor, true).items
  assert.deepEqual(items.map(item => [item.id, item.text]), [['parent', `A${emoji}xC`], ['child-del', 'Old'], ['child-ins', 'x']])
  assert.ok(items.every(item => item.selection.anchor.blockId === 'tail' && item.host?.story === (story === 'body' ? undefined : story)))
  if (story !== 'body') {
    const proofs = model.sectionHeaderFooters.first.storyContent[story].metadata.officeStoryRevisionSource.revisions
    assert.deepEqual(proofs.map(proof => proof.revision.sourceAuthorId), ['source-1', 'source-1', 'source&2', 'source-3'])
  }
  assert.equal(runText(blocksIn(createDocumentRevisionPreview(model, 'original'), story)[0].runs), `A${emoji}OldC`)
  assert.equal(runText(blocksIn(createDocumentRevisionPreview(model, 'markup'), story)[0].runs), `A${emoji}OldxC`)
  assert.equal(runText(blocksIn(createDocumentRevisionPreview(model, 'final'), story)[0].runs), 'Tail')
  assert.deepEqual(resolveDocumentRevisions(model, 'reject', { id: 'parent' }, actor).resolved, ['parent'])
  assert.deepEqual(documentRevisionState(model).changes, owner.children)
  assert.equal(runText(blocksIn(model, story)[0].runs), `A${emoji}xC`)
  assert.deepEqual(resolveDocumentRevisions(model, 'reject', { all: true }, actor).resolved, ['child-del', 'child-ins'])
  assert.equal(runText(blocksIn(model, story)[0].runs), `A${emoji}OldC`)
  if (story !== 'body') assert.equal(runText(model.blocks[0].runs), 'Body')
})

test('child-only rejection restores its run style and rebases the remaining insertion before parent review', () => {
  const { model, native } = fixture()
  applyImportedDocumentRevisions(model, native, normalize)
  assert.deepEqual(resolveDocumentRevisions(model, 'reject', { id: 'child-del' }, actor).resolved, ['child-del'])
  const owner = documentRevisionState(model).paragraphs[0]
  assert.equal(runText(owner.block.runs), `A${emoji}OldxC`)
  assert.equal(owner.block.runs.find(run => run.text === 'Old').bold, true)
  assert.deepEqual(owner.children.map(child => [child.id, child.startOffset, child.endOffset]), [['child-ins', 6, 7]])
  assert.deepEqual(model.blocks.map(block => block.id), ['tail'])
  assert.deepEqual(resolveDocumentRevisions(model, 'accept', { id: 'parent' }, actor).resolved, ['parent', 'child-ins'])
  assert.equal(documentPendingRevisionCount(documentRevisionState(model)), 0)
})

test('a deleted paragraph can retain only an earlier deletion at its empty offset', () => {
  const { model, native } = fixture('footer', true)
  applyImportedDocumentRevisions(model, native, normalize)
  const owner = documentRevisionState(model).paragraphs[0]
  assert.equal(runText(owner.block.runs), '')
  assert.equal(owner.children[0].startOffset, 0)
  const result = resolveDocumentRevisions(model, 'reject', { all: true }, actor)
  assert.deepEqual(result.resolved, ['parent', 'child-del'])
  assert.deepEqual(blocksIn(model, 'footer').map(block => runText(block.runs)), ['Old', 'Tail'])
})

test('mismatched quoted evidence keeps the full paragraph unresolved', () => {
  for (const damage of [
    source => { source.proof.nested[0].quotedStart = 2 },
    source => { source.native.revisions[2].author = 'Wrong' },
    source => { source.native.revisions[3].sourceRefs[0].start = 1 },
    source => { source.native.revisions[1].content[0].children[0].text = 'Lost' },
  ]) {
    const source = fixture(); damage(source)
    const before = cloneModel(source.model.blocks)
    applyImportedDocumentRevisions(source.model, source.native, normalize)
    const state = documentRevisionState(source.model)
    assert.equal(state.unresolved.length, source.native.revisions.length)
    assert.equal(state.paragraphs, undefined)
    assert.deepEqual(source.model.blocks, before)
  }
})

test('an archived child decision uses the actual paragraph permission and durable command history', () => {
  const { model, native } = fixture('header')
  applyImportedDocumentRevisions(model, native, normalize)
  model.permissionRules = [{ id: 'deny', scope: 'paragraph', targetId: 'retired', action: 'edit', effect: 'deny', userIds: [actor.userId] }]
  assert.ok(readDocumentReview(model, actor, true).items.every(item => !item.editable))
  const denied = structuredClone(model)
  assert.throws(() => resolveDocumentRevisions(model, 'reject', { id: 'child-del' }, actor))
  assert.deepEqual(model, denied)
  delete model.permissionRules
  const studio = new OfficeStudio({ document: model, currentUserId: actor.userId })
  studio.activateDocument(model.id)
  const api = new FDocument(studio, model.id), before = cloneModel(documentRevisionState(api.getModel()))
  try {
    const result = studio.executeCommandSync('doc.command.resolve-revisions', { unitId: model.id, decision: 'reject', scope: { id: 'child-del' } })
    assert.deepEqual(result.resolved, ['child-del'])
    assert.equal(studio.editor.history.units[model.id].undo.length, 1)
    const after = cloneModel(documentRevisionState(api.getModel()))
    studio.undo('document', model.id)
    assert.deepEqual(documentRevisionState(api.getModel()), before)
    studio.redo('document', model.id)
    assert.deepEqual(documentRevisionState(api.getModel()), after)
    const reopened = new OfficeStudio({ document: api.saveModel(), currentUserId: actor.userId })
    try {
      assert.deepEqual(documentRevisionState(new FDocument(reopened, model.id).getModel()), after)
    } finally { reopened.dispose() }
  } finally { studio.dispose() }
})

for (const entry of ['facade', 'selection', 'header']) test(`tracked ${entry} deletion archives complete paragraphs and prior text revisions`, () => {
  const model = createBlankDocument(); model.id = actor.documentId
  const source = [makeParagraph('retired', `A${emoji}xC`), makeParagraph('tail', 'Tail')]
  source[1].style.align = 'center'
  const host = entry === 'header' ? { kind: 'story', sectionId: 'first', story: 'header' } : undefined
  model.blocks = host ? [makeParagraph('body', 'Body')] : source
  if (host) model.sectionHeaderFooters = { first: { header: `A${emoji}xC\nTail`,
    storyContent: { header: projectDocumentStoryBlocks({ blocks: source, runs: [], paragraphs: [] }, 'display').content } } }
  setDocumentRevisionState(model, { version: 1, tracking: true, unresolved: [], changes: [
    { id: 'first-author', kind: 'insertion', blockId: 'retired', startOffset: 3, endOffset: 4, author: 'Earlier' },
  ] })
  const studio = new OfficeStudio({ document: model, currentUserId: actor.userId })
  studio.activateDocument(model.id)
  const api = new FDocument(studio, model.id)
  try {
    if (entry === 'facade') assert.equal(api.getParagraph('retired').remove(), true)
    else assert.equal(api.executeCommand({ id: 'doc.command.delete', direction: 1, ...(host ? { host } : {}) },
      { anchor: { blockId: 'retired', offset: 0 }, focus: { blockId: 'tail', offset: 0 } }).changed, true)
    const current = api.getModel(), state = documentRevisionState(current)
    assert.deepEqual(blocksIn(current, host ? 'header' : 'body').map(block => [block.id, block.style.align]), [['tail', 'center']])
    assert.equal(state.changes.length, 0)
    assert.equal(state.paragraphs[0].block.id, 'retired')
    assert.deepEqual(state.paragraphs[0].children.map(child => [child.id, child.author]), [['first-author', 'Earlier']])
    assert.equal(studio.editor.history.units[model.id].undo.length, 1)
    studio.undo('document', model.id)
    assert.deepEqual(documentRevisionState(api.getModel()).changes.map(child => child.id), ['first-author'])
    studio.redo('document', model.id)
    const owner = documentRevisionState(api.getModel()).paragraphs[0]
    studio.executeCommandSync('doc.command.resolve-revisions', { unitId: model.id, decision: 'reject', scope: { id: owner.id } })
    assert.deepEqual(blocksIn(api.getModel(), host ? 'header' : 'body').map(block => block.id), ['retired', 'tail'])
    assert.equal(documentRevisionState(api.getModel()).changes[0].id, 'first-author')
  } finally { studio.dispose() }
})
