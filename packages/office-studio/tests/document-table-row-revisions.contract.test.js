import assert from 'node:assert/strict'
import { test } from 'vitest'
import { FDocument } from '../src/api/facade.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, createRun, createTable, runText, tableForBlock } from '../src/features/document/model/document-model.ts'
import { documentRevisionState, setDocumentRevisionState } from '../src/features/document/model/document-revisions.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { createDocumentRevisionPreview, readDocumentReview, resolveDocumentRevisions } from '../src/features/document/services/document-review.ts'
import { applyImportedDocumentRevisions } from '../src/parser/document-native-revisions.ts'

const actor = { documentId: 'row-revisions', userId: 'reviewer' }
const normalize = (value, id) => ({ ...createRun(value.text ?? ''), id })
const host = { kind: 'story', sectionId: 'first', story: 'header' }
const blocksIn = (model, story) => story ? model.sectionHeaderFooters.first.storyContent.header.blocks : model.blocks

function fixture(story = false) {
  const model = { ...createBlankDocument(), id: actor.documentId }
  const table = createTable(3, 1)
  table.rows.forEach((row, i) => {
    row.id = `row-${i}`
    row.cells[0].blocks = [{ ...createParagraph(['Original', 'Inserted', 'Following'][i]), id: `cell-p-${i}` }]
  })
  const partName = story ? 'word/header1.xml' : 'word/document.xml'
  const ref = { nodeId: `docx:sample/${partName}/${story ? 'story/' : ''}0`, partName, story: story ? 'header' : 'body', offsetEncoding: 'utf-16' }
  const rowProof = { sourceId: '5', author: 'First', sourceAuthorId: 'native&1' }
  const block = { ...createParagraph(''), id: 'table', type: 'table', runs: [], metadata: { table, sourceRefs: [ref], source: { details: {
    nativeTableProperties: { version: 1, rows: [{ cells: [{}] }, { insertionRevision: rowProof, cells: [{}] }, { cells: [{}] }] },
  } } } }
  model.blocks = story ? [{ ...createParagraph('Body'), id: 'body' }] : [block]
  if (story) {
    const value = projectDocumentStoryBlocks({ blocks: [block], runs: [], paragraphs: [] }, 'display').content
    value.metadata = { officeStoryBlockSource: { version: 1, partName } }
    model.sectionHeaderFooters = { first: { header: runText(value.runs), storyContent: { header: value } } }
  }
  const revision = { id: 'native-row', kind: 'insertion', scope: 'table_row', sourceId: '5', author: 'First',
    sourceRefs: [{ ...ref, nodeId: `${ref.nodeId}/row/1/cell/0` }] }
  return { model, native: { version: 1, tracking: true, revisions: [revision] } }
}

for (const story of [false, true]) test(`a native inserted row can be independently accepted or rejected (story=${story})`, () => {
  const { model, native } = fixture(story)
  applyImportedDocumentRevisions(model, native, normalize)
  const state = documentRevisionState(model)
  assert.deepEqual(state.unresolved, [])
  assert.deepEqual(state.tableRows.map(change => [change.tableId, change.rowId, change.sourceAuthorId]), [['table', 'row-1', 'native&1']])
  const item = readDocumentReview(model, actor, true).items[0]
  assert.equal(item.scope, 'tableRow')
  assert.equal(item.text, 'Inserted')
  assert.equal(item.selection.anchor.cellBlockId, 'cell-p-1')
  assert.deepEqual(item.host, story ? host : undefined)
  if (story) assert.equal(model.sectionHeaderFooters.first.storyContent.header.metadata.officeStoryRevisionSource.revisions[0].sourceRow, 1)
  const original = createDocumentRevisionPreview(model, 'original'), kept = cloneModel(model)
  assert.deepEqual(tableForBlock(blocksIn(original, story)[0]).rows.map(row => row.id), ['row-0', 'row-2'])
  assert.deepEqual(resolveDocumentRevisions(kept, 'accept', { id: 'native-row' }, actor).resolved, ['native-row'])
  assert.equal(tableForBlock(blocksIn(kept, story)[0]).rows.length, 3)
  assert.deepEqual(resolveDocumentRevisions(model, 'reject', { id: 'native-row' }, actor).resolved, ['native-row'])
  assert.deepEqual(tableForBlock(blocksIn(model, story)[0]).rows.map(row => row.id), ['row-0', 'row-2'])
})

test('source refs for another cell or part cannot claim an inserted row', () => {
  for (const change of [
    ref => { ref.nodeId = ref.nodeId.replace('/row/1/', '/row/2/') },
    ref => { ref.partName = 'word/header2.xml' },
    ref => { ref.start = 0 },
  ]) {
    const { model, native } = fixture(true)
    change(native.revisions[0].sourceRefs[0])
    applyImportedDocumentRevisions(model, native, normalize)
    assert.equal(documentRevisionState(model).tableRows, undefined)
    assert.equal(documentRevisionState(model).unresolved.length, 1)
  }
})

test('tracking a regular inserted row preserves stable layout and uses one review/history path', () => {
  const { model } = fixture()
  setDocumentRevisionState(model, { version: 1, tracking: true, changes: [], unresolved: [] })
  const studio = new OfficeStudio({ document: model, currentUserId: actor.userId })
  studio.activateDocument(model.id)
  const api = new FDocument(studio, model.id)
  const point = { blockId: 'table', row: 0, col: 0, cellBlockId: 'cell-p-0', offset: 0 }
  try {
    assert.equal(api.executeCommand({ id: 'doc.command.table-insert-row', position: 'after' }, { anchor: point, focus: point }).changed, true)
    const state = documentRevisionState(api.getModel()), change = state.tableRows[0]
    assert.equal(change.authorId, actor.userId)
    assert.equal(change.rowId, tableForBlock(api.getModel().blocks[0]).rows[1].id)
    assert.equal(studio.editor.history.units[model.id].undo.length, 1)
    studio.undo('document', model.id)
    assert.equal(documentRevisionState(api.getModel()).tableRows, undefined)
    studio.redo('document', model.id)
    assert.deepEqual(documentRevisionState(api.getModel()).tableRows, [change])
    studio.executeCommandSync('doc.command.resolve-revisions', { unitId: model.id, decision: 'reject', scope: { id: change.id } })
    assert.deepEqual(tableForBlock(api.getModel().blocks[0]).rows.map(row => row.id), ['row-0', 'row-1', 'row-2'])
  } finally { studio.dispose() }
})

test('table row decisions check the permissions of its cell paragraphs', () => {
  const { model, native } = fixture(true)
  applyImportedDocumentRevisions(model, native, normalize)
  model.permissionRules = [{ id: 'deny', scope: 'paragraph', action: 'edit', effect: 'deny', userIds: [actor.userId], targetId: 'cell-p-1' }]
  const before = cloneModel(model)
  assert.equal(readDocumentReview(model, actor, true).items[0].editable, false)
  assert.throws(() => resolveDocumentRevisions(model, 'accept', { id: 'native-row' }, actor))
  assert.deepEqual(model, before)
})
