import assert from 'node:assert/strict'
import { test } from 'vitest'
import { FDocument } from '../src/api/facade.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, createRun, createTable, runText, tableForBlock } from '../src/features/document/model/document-model.ts'
import { documentRevisionState, setDocumentRevisionState } from '../src/features/document/model/document-revisions.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { documentRevisionMarkers, documentRevisionOnLine } from '../src/features/document/rendering/document-revision-markers.ts'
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
  assert.equal(documentRevisionOnLine(documentRevisionMarkers(model, actor), 'cell-p-1', 0, 8), true)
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

for (const story of [false, true]) test(`table properties can be restored after later cell edits (story=${story})`, () => {
  const { model, native } = fixture(story)
  const block = blocksIn(model, story)[0], table = tableForBlock(block)
  table.style.align = 'center'
  const properties = { before: [{ name: 'w:jc', attributes: { 'w:val': 'right' }, children: [] }],
    after: [{ name: 'w:jc', attributes: { 'w:val': 'center' }, children: [] }] }
  block.metadata.source.details.nativeTableProperties.formatRevision = {
    version: 1, sourceId: '8', author: 'Format author', sourceAuthorId: 'native-format', properties,
    prior: { style: { alignment: 'right', indentTwips: 180 } },
  }
  native.revisions = [{ id: 'format', kind: 'formatting', scope: 'table', sourceId: '8',
    author: 'Format author', properties, sourceRefs: block.metadata.sourceRefs }]
  applyImportedDocumentRevisions(model, native, normalize)
  assert.equal(documentRevisionState(model).unresolved.length, 0)
  assert.deepEqual(readDocumentReview(model, actor, true).items.map(item => [item.scope, item.author, item.host]), [
    ['tableFormat', 'Format author', story ? host : undefined],
  ])
  table.rows[1].cells[0].blocks[0].runs = [createRun('Later cell edit')]
  const original = createDocumentRevisionPreview(model, 'original')
  assert.equal(tableForBlock(blocksIn(original, story)[0]).style.align, 'right')
  assert.equal(table.style.align, 'center')
  assert.deepEqual(resolveDocumentRevisions(model, 'reject', { id: 'format' }, actor).resolved, ['format'])
  const restored = tableForBlock(blocksIn(model, story)[0])
  assert.equal(restored.style.align, 'right')
  assert.equal(restored.style.indent, 12)
  assert.equal(runText(restored.rows[1].cells[0].blocks[0].runs), 'Later cell edit')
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

test('ordinary tracked row deletions retain their original order and one history entry per edit', () => {
  const { model } = fixture()
  setDocumentRevisionState(model, { version: 1, tracking: true, changes: [], unresolved: [] })
  const studio = new OfficeStudio({ document: model, currentUserId: actor.userId })
  studio.activateDocument(model.id)
  const api = new FDocument(studio, model.id)
  const remove = (row, id) => {
    const point = { blockId: 'table', row, col: 0, cellBlockId: id, offset: 0 }
    return api.executeCommand({ id: 'doc.command.table-delete-rows' }, { anchor: point, focus: point }).changed
  }
  try {
    assert.equal(remove(0, 'cell-p-0'), true)
    assert.equal(remove(0, 'cell-p-1'), true)
    const changes = documentRevisionState(api.getModel()).tableRows
    assert.deepEqual(changes.map(change => [change.kind, change.rowId, change.beforeRowId, change.authorId]),
      [['deletion', 'row-0', 'row-2', actor.userId], ['deletion', 'row-1', 'row-2', actor.userId]])
    assert.equal(studio.editor.history.units[model.id].undo.length, 2)
    studio.undo('document', model.id)
    assert.deepEqual(documentRevisionState(api.getModel()).tableRows.map(change => change.beforeRowId), ['row-1'])
    studio.redo('document', model.id)
    const action = scope => studio.executeCommandSync('doc.command.resolve-revisions', { unitId: model.id, decision: 'reject', scope })
    action({ all: true })
    assert.deepEqual(tableForBlock(api.getModel().blocks[0]).rows.map(row => row.id), ['row-0', 'row-1', 'row-2'])
  } finally { studio.dispose() }
})

function deletedFixture(story = false) {
  const { model, native } = fixture(story)
  const block = blocksIn(model, story)[0], ref = block.metadata.sourceRefs[0]
  const rows = tableForBlock(block).rows
  rows.splice(1, 1)
  const archive = (position, author, text) => {
    const id = `${ref.nodeId}/removed-row/${position}`, sourceId = String(position + 20)
    native.revisions.push({ id: `removed-${position}`, sourceId, kind: 'deletion', scope: 'table_row',
      sourceIndex: position, author, sourceRefs: [ref], content: [{ type: 'table', blockId: id, rows: [{ cells: [{}] }] }] })
    return { sourceIndex: position, beforeIndex: 1, marker: { sourceId, author, sourceAuthorId: `native-${position}` }, cellTexts: [[text]],
      table: { id, type: 'table', details: { rowCount: 1, columnCount: 1, rowStyles: [{ heightTwips: 600, heightRule: 'exact' }] },
        children: [{ type: 'table_cell', id: `${id}/cell/0`, details: { rowIndex: 0, columnIndex: 0 },
          children: [{ type: 'paragraph', id: `${id}/p`, content: text }] }] } }
  }
  native.revisions = []
  block.metadata.source.details.nativeTableProperties.deletedRows = [archive(1, 'A', 'First retired'), archive(2, 'B', 'Second retired')]
  return { model, native }
}

for (const story of [false, true]) test(`deleted rows retain order when decisions are made out of order (story=${story})`, () => {
  const { model, native } = deletedFixture(story)
  const normalizeBlock = (value, id) => ({ ...createParagraph(value.content), id })
  applyImportedDocumentRevisions(model, native, normalize, normalizeBlock)
  const state = documentRevisionState(model)
  assert.deepEqual(state.unresolved, [])
  assert.deepEqual(state.tableRows.map(change => [change.kind, change.author, change.beforeRowId]),
    [['deletion', 'A', 'row-2'], ['deletion', 'B', 'row-2']])
  assert.equal(state.tableRows[0].row.height, 40)
  assert.deepEqual(readDocumentReview(model, actor, true).items.map(item => item.text), ['First retired', 'Second retired'])
  const text = value => tableForBlock(blocksIn(value, story)[0]).rows.map(row => runText(row.cells[0].blocks[0].runs))
  assert.deepEqual(text(createDocumentRevisionPreview(model, 'original')), ['Original', 'First retired', 'Second retired', 'Following'])
  assert.deepEqual(text(createDocumentRevisionPreview(model, 'final')), ['Original', 'Following'])
  const accepted = cloneModel(model)
  resolveDocumentRevisions(accepted, 'accept', { id: 'removed-1' }, actor)
  assert.deepEqual(text(accepted), ['Original', 'Following'])
  assert.deepEqual(documentRevisionState(accepted).tableRows.map(change => change.id), ['removed-2'])
  resolveDocumentRevisions(model, 'reject', { id: 'removed-2' }, actor)
  assert.deepEqual(text(model), ['Original', 'Second retired', 'Following'])
  assert.equal(documentRevisionState(model).tableRows[0].beforeRowId, state.tableRows[1].rowId)
  resolveDocumentRevisions(model, 'reject', { id: 'removed-1' }, actor)
  assert.deepEqual(text(model), ['Original', 'First retired', 'Second retired', 'Following'])
})
