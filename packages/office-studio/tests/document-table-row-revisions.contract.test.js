import { assertDocumentArchivedTableContent, validateArchivedTableTextChildren } from '../src/features/document/model/document-table-row-revisions.ts'
import { documentImageAtom, setDocumentImageAtom } from '../src/features/document/images/document-image-atom.ts'
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { FDocument } from '../src/api/facade.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createParagraph, createRun, createTable, runText, tableForBlock } from '../src/features/document/model/document-model.ts'
import { documentRevisionState, setDocumentRevisionState } from '../src/features/document/model/document-revisions.ts'
import { documentParagraphFormat } from '../src/features/document/model/document-paragraph-format-revisions.ts'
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
  table.style = { ...table.style, align: 'center' }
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

for (const story of [false, true]) test(`whole-table deletion is one undoable review decision (story=${story})`, () => {
  const { model } = fixture(story)
  const blocks = blocksIn(model, story)
  blocks.push({ ...createParagraph('Surviving paragraph'), id: 'after-table' })
  const table = tableForBlock(blocks[0]), anchor = table.rows[0].cells[0]
  anchor.rowSpan = 2
  const continuation = table.rows[1].cells.pop().blocks[0]
  anchor.style.nativeContinuationContent = {
    1: { version: 1, ownerCellId: anchor.id, rowId: 'row-1', colSpan: 1, blocks: [continuation] },
  }
  setDocumentRevisionState(model, { version: 1, tracking: true, changes: [], unresolved: [] })
  const studio = new OfficeStudio({ document: model, currentUserId: actor.userId })
  studio.activateDocument(model.id)
  const api = new FDocument(studio, model.id)
  const point = { blockId: 'table', row: 0, col: 0, cellBlockId: 'cell-p-0', offset: 0 }
  const selection = { anchor: point, focus: point }
  try {
    const command = story ? { id: 'doc.command.table-delete-rows', tableId: 'table', host,
      range: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 0 } }
      : { id: 'doc.command.table-delete' }
    assert.equal(api.executeCommand(command, selection).changed, true)
    const changed = api.getModel(), [mark] = documentRevisionState(changed).tableDeletions
    assert.deepEqual(blocksIn(changed, story).map(block => block.id), ['after-table'])
    assert.deepEqual(mark.rows.map(row => row.rowId), ['row-0', 'row-1', 'row-2'])
    assert.deepEqual(mark.host, story ? host : undefined)
    assert.equal(readDocumentReview(changed, actor, true).items.find(item => item.id === mark.id).scope, 'tableDeletion')
    assert.equal(blocksIn(createDocumentRevisionPreview(changed, 'original'), story)[0].id, 'table')
    assert.equal(blocksIn(createDocumentRevisionPreview(changed, 'markup'), story)[0].metadata.table.rows[0].cells[0].blocks[0].runs[0].strike, true)
    assert.equal(blocksIn(createDocumentRevisionPreview(changed, 'final'), story)[0].id, 'after-table')
    assert.equal(studio.editor.history.units[model.id].undo.length, 1)
    studio.undo('document', model.id)
    assert.equal(blocksIn(api.getModel(), story)[0].id, 'table')
    studio.redo('document', model.id)
    const accepted = cloneModel(api.getModel())
    resolveDocumentRevisions(accepted, 'accept', { id: mark.id }, actor)
    assert.equal(documentRevisionState(accepted).tableDeletions, undefined)
    assert.equal(blocksIn(accepted, story)[0].id, 'after-table')
    const rejected = cloneModel(api.getModel())
    resolveDocumentRevisions(rejected, 'reject', { id: mark.id }, actor)
    assert.deepEqual(blocksIn(rejected, story).map(block => block.id), ['table', 'after-table'])
    assert.equal(tableForBlock(blocksIn(rejected, story)[0]).rows[0].cells[0].style.nativeContinuationContent[1].blocks[0].id, continuation.id)
  } finally { studio.dispose() }
})

for (const story of [false, true]) test(`native whole-table marks retain all row authors and the physical story position (story=${story})`, () => {
  const { model, native } = fixture(story)
  const blocks = blocksIn(model, story), block = blocks[0], ref = block.metadata.sourceRefs[0]
  blocks.push({ ...createParagraph('Surviving paragraph'), id: 'after-table' })
  const picture = archivedTablePicture('native-table-picture')
  tableForBlock(block).rows[1].cells[0].blocks[0].runs.push(picture)
  const authors = ['Min', 'Tao', 'Ai']
  block.metadata.source.details.nativeTableProperties.wholeDeletion = authors.map((author, sourceIndex) => ({
    sourceIndex, beforeIndex: 0, marker: { sourceId: String(sourceIndex + 1), author, sourceAuthorId: 'source-' + author },
    cellTexts: [[runText(tableForBlock(block).rows[sourceIndex].cells[0].blocks[0].runs)]],
  }))
  native.revisions = authors.map((author, sourceIndex) => ({ id: 'row-revision-' + sourceIndex, kind: 'deletion', scope: 'table_row',
    sourceId: String(sourceIndex + 1), sourceIndex, author, sourceRefs: [ref],
    content: [{ type: 'table', blockId: ref.nodeId + '/removed-row/' + sourceIndex, rows: [{ cells: [{}] }] }],
  }))
  applyImportedDocumentRevisions(model, native, normalize)
  const state = documentRevisionState(model), [change] = state.tableDeletions
  assert.deepEqual(state.unresolved, [])
  assert.deepEqual(documentImageAtom(tableForBlock(change.block).rows[1].cells[0].blocks[0].runs.at(-1)), documentImageAtom(picture))
  assert.deepEqual(change.rows.map(row => row.author), authors)
  assert.deepEqual(change.rows.map(row => row.sourceAuthorId), authors.map(author => 'source-' + author))
  assert.deepEqual(readDocumentReview(model, actor, true).items.filter(item => item.scope === 'tableRow')
    .map(item => [item.id, item.author]), authors.map((author, index) => ['row-revision-' + index, author]))
  assert.deepEqual(blocksIn(model, story).map(block => block.id), ['after-table'])
  if (story) assert.equal(model.sectionHeaderFooters.first.storyContent.header.metadata.officeStoryRevisionSource.revisions.length, 3)
  resolveDocumentRevisions(model, 'reject', { id: change.id }, actor)
  assert.deepEqual(blocksIn(model, story).map(block => block.id), ['table', 'after-table'])
})

test('one row of a deleted native table can be accepted or rejected without deciding other authors', () => {
  const { model, native } = fixture()
  const block = model.blocks[0], table = tableForBlock(block), ref = block.metadata.sourceRefs[0]
  const first = table.rows[0].cells[0], second = table.rows[1].cells.pop().blocks[0], third = table.rows[2].cells.pop().blocks[0]
  first.rowSpan = 3
  first.style.nativeContinuationContent = {
    1: { version: 1, ownerCellId: first.id, rowId: 'row-1', colSpan: 1, blocks: [second] },
    2: { version: 1, ownerCellId: first.id, rowId: 'row-2', colSpan: 1, blocks: [third] },
  }
  const authors = ['First', 'Middle', 'Last']
  block.metadata.source.details.nativeTableProperties.wholeDeletion = authors.map((author, sourceIndex) => ({
    sourceIndex, beforeIndex: 0, marker: { sourceId: String(sourceIndex + 1), author, sourceAuthorId: author + '-native' },
    cellTexts: [[author]],
  }))
  native.revisions = authors.map((author, sourceIndex) => ({ id: 'native-row-' + sourceIndex, kind: 'deletion', scope: 'table_row',
    sourceId: String(sourceIndex + 1), sourceIndex, author, sourceRefs: [ref],
    content: [{ type: 'table', blockId: ref.nodeId + '/removed-row/' + sourceIndex, rows: [{ cells: [{}] }] }],
  }))
  applyImportedDocumentRevisions(model, native, normalize)
  const accepted = cloneModel(model)
  assert.deepEqual(resolveDocumentRevisions(accepted, 'accept', { id: 'native-row-0' }, actor).resolved, ['native-row-0'])
  const pending = documentRevisionState(accepted).tableDeletions[0]
  assert.deepEqual(pending.rows.map(mark => [mark.id, mark.author]), [['native-row-1', 'Middle'], ['native-row-2', 'Last']])
  const retained = tableForBlock(pending.block).rows[0].cells[0]
  assert.equal(retained.blocks[0].id, second.id)
  assert.equal(retained.style.nativeContinuationContent[1].blocks[0].id, third.id)

  const rejected = cloneModel(model)
  assert.deepEqual(resolveDocumentRevisions(rejected, 'reject', { id: 'native-row-1' }, actor).resolved, ['native-row-1'])
  let state = documentRevisionState(rejected), live = tableForBlock(rejected.blocks[0])
  assert.equal(state.tableDeletions, undefined)
  assert.deepEqual(state.tableRows.map(mark => [mark.id, mark.beforeRowId, mark.sourceAuthorId]),
    [['native-row-0', 'row-1', 'First-native'], ['native-row-2', null, 'Last-native']])
  assert.equal(live.rows[0].cells[0].blocks[0].id, second.id)
  resolveDocumentRevisions(rejected, 'reject', { id: 'native-row-0' }, actor)
  resolveDocumentRevisions(rejected, 'reject', { id: 'native-row-2' }, actor)
  live = tableForBlock(rejected.blocks[0])
  assert.equal(live.rows[0].cells[0].blocks[0].id, 'cell-p-0')
  assert.equal(live.rows[0].cells[0].style.nativeContinuationContent[2].blocks[0].id, third.id)
})

for (const story of [false, true]) test(`nested revisions remain actionable inside a fully deleted table (story=${story})`, () => {
  const { model } = fixture(story)
  const outer = blocksIn(model, story)[0]
  const nested = { ...createParagraph(''), id: 'inner-table', type: 'table', runs: [],
    metadata: { table: createTable(1, 1) } }
  const paragraph = tableForBlock(nested).rows[0].cells[0].blocks[0]
  paragraph.runs = [createRun('Reviewed')]
  paragraph.style.align = 'center'
  tableForBlock(outer).rows[1].cells[0].blocks.push(nested)
  blocksIn(model, story).push({ ...createParagraph('Surviving paragraph'), id: 'after-table' })
  const before = { ...documentParagraphFormat(paragraph), style: { ...paragraph.style, align: 'right' } }
  setDocumentRevisionState(model, { version: 1, tracking: true, unresolved: [],
    changes: [{ id: 'archived-text', kind: 'deletion', startOffset: 8, endOffset: 8, blockId: paragraph.id,
      author: 'Text author', runs: [createRun(' text')] }],
    paragraphFormats: [{ id: 'archived-format', kind: 'formatting', blockId: paragraph.id, author: 'Format author', before }],
  })
  const studio = new OfficeStudio({ document: model, currentUserId: actor.userId })
  studio.activateDocument(model.id)
  const document = new FDocument(studio, model.id)
  try {
    const command = { id: 'doc.command.table-delete-rows', tableId: 'table',
      range: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 0 }, ...(story ? { host } : {}) }
    const point = { blockId: 'table', row: 0, col: 0, cellBlockId: 'cell-p-0', offset: 0 }
    assert.equal(document.executeCommand(command, { anchor: point, focus: point }).changed, true)
    const candidate = cloneModel(document.getModel())
    const state = () => documentRevisionState(candidate)
    const archived = state().tableDeletions[0]
    const review = readDocumentReview(candidate, actor, true).items
    assert.equal(review.find(item => item.id === 'archived-text').author, 'Text author')
    assert.equal(review.find(item => item.id === 'archived-format').scope, 'paragraphFormat')
    resolveDocumentRevisions(candidate, 'reject', { id: 'archived-text' }, actor)
    const getParagraph = block => tableForBlock(tableForBlock(block).rows[1].cells[0].blocks[1]).rows[0].cells[0].blocks[0]
    assert.equal(runText(getParagraph(state().tableDeletions[0].block).runs), 'Reviewed text')
    assert.equal(state().tableDeletions[0].paragraphFormats[0].id, 'archived-format')
    resolveDocumentRevisions(candidate, 'reject', { id: 'archived-format' }, actor)
    assert.equal(getParagraph(state().tableDeletions[0].block).style.align, 'right')
    assert.equal(blocksIn(candidate, story)[0].id, 'after-table')
    resolveDocumentRevisions(candidate, 'reject', { id: archived.id }, actor)
    assert.equal(runText(getParagraph(blocksIn(candidate, story)[0]).runs), 'Reviewed text')
    assert.equal(state().tableDeletions, undefined)
  } finally { studio.dispose() }
})

test('adjacent deleted tables retain order when the later table is restored first', () => {
  const { model } = fixture()
  const original = model.blocks[0]
  const later = { ...cloneModel(original), id: 'later-table' }
  for (const row of tableForBlock(later).rows) {
    row.id += '-later'
    for (const cell of row.cells) {
      cell.id += '-later'
      for (const block of cell.blocks) {
        block.id += '-later'
        for (const run of block.runs) run.id += '-later'
      }
    }
  }
  model.blocks.unshift({ ...createParagraph('Surviving'), id: 'survivor' })
  model.blocks.push(later)
  setDocumentRevisionState(model, { version: 1, tracking: true, changes: [], unresolved: [] })
  const studio = new OfficeStudio({ document: model, currentUserId: actor.userId })
  studio.activateDocument(model.id)
  const api = new FDocument(studio, model.id)
  try {
    for (const [blockId, cellBlockId] of [['later-table', 'cell-p-0-later'], ['table', 'cell-p-0']]) {
      const point = { blockId, row: 0, col: 0, cellBlockId, offset: 0 }
      assert.equal(api.executeCommand({ id: 'doc.command.table-delete' }, { anchor: point, focus: point }).changed, true)
    }
    const deleted = cloneModel(api.getModel())
    const [first, second] = documentRevisionState(deleted).tableDeletions
    assert.deepEqual([first.block.id, second.block.id], ['table', 'later-table'])
    resolveDocumentRevisions(deleted, 'reject', { id: second.id }, actor)
    resolveDocumentRevisions(deleted, 'reject', { id: first.id }, actor)
    assert.deepEqual(deleted.blocks.map(block => block.id), ['survivor', 'table', 'later-table'])
  } finally { studio.dispose() }
})

test('rejecting a tracked insertion of a fully covered row shortens just that vertical merge', () => {
  const { model } = fixture()
  const table = tableForBlock(model.blocks[0])
  table.rows[0].cells[0].rowSpan = 2
  table.rows[1].cells = []
  setDocumentRevisionState(model, { version: 1, tracking: true, changes: [], unresolved: [] })
  const studio = new OfficeStudio({ document: model, currentUserId: actor.userId })
  studio.activateDocument(model.id)
  const api = new FDocument(studio, model.id)
  const point = { blockId: 'table', row: 0, col: 0, cellBlockId: 'cell-p-0', offset: 0 }
  const selection = { anchor: point, focus: point }
  const live = () => tableForBlock(api.getModel().blocks[0])
  try {
    assert.equal(api.executeCommand({ id: 'doc.command.table-insert-row', row: 0, position: 'after' }, selection).changed, true)
    const change = documentRevisionState(api.getModel()).tableRows[0]
    assert.equal(live().rows[1].id, change.rowId)
    assert.equal(live().rows[1].cells.length, 0)
    assert.equal(live().rows[0].cells[0].rowSpan, 3)
    assert.equal(api.executeCommand({ id: 'doc.command.insert-text', text: 'Later ' }, selection).changed, true)
    assert.equal(live().rows.length, 4)
    studio.executeCommandSync('doc.command.resolve-revisions', { unitId: model.id, decision: 'reject', scope: { id: change.id } })
    assert.deepEqual(live().rows.map(row => row.id), ['row-0', 'row-1', 'row-2'])
    assert.equal(live().rows[0].cells[0].rowSpan, 2)
    assert.equal(runText(live().rows[0].cells[0].blocks[0].runs), 'Later Original')
    studio.undo('document', model.id)
    assert.equal(live().rows[1].id, change.rowId)
    assert.equal(live().rows[0].cells[0].rowSpan, 3)
  } finally { studio.dispose() }
})

test('deleting one merge continuation archives its own blocks and restores the stable row order', () => {
  const { model } = fixture()
  const table = tableForBlock(model.blocks[0]), anchor = table.rows[0].cells[0]
  anchor.rowSpan = 3
  table.rows[1].cells = []
  table.rows[2].cells = []
  const archivedBlock = { ...createParagraph('Continuation to restore'), id: 'continuation-archived' }
  const retainedBlock = { ...createParagraph('Current continuation'), id: 'continuation-live' }
  anchor.style.nativeContinuationContent = {
    1: { version: 1, rowId: 'row-1', ownerCellId: anchor.id, colSpan: 1, blocks: [archivedBlock] },
    2: { version: 1, rowId: 'row-2', ownerCellId: anchor.id, colSpan: 1, blocks: [retainedBlock] },
  }
  setDocumentRevisionState(model, { version: 1, tracking: true, changes: [], unresolved: [] })
  const studio = new OfficeStudio({ document: model, currentUserId: actor.userId })
  studio.activateDocument(model.id)
  const api = new FDocument(studio, model.id)
  const point = { blockId: 'table', row: 0, col: 0, cellBlockId: 'cell-p-0', offset: 0 }
  const selection = { anchor: point, focus: point }
  const live = () => tableForBlock(api.getModel().blocks[0])
  try {
    assert.equal(api.executeCommand({ id: 'doc.command.table-delete-rows', tableId: 'table',
      range: { startRow: 1, endRow: 1, startColumn: 0, endColumn: 0 } }, selection).changed, true)
    const change = documentRevisionState(api.getModel()).tableRows[0]
    assert.equal(change.kind, 'deletion')
    assert.equal(change.beforeRowId, 'row-2')
    assert.equal(change.row.cells.length, 0)
    assert.equal(change.continuations[0].content.blocks[0].id, 'continuation-archived')
    assert.equal(live().rows[0].cells[0].rowSpan, 2)
    const liveContinuation = live().rows[0].cells[0].style.nativeContinuationContent
    assert.equal(liveContinuation[1].blocks[0].id, retainedBlock.id)
    const preview = createDocumentRevisionPreview(api.getModel(), 'original')
    assert.equal(tableForBlock(preview.blocks[0]).rows.length, 3)
    assert.equal(live().rows.length, 2)
    studio.executeCommandSync('doc.command.resolve-revisions', { unitId: model.id, decision: 'reject', scope: { id: change.id } })
    const restored = live().rows[0].cells[0]
    assert.deepEqual(live().rows.map(row => row.id), ['row-0', 'row-1', 'row-2'])
    assert.equal(restored.rowSpan, 3)
    assert.equal(restored.style.nativeContinuationContent[1].blocks[0].id, archivedBlock.id)
    assert.equal(restored.style.nativeContinuationContent[2].blocks[0].id, retainedBlock.id)
    studio.undo('document', model.id)
    assert.equal(live().rows.length, 2)
    assert.equal(live().rows[0].cells[0].style.nativeContinuationContent[1].rowId, 'row-2')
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

test('tracked deletion promotes the next physical merge cell and rejecting restores independent bodies', () => {
  const { model } = fixture()
  const table = tableForBlock(model.blocks[0]), first = table.rows[0].cells[0]
  const second = table.rows[1].cells.pop().blocks[0], third = table.rows[2].cells.pop().blocks[0]
  first.rowSpan = 3
  first.style.nativeContinuationContent = {
    1: { version: 1, ownerCellId: first.id, rowId: 'row-1', colSpan: 1, blocks: [second] },
    2: { version: 1, ownerCellId: first.id, rowId: 'row-2', colSpan: 1, blocks: [third] },
  }
  setDocumentRevisionState(model, { version: 1, tracking: true, changes: [], unresolved: [] })
  const studio = new OfficeStudio({ document: model, currentUserId: actor.userId })
  studio.activateDocument(model.id)
  const api = new FDocument(studio, model.id)
  const point = { blockId: 'table', row: 0, col: 0, cellBlockId: 'cell-p-0', offset: 0 }
  const live = () => tableForBlock(api.getModel().blocks[0])
  try {
    assert.equal(api.executeCommand({ id: 'doc.command.table-delete-rows' }, { anchor: point, focus: point }).changed, true)
    const change = documentRevisionState(api.getModel()).tableRows[0]
    assert.deepEqual(change.mergeRestarts, [first.id])
    assert.equal(change.row.cells[0].blocks[0].id, 'cell-p-0')
    assert.equal(live().rows[0].cells[0].blocks[0].id, 'cell-p-1')
    assert.equal(live().rows[0].cells[0].style.nativeContinuationContent[1].blocks[0].id, 'cell-p-2')
    const accepted = cloneModel(api.getModel())
    resolveDocumentRevisions(accepted, 'accept', { id: change.id }, actor)
    assert.equal(tableForBlock(accepted.blocks[0]).rows[0].cells[0].blocks[0].id, 'cell-p-1')
    assert.equal(documentRevisionState(accepted).tableRows, undefined)
    studio.executeCommandSync('doc.command.resolve-revisions', { unitId: model.id, decision: 'reject', scope: { id: change.id } })
    const restored = live().rows[0].cells[0]
    assert.equal(restored.rowSpan, 3)
    assert.equal(restored.blocks[0].id, 'cell-p-0')
    assert.equal(restored.style.nativeContinuationContent[1].blocks[0].id, 'cell-p-1')
    assert.equal(restored.style.nativeContinuationContent[2].blocks[0].id, 'cell-p-2')
    studio.undo('document', model.id)
    assert.deepEqual(live().rows.map(row => row.id), ['row-1', 'row-2'])
    assert.equal(live().rows[0].cells[0].blocks[0].id, 'cell-p-1')
  } finally { studio.dispose() }
})

test('a completely archived merge still supports independent out-of-order row decisions', () => {
  const { model } = fixture()
  const table = tableForBlock(model.blocks[0]), first = table.rows[0].cells[0]
  const second = table.rows[1].cells.pop().blocks[0]
  first.rowSpan = 2
  first.style.nativeContinuationContent = { 1: { version: 1, ownerCellId: first.id, rowId: 'row-1', colSpan: 1, blocks: [second] } }
  setDocumentRevisionState(model, { version: 1, tracking: true, changes: [], unresolved: [] })
  const studio = new OfficeStudio({ document: model, currentUserId: actor.userId })
  studio.activateDocument(model.id)
  const api = new FDocument(studio, model.id)
  const point = { blockId: 'table', row: 0, col: 0, cellBlockId: 'cell-p-0', offset: 0 }
  try {
    assert.equal(api.executeCommand({ id: 'doc.command.table-delete-rows', tableId: 'table',
      range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 0 } }, { anchor: point, focus: point }).changed, true)
    const deleted = api.getModel(), [start, continuation] = documentRevisionState(deleted).tableRows
    assert.deepEqual(start.mergeRestarts, [first.id])
    assert.equal(continuation.continuations[0].detached, true)
    assert.deepEqual(tableForBlock(deleted.blocks[0]).rows.map(row => row.id), ['row-2'])

    const acceptedStart = cloneModel(deleted)
    resolveDocumentRevisions(acceptedStart, 'accept', { id: start.id }, actor)
    resolveDocumentRevisions(acceptedStart, 'reject', { id: continuation.id }, actor)
    const surviving = tableForBlock(acceptedStart.blocks[0]).rows[0].cells[0]
    assert.equal(surviving.rowSpan, 1)
    assert.equal(surviving.blocks[0].id, 'cell-p-1')

    const rejected = cloneModel(deleted)
    resolveDocumentRevisions(rejected, 'reject', { id: continuation.id }, actor)
    assert.equal(documentRevisionState(rejected).tableRows[0].beforeRowId, 'row-1')
    resolveDocumentRevisions(rejected, 'reject', { id: start.id }, actor)
    const restored = tableForBlock(rejected.blocks[0]).rows[0].cells[0]
    assert.equal(restored.rowSpan, 2)
    assert.equal(restored.blocks[0].id, 'cell-p-0')
    assert.equal(restored.style.nativeContinuationContent[1].blocks[0].id, 'cell-p-1')
  } finally { studio.dispose() }
})

test('tracked row deletion retains an independently authored paragraph format', () => {
  const { model } = fixture()
  const table = tableForBlock(model.blocks[0]), paragraph = table.rows[1].cells[0].blocks[0]
  const before = documentParagraphFormat(paragraph)
  paragraph.style.align = 'right'
  setDocumentRevisionState(model, { version: 1, tracking: true, changes: [], unresolved: [], paragraphFormats: [
    { id: 'format-review', kind: 'formatting', blockId: paragraph.id, author: 'Previous author', before },
  ] })
  const studio = new OfficeStudio({ document: model, currentUserId: actor.userId })
  studio.activateDocument(model.id)
  const api = new FDocument(studio, model.id)
  const point = { blockId: 'table', row: 1, col: 0, cellBlockId: paragraph.id, offset: 0 }
  try {
    assert.equal(api.executeCommand({ id: 'doc.command.table-delete-rows' }, { anchor: point, focus: point }).changed, true)
    const deleted = api.getModel(), state = documentRevisionState(deleted), row = state.tableRows[0]
    assert.equal(state.paragraphFormats, undefined)
    assert.equal(row.paragraphFormats[0].author, 'Previous author')
    assert.equal(readDocumentReview(deleted, actor, true).items.find(item => item.id === 'format-review').scope, 'paragraphFormat')

    const formatFirst = cloneModel(deleted)
    resolveDocumentRevisions(formatFirst, 'reject', { id: 'format-review' }, actor)
    resolveDocumentRevisions(formatFirst, 'reject', { id: row.id }, actor)
    const formatted = tableForBlock(formatFirst.blocks[0]).rows[1].cells[0].blocks[0]
    assert.equal(formatted.style.align, before.style.align)

    const rowFirst = cloneModel(deleted)
    resolveDocumentRevisions(rowFirst, 'reject', { id: row.id }, actor)
    assert.equal(documentRevisionState(rowFirst).paragraphFormats[0].id, 'format-review')
    resolveDocumentRevisions(rowFirst, 'reject', { id: 'format-review' }, actor)
    assert.equal(tableForBlock(rowFirst.blocks[0]).rows[1].cells[0].blocks[0].style.align, before.style.align)
  } finally { studio.dispose() }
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

test('independently tracked grid, row and cell properties preserve later content and undo to their previous values', () => {
  const { model } = fixture()
  const initial = tableForBlock(model.blocks[0])
  initial.columnWidths = [120]
  initial.style = { ...initial.style, width: 120, layout: 'fixed' }
  initial.rows[0].height = 30
  initial.rows[0].heightRule = 'atLeast'
  initial.rows[0].cells[0].style.fill = '#ffffff'
  setDocumentRevisionState(model, { version: 1, tracking: true, changes: [], unresolved: [] })
  const studio = new OfficeStudio({ document: model, currentUserId: actor.userId })
  studio.activateDocument(model.id)
  const api = new FDocument(studio, model.id)
  const point = { blockId: 'table', row: 0, col: 0, cellBlockId: 'cell-p-0', offset: 0 }
  const selection = { anchor: point, focus: point }
  const table = () => tableForBlock(api.getModel().blocks[0])
  try {
    for (const command of [
      { id: 'doc.command.table-resize-row', height: 48, heightRule: 'exact', allowSplit: false },
      { id: 'doc.command.table-resize-column', width: 168 },
      { id: 'doc.command.table-set-background', color: '#ffff00', scope: 'selection' },
    ]) assert.equal(api.executeCommand(command, selection).changed, true)
    const changes = new Map(documentRevisionState(api.getModel()).tableFormats.map(change => [change.scope, change]))
    assert.deepEqual([...changes.keys()], ['row', 'grid', 'cell'])
    assert.equal(changes.get('row').rowId, 'row-0')
    assert.equal(changes.get('row').before.height, 30)
    assert.deepEqual(changes.get('grid').before.columnWidths, [120])
    assert.equal(changes.get('cell').before.fill, '#ffffff')
    assert.equal(studio.editor.history.units[model.id].undo.length, 3)
    studio.undo('document', model.id)
    assert.equal(table().rows[0].cells[0].style.fill, '#ffffff')
    studio.redo('document', model.id)
    assert.equal(table().rows[0].cells[0].style.fill, '#ffff00')
    assert.equal(api.executeCommand({ id: 'doc.command.insert-text', text: 'Later ' }, selection).changed, true)
    const reject = scope => studio.executeCommandSync('doc.command.resolve-revisions', { unitId: model.id, decision: 'reject', scope })
    reject({ id: changes.get('cell').id })
    assert.equal(table().rows[0].cells[0].style.fill, '#ffffff')
    assert.equal(runText(table().rows[0].cells[0].blocks[0].runs), 'Later Original')
    assert.equal(table().rows[0].height, 48)
    assert.deepEqual(table().columnWidths, [168])
    reject({ id: changes.get('row').id })
    reject({ id: changes.get('grid').id })
    assert.equal(table().rows[0].height, 30)
    assert.deepEqual(table().columnWidths, [120])
    assert.equal(table().style.width, 120)
  } finally { studio.dispose() }
})

for (const story of [false, true]) test('native table property scopes require actual owner references, preserve authors and restore independently (story=' + story + ')', () => {
  const { model, native } = fixture(story)
  const block = blocksIn(model, story)[0], ref = block.metadata.sourceRefs[0], table = tableForBlock(block)
  const source = block.metadata.source.details.nativeTableProperties
  table.columnWidths = [160]
  table.rows[0].height = 60
  table.rows[0].heightRule = 'exact'
  table.rows[0].cells[0].style.fill = '#abcdef'
  const wrapped = (id, before, after, prior) => ({
    version: 1, sourceId: id, author: 'Table reviewer', sourceAuthorId: 'native-table',
    prior, properties: { before, after },
  })
  const grid = wrapped('11', [{ name: 'w:gridCol' }], [{ name: 'w:gridCol' }], { columnWidthsTwips: [1800] })
  const row = wrapped('12', [{ name: 'w:trHeight' }], [{ name: 'w:trHeight' }], { style: { heightTwips: 675, heightRule: 'atLeast' } })
  const cell = wrapped('13', [{ name: 'w:shd' }], [{ name: 'w:shd' }], { style: { backgroundColor: '#ffff00' } })
  source.gridFormatRevision = grid
  source.rows[0] = { formatRevision: row, cells: [{ columnIndex: 0, sourceCell: 0, formatRevision: cell }] }
  const nativeRecord = (scope, proof, nodeId) => ({ id: scope, kind: 'formatting', scope, sourceId: proof.sourceId,
    author: proof.author, properties: proof.properties, sourceRefs: [{ ...ref, nodeId }] })
  native.revisions = [nativeRecord('table_grid', grid, ref.nodeId), nativeRecord('table_row', row, ref.nodeId + '/row/0/cell/0'),
    nativeRecord('table_cell', cell, ref.nodeId + '/row/0/cell/0')]
  applyImportedDocumentRevisions(model, native, normalize)
  assert.deepEqual(documentRevisionState(model).unresolved, [])
  assert.deepEqual(documentRevisionState(model).tableFormats.map(change => [change.scope, change.sourceAuthorId]),
    [['grid', 'native-table'], ['row', 'native-table'], ['cell', 'native-table']])
  assert.deepEqual(readDocumentReview(model, actor, true).items.map(item => item.text), ['表格列宽', '表格行属性', '单元格属性'])
  resolveDocumentRevisions(model, 'reject', { id: 'table_cell' }, actor)
  const current = () => tableForBlock(blocksIn(model, story)[0])
  assert.equal(current().rows[0].cells[0].style.fill, '#ffff00')
  assert.equal(current().rows[0].height, 60)
  resolveDocumentRevisions(model, 'reject', { id: 'table_row' }, actor)
  resolveDocumentRevisions(model, 'reject', { id: 'table_grid' }, actor)
  assert.equal(current().rows[0].height, 45)
  assert.deepEqual(current().columnWidths, [120])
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

// ONLYOFFICE sdkjs 9d213886: Document revision decisions and Table selection
// locks include affected content; our public paragraph rules must also apply
// inside row/cell/grid formatting revisions, including nested cell content.
for (const story of [false, true]) for (const scope of ['table', 'grid', 'row', 'cell']) {
  test(`table format review respects nested paragraph edit denials (story=${story}, scope=${scope})`, () => {
    const { model } = fixture(story), table = tableForBlock(blocksIn(model, story)[0])
    const nestedTable = createTable(1, 1)
    nestedTable.rows[0].cells[0].blocks = [{ ...createParagraph('Protected nested text'), id: 'nested-protected' }]
    table.rows[0].cells[0].blocks.push({ ...createParagraph(''), id: 'nested-table', type: 'table', runs: [], metadata: { table: nestedTable } })
    const change = { id: 'format-permission', kind: 'formatting', author: 'Reviewer', tableId: 'table', scope,
      before: scope === 'grid' ? { columnWidths: [120] } : scope === 'row' ? { height: 24, heightRule: 'atLeast' } : {},
      ...(scope === 'row' || scope === 'cell' ? { rowId: 'row-0' } : {}),
      ...(scope === 'cell' ? { cellId: table.rows[0].cells[0].id } : {}) }
    setDocumentRevisionState(model, { version: 1, tracking: false, changes: [], unresolved: [], tableFormats: [change] })
    model.permissionRules = [{ id: 'deny-nested', scope: 'paragraph', action: 'edit', effect: 'deny', userIds: [actor.userId], targetId: 'nested-protected' }]
    const before = cloneModel(model)
    const review = readDocumentReview(model, actor, true)
    assert.equal(review.items.find(item => item.id === change.id).editable, false)
    for (const decision of ['accept', 'reject']) assert.throws(() => resolveDocumentRevisions(model, decision, { id: change.id }, actor), /permission denied/)
    assert.deepEqual(model, before)
    model.permissionRules = []
    assert.equal(readDocumentReview(model, actor, true).items.find(item => item.id === change.id).editable, true)
    assert.doesNotThrow(() => resolveDocumentRevisions(model, 'accept', { id: change.id }, actor))
  })
}


for (const wrappingStyle of ['inline', 'wrapSquare', 'wrapTopAndBottom', 'behindText', 'inFrontOfText'])
test(`an embedded ${wrappingStyle} picture stays with its deleted row through preview, undo and review`, () => {
  const { model } = fixture()
  const picture = createRun('')
  const image = { src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==',
    width: 45, height: 30, alt: 'row picture', wrappingStyle,
    ...(wrappingStyle === 'inline' ? {} : { layer: 17, positionH: { relativeFrom: 1, posOffset: -3 },
      positionV: { relativeFrom: 1, posOffset: 8 }, distances: { left: 2, top: 3, right: 5, bottom: 6 } }) }
  setDocumentImageAtom(picture, 'row-picture', image)
  tableForBlock(model.blocks[0]).rows[1].cells[0].blocks[0].runs.push(picture)
  setDocumentRevisionState(model, { version: 1, tracking: true, changes: [], unresolved: [] })
  const studio = new OfficeStudio({ document: model, currentUserId: actor.userId })
  studio.activateDocument(model.id)
  const api = new FDocument(studio, model.id)
  const owner = value => tableForBlock(value.blocks[0]).rows.find(row => row.id === 'row-1')
  const atom = row => documentImageAtom(row.cells[0].blocks[0].runs.at(-1))
  try {
    const point = { blockId: 'table', row: 1, col: 0, cellBlockId: 'cell-p-1', offset: 0 }
    assert.equal(api.executeCommand({ id: 'doc.command.table-delete-rows' }, { anchor: point, focus: point }).changed, true)
    assert.equal(studio.editor.history.units[model.id].undo.length, 1)
    const edited = api.getModel(), [change] = documentRevisionState(edited).tableRows
    assert.equal(owner(edited), undefined)
    assert.deepEqual(atom(change.row), documentImageAtom(picture))
    assert.deepEqual(atom(owner(createDocumentRevisionPreview(edited, 'original'))).image, image)
    studio.undo('document', model.id)
    assert.equal(atom(owner(api.getModel())).runId, picture.id)
    studio.redo('document', model.id)
    const accepted = cloneModel(api.getModel()), rejected = cloneModel(accepted)
    resolveDocumentRevisions(accepted, 'accept', { id: change.id }, actor)
    assert.equal(owner(accepted), undefined)
    assert.equal(documentRevisionState(accepted).tableRows?.length ?? 0, 0)
    resolveDocumentRevisions(rejected, 'reject', { id: change.id }, actor)
    assert.deepEqual(atom(owner(rejected)), documentImageAtom(picture))
    const duplicate = cloneModel(api.getModel())
    tableForBlock(duplicate.blocks[0]).rows[0].cells[0].blocks[0].runs.push(cloneModel(picture))
    assert.throws(() => resolveDocumentRevisions(duplicate, 'reject', { id: change.id }, actor))
  } finally { studio.dispose() }
})


test('review restores the exact tab run in a deleted row without spreading its leader', () => {
  const { model } = fixture()
  const aligned = createRun('\t'), ordinary = createRun('\t')
  const declaration = { alignment: 2, relativeTo: 'indent', leader: 2 }
  aligned.metadata = { ...aligned.metadata, univerTextStyle: { positionedTab: declaration } }
  const owner = value => tableForBlock(value.blocks[0]).rows.find(row => row.id === 'row-1')
  owner(model).cells[0].blocks[0].runs = [createRun('A😀'), aligned, ordinary, createRun('B')]
  const assertRuns = row => {
    const runs = row.cells[0].blocks[0].runs
    assert.equal(runs.map(run => run.text).join(''), 'A😀\t\tB')
    assert.deepEqual(runs.find(run => run.id === aligned.id).metadata.univerTextStyle.positionedTab, declaration)
    assert.equal(runs.find(run => run.id === ordinary.id).metadata?.univerTextStyle?.positionedTab, undefined)
  }
  setDocumentRevisionState(model, { version: 1, tracking: true, changes: [], unresolved: [] })
  const studio = new OfficeStudio({ document: model, currentUserId: actor.userId })
  studio.activateDocument(model.id)
  const api = new FDocument(studio, model.id)
  try {
    const point = { blockId: 'table', row: 1, col: 0, cellBlockId: 'cell-p-1', offset: 0 }
    assert.equal(api.executeCommand({ id: 'doc.command.table-delete-rows' }, { anchor: point, focus: point }).changed, true)
    const edited = api.getModel(), [change] = documentRevisionState(edited).tableRows
    assertRuns(change.row)
    assertRuns(owner(createDocumentRevisionPreview(edited, 'original')))
    const rejected = cloneModel(edited)
    resolveDocumentRevisions(rejected, 'reject', { id: change.id }, actor)
    assertRuns(owner(rejected))
    studio.undo('document', model.id)
    assertRuns(owner(api.getModel()))
  } finally { studio.dispose() }
})


function archivedTablePicture(id, wrappingStyle = 'inline') {
  const run = createRun('')
  setDocumentImageAtom(run, id, {
    src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==',
    width: 40, height: 30, alt: id, wrappingStyle,
    ...(wrappingStyle === 'wrapSquare' ? { wrapSide: 'largest', layer: 20, positionV: { relativeFrom: 1, posOffset: 12 } } : {}),
  })
  return run
}

for (const story of [false, true]) test(`whole-table images follow the chosen physical row and retain their host (story=${story})`, () => {
  const { model } = fixture(story)
  const blocks = blocksIn(model, story), table = tableForBlock(blocks[0])
  blocks.push({ ...createParagraph('Survivor'), id: 'after-table' })
  const first = archivedTablePicture('first-picture'), last = archivedTablePicture('last-picture', 'wrapSquare')
  table.rows[0].cells[0].blocks[0].runs.push(first)
  table.rows[2].cells[0].blocks[0].runs = [last]
  const atom = row => documentImageAtom(row.cells[0].blocks[0].runs.at(-1))
  const rows = value => tableForBlock(blocksIn(value, story)[0]).rows
  setDocumentRevisionState(model, { version: 1, tracking: true, changes: [], unresolved: [] })
  const studio = new OfficeStudio({ document: model, currentUserId: actor.userId })
  studio.activateDocument(model.id)
  const api = new FDocument(studio, model.id)
  const point = { blockId: 'table', row: 0, col: 0, cellBlockId: 'cell-p-0', offset: 0 }
  try {
    const command = story ? { id: 'doc.command.table-delete-rows', tableId: 'table', host,
      range: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 0 } } : { id: 'doc.command.table-delete' }
    assert.equal(api.executeCommand(command, { anchor: point, focus: point }).changed, true)
    const changed = api.getModel(), [entry] = documentRevisionState(changed).tableDeletions
    assert.deepEqual(atom(tableForBlock(entry.block).rows[0]), documentImageAtom(first))
    assert.deepEqual(atom(rows(createDocumentRevisionPreview(changed, 'original'))[2]), documentImageAtom(last))
    assert.equal(atom(rows(createDocumentRevisionPreview(changed, 'markup'))[2]).imageId, 'last-picture')
    assert.equal(blocksIn(createDocumentRevisionPreview(changed, 'final'), story)[0].id, 'after-table')
    assert.equal(studio.editor.history.units[model.id].undo.length, 1)
    studio.undo('document', model.id)
    assert.deepEqual(atom(rows(api.getModel())[2]), documentImageAtom(last))
    studio.redo('document', model.id)
    const restored = cloneModel(api.getModel()), accepted = cloneModel(restored), partial = cloneModel(restored)
    resolveDocumentRevisions(restored, 'reject', { id: entry.id }, actor)
    assert.deepEqual(atom(rows(restored)[0]), documentImageAtom(first))
    assert.deepEqual(atom(rows(restored)[2]), documentImageAtom(last))
    resolveDocumentRevisions(accepted, 'accept', { id: entry.id }, actor)
    assert.equal(documentRevisionState(accepted).tableDeletions, undefined)
    assert.equal(blocksIn(accepted, story)[0].id, 'after-table')
    resolveDocumentRevisions(partial, 'reject', { id: entry.id + '/row/row-0' }, actor)
    assert.equal(rows(partial).length, 1)
    assert.deepEqual(atom(rows(partial)[0]), documentImageAtom(first))
    const pending = documentRevisionState(partial).tableRows.find(row => row.rowId === 'row-2')
    assert.deepEqual(atom(pending.row), documentImageAtom(last))
    resolveDocumentRevisions(partial, 'reject', { id: pending.id }, actor)
    assert.deepEqual(atom(rows(partial).at(-1)), documentImageAtom(last))
    for (const kind of ['image', 'run', 'group']) {
      const conflict = cloneModel(api.getModel())
      if (kind === 'image') conflict.blocks[0].runs.push(archivedTablePicture('last-picture'))
      if (kind === 'run') conflict.blocks[0].runs.push({ ...createRun('occupied'), id: last.id })
      if (kind === 'group') conflict.drawingState = { groups: [{ id: 'retained', members: [{ kind: 'image', id: 'last-picture' }] }] }
      const original = cloneModel(conflict)
      assert.throws(() => createDocumentRevisionPreview(conflict, 'original'), /冲突|组合/)
      assert.throws(() => resolveDocumentRevisions(conflict, 'reject', { id: entry.id }, actor), /冲突|组合/)
      assert.deepEqual(conflict, original)
    }
  } finally { studio.dispose() }
})


test('archived pictures may border field results but cannot belong to local or multi-paragraph caches', () => {
  const left = createParagraph('A😀'), right = createParagraph('2026')
  left.runs.push(archivedTablePicture('before-date'))
  right.runs.push(archivedTablePicture('after-date'))
  const date = { id: 'archived-date', field: 'DATE', instruction: 'DATE', startOffset: 0, endOffset: 4, locked: true }
  right.metadata.documentTextFields = { version: 1, fields: [date] }
  assert.doesNotThrow(() => assertDocumentArchivedTableContent([left, right], true))
  date.endOffset = 5
  assert.throws(() => assertDocumentArchivedTableContent([left, right], true), /图片不能位于字段结果内/)
  delete right.metadata.documentTextFields
  left.metadata.documentTextFields = { version: 1, fields: [{ ...date, startOffset: 3, endBlockId: right.id, endOffset: 4 }] }
  assert.throws(() => assertDocumentArchivedTableContent([left, right], true), /图片不能位于字段结果内/)
  left.metadata.documentTextFields.fields[0].startOffset = 4
  assert.doesNotThrow(() => assertDocumentArchivedTableContent([left, right], true))
})


for (const story of [false, true]) for (const whole of [false, true]) {
  test(`archived text revisions border an independent picture (story=${story}, whole=${whole})`, () => {
    const { model } = fixture(story)
    const blocks = blocksIn(model, story)
    blocks.push({ ...createParagraph('Next'), id: 'after-table' })
    const picture = archivedTablePicture('bordered')
    const paragraph = value => tableForBlock(blocksIn(value, story)[0]).rows[1].cells[0].blocks[0]
    const block = paragraph(model)
    block.runs = [createRun('A😀'), picture, createRun('B')]
    const prior = { id: 'prior', kind: 'deletion', blockId: block.id, author: 'Earlier', startOffset: 3, endOffset: 3,
      runs: [createRun('old')] }
    const later = { id: 'later', kind: 'insertion', blockId: block.id, author: 'Later', startOffset: 4, endOffset: 5 }
    setDocumentRevisionState(model, { version: 1, tracking: true, changes: [prior, later], unresolved: [] })
    const studio = new OfficeStudio({ document: model, currentUserId: actor.userId })
    studio.activateDocument(model.id)
    const api = new FDocument(studio, model.id)
    try {
      const point = { blockId: 'table', row: 1, col: 0, cellBlockId: block.id, offset: 0 }
      const command = { id: 'doc.command.table-delete-rows', tableId: 'table', ...(story ? { host } : {}),
        range: { startRow: whole ? 0 : 1, endRow: whole ? 2 : 1, startColumn: 0, endColumn: 0 } }
      assert.equal(api.executeCommand(command, { anchor: point, focus: point }).changed, true)
      const candidate = cloneModel(api.getModel()), state = documentRevisionState(candidate)
      const archive = whole ? state.tableDeletions[0] : state.tableRows[0]
      assert.deepEqual((whole ? archive.changes : archive.children).map(child => child.id), ['prior', 'later'])
      const inspect = (value, expected) => {
        const runs = paragraph(value).runs
        assert.equal(runText(runs), expected)
        assert.deepEqual(runs.map(documentImageAtom).filter(Boolean), [documentImageAtom(picture)])
      }
      inspect(createDocumentRevisionPreview(candidate, 'original'), 'A😀old\uFFFC')
      inspect(createDocumentRevisionPreview(candidate, 'markup'), 'A😀old\uFFFCB')
      resolveDocumentRevisions(candidate, 'reject', { id: prior.id }, actor)
      resolveDocumentRevisions(candidate, 'reject', { id: archive.id }, actor)
      inspect(candidate, 'A😀old\uFFFCB')
      assert.equal(documentRevisionState(candidate).changes.find(item => item.id === later.id).startOffset, 7)
      resolveDocumentRevisions(candidate, 'reject', { id: later.id }, actor)
      inspect(candidate, 'A😀old\uFFFC')
    } finally { studio.dispose() }
  })
}

test('a text child cannot absorb a retained drawing, restore a second drawing or split a surrogate', () => {
  const picture = archivedTablePicture('retained')
  const block = { ...createParagraph(''), runs: [createRun('😀'), picture, createRun('!')] }
  const validate = child => validateArchivedTableTextChildren({ id: 'archive', kind: 'deletion', author: '', block,
    beforeBlockId: '', children: [{ id: 'edit', author: '', blockId: block.id, ...child }] })
  assert.throws(() => validate({ kind: 'insertion', startOffset: 2, endOffset: 4 }))
  assert.throws(() => validate({ kind: 'insertion', startOffset: 1, endOffset: 2 }))
  assert.throws(() => validate({ kind: 'deletion', startOffset: 2, endOffset: 2, runs: [picture] }))
  validate({ kind: 'insertion', startOffset: 3, endOffset: 4 })
})
