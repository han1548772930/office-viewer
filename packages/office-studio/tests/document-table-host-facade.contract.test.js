import { bindDocumentTableViewport, getDocumentTableHorizontalViewport } from '../src/api/document-table-ui-commands.ts'
// Deferred DOC-06/DOC-13/14/16/17 block-host, Facade and transaction drafts.
// Product modules and these assertions have not been executed in this phase.
import assert from 'node:assert/strict'
import { onTestFinished, test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { FDocument } from '../src/api/facade.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { documentSegmentIdForHost } from '../src/api/document-segments.ts'
import { FDocumentTable } from '../src/api/document-tables.ts'
import { documentTableApiScope, documentTableApiSelection } from '../src/api/document-table-scope.ts'
import { createParagraph, createRun, createTable, findDocumentBlock, tableForBlock, textTargets } from '../src/features/document/model/document-model.ts'
import { documentBlockHostId, documentStoredBlockHosts } from '../src/features/document/model/document-block-host.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { defaultDocumentCalloutConfig, defaultDocumentCodeConfig } from '../src/features/document/model/document-structural-blocks.ts'
import { setDocumentTextFields } from '../src/features/document/model/document-text-fields.ts'
import { DOCUMENT_BODY_TOKENS as BODY } from '../src/api/document-body-types.ts'
import { EMPTY_SECTION_HEADER_FOOTER } from '../src/features/document/services/section-header-footer.ts'
import { applyDocumentBlockHostModel, documentModelForBlockHost } from '../src/features/document/services/document-block-host.ts'
import { createSheetWatermark } from '../src/features/sheet-watermark/sheet-watermark-model.ts'

const stories = ['header', 'footer', 'firstPageHeader', 'firstPageFooter', 'evenPageHeader', 'evenPageFooter']
const hostCases = [
  ...stories.map(story => [story, { kind: 'story', sectionId: 'first', story }]),
  ...['footnote', 'endnote'].map(noteKind => [noteKind, { kind: 'note', noteKind, noteId: noteKind + '-note' }]),
  ...['footnote', 'endnote'].flatMap(noteKind => ['separator', 'continuationSeparator', 'continuationNotice']
    .map(decoration => [noteKind + '-' + decoration, { kind: 'noteDecoration', noteKind, decoration }])),
]
const paragraph = (id, text = '') => ({ ...createParagraph(text), id })
const rect = (startRow, startColumn, endRow = startRow, endColumn = startColumn) => ({ startRow, endRow, startColumn, endColumn })
const caret = blockId => ({ anchor: { blockId, offset: 0 }, focus: { blockId, offset: 0 } })
const undoCount = (studio, document) => studio.editor.history.units[document.id]?.undo.length ?? 0
function tableBlock(id = 'table', rows = 3, columns = 3) {
  const table = createTable(rows, columns)
  table.columnWidths = Array.from({ length: columns }, () => 80)
  for (const [r, row] of table.rows.entries()) {
    row.id = id + '-row-' + r
    for (const [c, cell] of row.cells.entries()) {
      cell.id = id + '-cell-' + r + '-' + c
      cell.blocks = [paragraph(id + '-p-' + r + '-' + c, r + ',' + c)]
    }
  }
  return { ...paragraph(id), type: 'table', runs: [], metadata: { table } }
}
function decorated(type, id, children) {
  return { ...paragraph(id), type, runs: [], children,
    ...(type === 'callout' ? { callout: defaultDocumentCalloutConfig() } : {}),
    ...(type === 'code' ? { code: defaultDocumentCodeConfig() } : {}) }
}
function columns(id, children) {
  return { ...paragraph(id), type: 'columns', runs: [], columns: { version: 1, layout: 'fixed', responsive: 'stack', gap: 12,
    columns: [{ id: id + '-a', widthRatio: 1, blocks: children }, { id: id + '-b', widthRatio: 1, blocks: [paragraph(id + '-empty')] }] } }
}
function putHost(model, host, blocks) {
  const projected = projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] })
  if (host.kind === 'story') {
    const section = model.sectionHeaderFooters?.[host.sectionId] ?? { ...EMPTY_SECTION_HEADER_FOOTER }
    model.sectionHeaderFooters = { ...model.sectionHeaderFooters, [host.sectionId]: { ...section, [host.story]: projected.text,
      storyContent: { ...section.storyContent, [host.story]: projected.content } } }
  } else if (host.kind === 'note') {
    const property = host.noteKind === 'footnote' ? 'footnotes' : 'endnotes'
    const reference = createRun(''); reference.metadata = { note: { type: host.noteKind, noteId: host.noteId } }
    model.blocks[0].runs.push(reference)
    model[property] = { ...model[property], [host.noteId]: { id: host.noteId, text: projected.displayText,
      referenceBlockId: model.blocks[0].id, referenceRunId: reference.id, content: projected.content } }
  } else model.noteSettings = { ...model.noteSettings, [host.noteKind]: { ...model.noteSettings?.[host.noteKind], [host.decoration]: projected.content } }
}
function fixture(host = hostCases[0][1]) {
  const model = createBlankDocument(); model.id = 'table-host-facade'; model.name = 'Host table contracts'
  model.blocks = [paragraph('body', 'Body remains'), tableBlock('body-table', 1, 1),
    { ...paragraph('second'), type: 'sectionBreak', runs: [], sectionBreak: { type: 'nextPage' } }, paragraph('tail', 'Tail remains')]
  putHost(model, { kind: 'story', sectionId: 'first', story: 'header' }, [paragraph('header-peer', 'Header peer')])
  putHost(model, { kind: 'story', sectionId: 'first', story: 'footer' }, [paragraph('footer-peer', 'Footer peer')])
  putHost(model, host, [paragraph('host-before', 'Host😀'), tableBlock(), paragraph('host-after', 'After')])
  return model
}
function open(t, model) {
  const studio = new OfficeStudio({ document: cloneModel(model), currentUserId: 'editor' })
  studio.activateDocument(model.id); onTestFinished(() => studio.dispose())
  return { studio, document: new FDocument(studio, model.id) }
}
function peers(model, host) {
  return documentStoredBlockHosts(model).filter(entry => documentBlockHostId(entry.host) !== documentBlockHostId(host))
    .map(entry => [documentBlockHostId(entry.host), cloneModel(entry.blocks)])
}
const persistent = model => { const result = cloneModel(model); delete result.modified; return result }

test.each([['body', undefined], ['header', hostCases[0][1]]])('%s move-to-offset consumes public table delimiters and preserves one transaction', (label, host, t) => {
  const model = fixture(), blocks = [paragraph('move-before', 'Before😀'), tableBlock('source', 1, 1),
    paragraph('move-middle', 'Middle'), tableBlock('destination', 2, 2), paragraph('move-after', 'After')]
  if (host) putHost(model, host, blocks); else model.blocks = blocks
  const { studio, document } = open(t, model), segmentId = host ? documentSegmentIdForHost(document.getModel(), host) : ''
  const source = document.getTable('source', segmentId), destination = document.getTable('destination', segmentId)
  const before = cloneModel(document.getSegmentModel(segmentId).blocks), untouched = host ? cloneModel(document.getModel().blocks) : undefined
  const history = undoCount(studio, document), offset = destination.getRange().endOffset
  assert.equal(source.moveTableToOffset(offset), true)
  assert.deepEqual(document.getSegmentModel(segmentId).blocks.map(block => block.id), ['move-before', 'move-middle', 'destination', 'source', 'move-after'])
  assert.equal(undoCount(studio, document), history + 1)
  if (host) assert.deepEqual(document.getModel().blocks, untouched)
  const changed = cloneModel(document.getSegmentModel(segmentId).blocks)
  assert.equal(document.undo(), true); assert.deepEqual(document.getSegmentModel(segmentId).blocks, before)
  assert.equal(document.redo(), true); assert.deepEqual(document.getSegmentModel(segmentId).blocks, changed)
  // Public reopen records import provenance on blocks and runs. Compare the
  // public body contract, while undo/redo above checks exact local snapshots.
  const reopened = open(t, document.save()).document
  const beforeBody = document.getBody(segmentId), afterBody = reopened.getBody(segmentId)
  const { sectionBreaks: beforeSections, officeStudio: beforeSource, ...beforeContent } = beforeBody
  const { sectionBreaks: afterSections, officeStudio: afterSource, ...afterContent } = afterBody
  assert.deepEqual(cloneModel(afterContent), cloneModel(beforeContent))
  for (const [key, value] of Object.entries(beforeSource?.metadata ?? {})) assert.deepEqual(afterSource?.metadata?.[key], value)
  if (host) assert.equal(afterSource.metadata.univerHeaderFooterSource.id, segmentId)
  // Import may make implicit page/column defaults explicit. Every authored
  // section value and every cell section identity must still survive.
  assert.equal(afterSections.length, beforeSections.length)
  beforeSections.forEach((section, index) => {
    for (const [key, value] of Object.entries(cloneModel(section))) assert.deepEqual(afterSections[index][key], value)
  })
  assert.deepEqual(reopened.getSegmentModel(segmentId).blocks.map(block => block.id), changed.map(block => block.id))
})

test('public move-to-offset resolves a text split after a preceding nested table', t => {
  const model = createBlankDocument(); model.id = 'public-table-move-split'
  const preceding = tableBlock('preceding', 1, 1)
  tableForBlock(preceding).rows[0].cells[0].blocks.push(tableBlock('nested', 1, 1))
  model.blocks = [tableBlock('moving', 1, 1), paragraph('gap', 'Gap'), preceding, paragraph('destination', 'Before😀After')]
  const { document } = open(t, model), stream = document.getBody().dataStream
  const offset = stream.indexOf('Before😀After') + 'Before😀'.length
  assert.equal(document.getTable('moving').moveTableToOffset(offset), true)
  const blocks = document.getModel().blocks
  assert.deepEqual(blocks.slice(0, 4).map(block => block.id), ['gap', 'preceding', 'destination', 'moving'])
  assert.equal(blocks[2].runs.map(run => run.text).join(''), 'Before😀')
  assert.equal(blocks[4].runs.map(run => run.text).join(''), 'After')
  assert.equal(document.getTable('nested').getCellText(0, 0), '0,0')
})

test('public table move rejects invalid offsets and returns unavailable for its own contents and denied targets atomically', t => {
  const model = createBlankDocument(); model.id = 'public-table-move-invalid'
  model.blocks = [paragraph('before', 'A😀B'), tableBlock('moving', 1, 1), tableBlock('other', 1, 1), paragraph('after', 'After')]
  const { studio, document } = open(t, model), table = document.getTable('moving'), other = document.getTable('other')
  const before = persistent(document.getModel()), history = undoCount(studio, document)
  for (const offset of [-1, 1.5, 2, document.getBody().dataStream.length + 1, other.getRange().startOffset + 1]) assert.throws(() => table.moveTableToOffset(offset), `invalid public move offset ${offset}`)
  assert.equal(table.moveTableToOffset(table.getCellContentRange(0, 0).startOffset + 1), false)
  assert.equal(table.moveTableToOffset(table.getRange().startOffset), false)
  assert.deepEqual(persistent(document.getModel()), before); assert.equal(undoCount(studio, document), history)
  const denied = cloneModel(model); denied.permissionRules = [{ id: 'deny-target', scope: 'paragraph', targetId: 'after', action: 'edit', effect: 'deny', userIds: [] }]
  const opened = open(t, denied), deniedBefore = persistent(opened.document.getModel()), deniedHistory = undoCount(opened.studio, opened.document)
  assert.equal(opened.document.getTable('moving').moveTableToOffset(opened.document.getBody().dataStream.indexOf('After') + 2), false)
  assert.deepEqual(persistent(opened.document.getModel()), deniedBefore); assert.equal(undoCount(opened.studio, opened.document), deniedHistory)
})

test('table discovery follows every structural container and native continuation in document order', t => {
  const model = fixture(), outer = tableBlock('outer', 2, 1), cell = tableForBlock(outer).rows[0].cells[0]
  cell.rowSpan = 2; tableForBlock(outer).rows[1].cells = []
  cell.blocks = [decorated('quote', 'inside-quote', [tableBlock('nested', 1, 1)])]
  cell.style.nativeContinuationContent = { 1: { version: 1, ownerCellId: cell.id, rowId: tableForBlock(outer).rows[1].id,
    colSpan: 1, blocks: [tableBlock('continued-table', 1, 1)] } }
  model.blocks = [decorated('quote', 'q', [tableBlock('quote-table')]), decorated('callout', 'callout', [tableBlock('callout-table')]),
    decorated('code', 'code', [tableBlock('code-table')]), columns('columns', [tableBlock('column-table')]), outer]
  const { document } = open(t, model)
  assert.deepEqual(document.getTables().map(table => table.getId()), ['quote-table', 'callout-table', 'code-table', 'column-table', 'outer', 'nested', 'continued-table'])
  assert.equal(document.getTableAt(6).getId(), 'continued-table')
  assert.equal(document.findTables({ tableId: 'column-table', text: '0,0' })[0].getId(), 'column-table')
})

test.each(hostCases)('%s batch axes retain cell IDs and one history entry per command within their own host', (label, host, t) => {
  const { studio, document } = open(t, fixture(host)), segmentId = documentSegmentIdForHost(document.getModel(), host)
  const table = document.getTable('table', segmentId), before = persistent(document.getModel()), body = cloneModel(document.getModel().blocks), other = peers(document.getModel(), host)
  const stable = table.getCell(0, 0), cellId = stable.getId(), initial = undoCount(studio, document)
  for (const [operation, rowCount, columnCount] of [
    [() => table.insertRowsBefore(1, 2), 5, 3], [() => table.insertColumnsAfter(1, 2), 5, 5],
    [() => table.moveRows(0, 1, 4, 'after'), 5, 5], [() => table.moveColumns(0, 1, 4, 'after'), 5, 5],
    [() => table.deleteRows(0, 2), 3, 5], [() => table.deleteColumns(0, 2), 3, 3],
  ]) {
    const history = undoCount(studio, document); assert.equal(operation(), true, label)
    assert.equal(undoCount(studio, document), history + 1)
    assert.equal(table.getRowCount(), rowCount); assert.equal(table.getColumnCount(), columnCount)
    assert.equal(stable.getId(), cellId); assert.equal(stable.getText(), '0,0')
    assert.deepEqual(document.getModel().blocks, body); assert.deepEqual(peers(document.getModel(), host), other)
  }
  assert.equal(stable.getRowIndex(), 2); assert.equal(stable.getColumnIndex(), 2)
  const final = persistent(document.getModel())
  for (let i = 0; i < 6; i++) assert.equal(document.undo(), true)
  assert.equal(undoCount(studio, document), initial); assert.deepEqual(persistent(document.getModel()), before)
  for (let i = 0; i < 6; i++) assert.equal(document.redo(), true)
  assert.deepEqual(persistent(document.getModel()), final)
})

test.each(hostCases)('%s ranges, selected-table lookup and returned source use scoped coordinates', (label, host, t) => {
  const { studio, document } = open(t, fixture(host)), segmentId = documentSegmentIdForHost(document.getModel(), host), table = document.getTableAt(0, segmentId)
  document.setInputSelection(caret('body'))
  const before = undoCount(studio, document), body = document.getBody(segmentId), range = table.getCellContentRange(1, 1)
  const target = table.getRange().rows[1].cells[1]
  assert.equal(table.getSegmentId(), segmentId); assert.equal(range.segmentId, segmentId)
  assert.deepEqual([range.startOffset, range.endOffset], [target.startOffset + 1, target.endOffset - 1])
  assert.equal(body.dataStream.slice(range.startOffset, range.endOffset), '1,1\r')
  assert.equal(table.getCellInsertOffset(1, 1), range.endOffset - 1)
  assert.equal(table.selectRows(1, 2), true)
  assert.deepEqual(document.getInputState().location.host, document.getSegmentHost(segmentId))
  assert.deepEqual(document.getInputState().location.selection.tableSelection.range, rect(1, 0, 2, 2))
  assert.equal(document.getTableAtSelection().getSegmentId(), segmentId)
  assert.equal(document.getTableAtSelection().getId(), 'table'); assert.equal(undoCount(studio, document), before)
  const detached = table.getSource(); detached.rows[0].cells[0].blocks[0].runs[0].text = 'Detached'
  assert.equal(table.getCellText(0, 0), '0,0')
})

test('public table, row and cell ranges retain distinct delimiter inclusion and UTF-16 offsets', t => {
  const model = createBlankDocument(); model.id = 'table-public-offsets'
  model.blocks = [paragraph('before', 'Prefix😀'), tableBlock('outer', 2, 2), paragraph('after', 'After')]
  const source = tableForBlock(model.blocks[1]), cell = source.rows[0].cells[0]
  cell.blocks = [paragraph('first-line', 'A😀'), tableBlock('nested', 1, 1), paragraph('last-line', 'Tail')]
  const { document } = open(t, model), table = document.getTable('outer'), body = document.getBody(), range = table.getRange()
  const native = body.tables.find(candidate => candidate.tableId === 'outer')
  assert.equal(range.offsetContract, 'public-body-tokens')
  assert.deepEqual([range.startOffset, range.endOffset], [native.startIndex, native.endIndex])
  assert.equal(body.dataStream[range.startOffset], BODY.tableStart)
  assert.equal(body.dataStream[range.endOffset - 1], BODY.tableEnd)
  assert.equal(range.rows.length, 2); assert.deepEqual(range.rows.map(row => row.cells.length), [2, 2])
  for (const row of range.rows) {
    assert.equal(body.dataStream[row.startOffset], BODY.rowStart); assert.equal(body.dataStream[row.endOffset], BODY.rowEnd)
    for (const cell of row.cells) {
      assert.equal(body.dataStream[cell.startOffset], BODY.cellStart); assert.equal(body.dataStream[cell.endOffset], BODY.cellEnd)
    }
  }
  const content = table.getCellContentRange(0, 0), nested = document.getTable('nested').getRange()
  assert.ok(content.startOffset < nested.startOffset && content.endOffset > nested.endOffset)
  assert.equal(body.dataStream[content.endOffset - 1], BODY.paragraph)
  assert.equal(body.dataStream[content.endOffset], BODY.section)
  assert.equal(body.dataStream[table.getCell(0, 0).getInsertOffset()], BODY.paragraph)
  assert.ok(content.endOffset - content.startOffset > 'A😀Tail'.length)
  range.rows[0].cells[0].startOffset = -1; range.tableSource.rows[0].cells[0].blocks = []
  assert.equal(table.getRange().rows[0].cells[0].startOffset, content.startOffset - 1)
  assert.equal(table.getCellText(0, 0), 'A😀\n0,0\nTail')
})

test.each([['body', undefined], ...hostCases])('%s cell insertion uses the final paragraph and re-resolves after history and public reopen', (label, host, t) => {
  const model = host ? fixture(host) : fixture(), { studio, document } = open(t, model)
  const segmentId = host ? documentSegmentIdForHost(document.getModel(), host) : ''
  const table = host ? document.getTable('table', segmentId) : document.getTable('body-table')
  const cell = table.getCell(0, 0), id = cell.getId(), initial = undoCount(studio, document), offset = cell.getInsertOffset()
  assert.equal(document.insertText(offset, '尾😀', segmentId), true)
  assert.equal(cell.getText(), '0,0尾😀'); assert.equal(undoCount(studio, document), initial + 1)
  assert.equal(cell.getInsertOffset(), offset + '尾😀'.length)
  assert.equal(document.undo(), true); assert.equal(cell.getText(), '0,0'); assert.equal(cell.getInsertOffset(), offset)
  assert.equal(document.redo(), true); assert.equal(cell.getText(), '0,0尾😀')
  const reopened = open(t, document.save()).document, savedCell = reopened.getTable(table.getId(), segmentId).getCellById(id)
  assert.equal(savedCell.getText(), cell.getText()); assert.equal(savedCell.getInsertOffset(), cell.getInsertOffset())
  assert.deepEqual(savedCell.getContentRange(), cell.getContentRange())
})

test('covered merge slots expose their own tokens while editable content resolves to the stable owner', t => {
  const model = createBlankDocument(); model.id = 'table-public-merge'; model.blocks = [tableBlock('merged', 2, 2)]
  const source = tableForBlock(model.blocks[0]), owner = source.rows[0].cells[0]
  owner.colSpan = 2; owner.rowSpan = 2; source.rows[0].cells = [owner]; source.rows[1].cells = []
  const { document } = open(t, model), table = document.getTable('merged'), range = table.getRange(), body = document.getBody()
  const physical = range.rows.flatMap(row => row.cells)
  assert.equal(new Set(physical.map(cell => cell.startOffset)).size, 4)
  for (const cell of physical) {
    assert.equal(body.dataStream[cell.startOffset], BODY.cellStart); assert.equal(body.dataStream[cell.endOffset], BODY.cellEnd)
    assert.deepEqual(table.getCellContentRange(cell.row, cell.column), table.getCellContentRange(0, 0))
    assert.equal(table.getCell(cell.row, cell.column).getInsertOffset(), table.getCellInsertOffset(0, 0))
  }
})

test.each(stories)('%s formatting, merge, numeric sort and public save reopen preserve the actual segment', (story, t) => {
  const host = { kind: 'story', sectionId: 'first', story }, { studio, document } = open(t, fixture(host))
  const segmentId = documentSegmentIdForHost(document.getModel(), host), table = document.getTable('table', segmentId)
  const body = cloneModel(document.getModel().blocks), other = peers(document.getModel(), host)
  assert.equal(table.setCellText(0, 0, '20'), true); assert.equal(table.setCellText(1, 0, '3'), true); assert.equal(table.setCellText(2, 0, '11'), true)
  assert.equal(table.setColumnType(0, { type: 'number' }), true)
  const tracked = table.getCell(0, 0), stableId = tracked.getId()
  assert.equal(table.sortByColumn(0, 'ascending'), true); assert.deepEqual([0, 1, 2].map(row => table.getCellText(row, 0)), ['3', '11', '20'])
  assert.equal(tracked.getRowIndex(), 2); assert.equal(tracked.getId(), stableId)
  assert.equal(table.mergeCells(rect(0, 1, 0, 2)), true); assert.equal(table.unmergeCells(rect(0, 1, 0, 2)), true)
  const count = undoCount(studio, document)
  assert.equal(table.setTableStyle({ backgroundColor: '#ddeeff', width: 300, border: { preset: 'outer', color: '#123456', width: 2 } }), true)
  assert.equal(undoCount(studio, document), count + 1)
  assert.equal(table.setCellTextAlign(rect(0, 0, 2, 2), 'right'), true)
  const expected = table.describe(), saved = document.save(), reopened = open(t, saved).document
  assert.deepEqual(reopened.getTable('table', segmentId).describe(), expected)
  assert.equal(reopened.getTable('table', segmentId).getCellById(stableId).getText(), '20')
  assert.deepEqual(document.getModel().blocks, body); assert.deepEqual(peers(document.getModel(), host), other)
  assert.equal(reopened.getTables().some(table => table.getId() === 'table'), false)
})

test('Facade insertion defaults to the body despite an unrelated auxiliary caret, while an explicit segment remains isolated', t => {
  const host = hostCases[0][1], { studio, document } = open(t, fixture(host)), segmentId = documentSegmentIdForHost(document.getModel(), host)
  document.getTable('table', segmentId).selectCell(1, 1)
  const other = peers(document.getModel(), host), header = cloneModel(document.getSegmentModel(segmentId).blocks), initial = undoCount(studio, document)
  const bodyTable = document.insertTable(2, 2, { tableId: 'new-body', values: [['Body']] })
  assert.equal(bodyTable.getSegmentId(), ''); assert.equal(bodyTable.getCellText(0, 0), 'Body')
  assert.deepEqual(document.getSegmentModel(segmentId).blocks, header)
  const body = cloneModel(document.getModel().blocks)
  document.setInputSelection(caret('tail'))
  const headerTable = document.insertTableFromData([['Header', '😀']], { tableId: 'new-header', segmentId, position: 'selection' })
  assert.equal(headerTable.getSegmentId(), segmentId); assert.equal(headerTable.getCellText(0, 1), '😀')
  assert.deepEqual(document.getModel().blocks, body); assert.deepEqual(peers(document.getModel(), host), other)
  assert.equal(undoCount(studio, document), initial + 2)
})

test('headless selection never borrows a caret from another host or a legacy string story range', t => {
  const host = hostCases[0][1], { document } = open(t, fixture(host)), segmentId = documentSegmentIdForHost(document.getModel(), host)
  const scope = documentTableApiScope(document, segmentId), first = textTargets(scope.model)[0]
  document.setInputSelection(caret('tail'))
  assert.deepEqual(documentTableApiSelection(document, scope), { anchor: { ...first, offset: 0 }, focus: { ...first, offset: 0 } })
  document.setInputSelection(caret('body'), { sectionId: 'first', story: 'header', start: 0, end: 2 })
  assert.deepEqual(documentTableApiSelection(document, scope), { anchor: { ...first, offset: 0 }, focus: { ...first, offset: 0 } })
})

test.each(['control', 'field', 'permission'])('a %s in a nested structured cell rejects the complete bulk text candidate', (kind, t) => {
  const host = hostCases[0][1], model = fixture(host), table = tableForBlock(model.sectionHeaderFooters.first.storyContent.header.blocks[1])
  const nested = paragraph('deep-text', 'Locked')
  table.rows[1].cells[1].blocks = [columns('cell-columns', [decorated('quote', 'cell-quote', [decorated('callout', 'cell-callout', [decorated('code', 'cell-code', [nested])])])])]
  if (kind === 'control') model.contentControls = [{ id: 'control', type: 'richText', blockId: nested.id, startOffset: 0, endOffset: 6, lock: 'contentLocked' }]
  if (kind === 'field') setDocumentTextFields(nested, [{ id: 'field', field: 'DATE', startOffset: 0, endOffset: 6, cachedResult: 'Locked', locked: true }])
  if (kind === 'permission') model.permissionRules = [{ id: 'deny', scope: 'paragraph', targetId: nested.id, action: 'edit', effect: 'deny', userIds: [] }]
  const { studio, document } = open(t, model), segmentId = documentSegmentIdForHost(document.getModel(), host), handle = document.getTable('table', segmentId)
  const before = persistent(document.getModel()), count = undoCount(studio, document)
  assert.equal(handle.getCommandState({ id: 'doc.command.table-set-range-text', range: rect(0, 0, 2, 2), mode: 'clear' }).available, false)
  const selection = documentTableApiSelection(document, documentTableApiScope(document, segmentId))
  assert.throws(() => document.executeCommand({ id: 'doc.command.table-set-range-text', tableId: 'table', range: rect(0, 0, 2, 2), mode: 'clear', host }, selection))
  assert.deepEqual(persistent(document.getModel()), before); assert.equal(undoCount(studio, document), count)
})

test('nested structured replacement transforms field and comment anchors instead of leaving dangling descendants', t => {
  const host = hostCases[0][1], model = fixture(host), table = tableForBlock(model.sectionHeaderFooters.first.storyContent.header.blocks[1])
  const first = paragraph('deep-first', 'Alpha'), last = paragraph('deep-last', 'Omega')
  setDocumentTextFields(first, [{ id: 'cross-field', field: 'DATE', startOffset: 1, endOffset: 3, endBlockId: last.id, cachedResult: 'lpha\nOme' }])
  table.rows[0].cells[0].blocks = [decorated('quote', 'quoted-cell', [first, last])]
  model.comments = { comment: { id: 'comment', referenceText: 'me', resolved: false, createdAt: '2026-11-29T00:00:00Z', updatedAt: '2026-11-29T00:00:00Z',
    messages: [{ id: 'message', authorId: 'editor', authorName: 'Editor', text: 'Anchor', createdAt: '2026-11-29T00:00:00Z' }],
    anchor: [{ blockId: last.id, startOffset: 1, endOffset: 3, text: 'me' }] } }
  const { document } = open(t, model), segmentId = documentSegmentIdForHost(document.getModel(), host), handle = document.getTable('table', segmentId)
  assert.equal(handle.setCellText(0, 0, 'Replacement'), true)
  const current = document.getSegmentModel(segmentId)
  assert.equal(findDocumentBlock(current, 'deep-last'), undefined); assert.equal(handle.getCellText(0, 0), 'Replacement')
  for (const comment of Object.values(document.getModel().comments ?? {})) for (const anchor of comment.anchor) assert.ok(findDocumentBlock(current, anchor.blockId))
  assert.equal(document.undo(), true); assert.equal(findDocumentBlock(document.getSegmentModel(segmentId), 'deep-last').id, 'deep-last')
})

test('a cached handle rechecks view permissions after publication', t => {
  const host = hostCases[0][1], { document } = open(t, fixture(host)), segmentId = documentSegmentIdForHost(document.getModel(), host), table = document.getTable('table', segmentId)
  assert.equal(table.getCellText(0, 0), '0,0')
  document.setPermissionRules([{ id: 'hidden', scope: 'paragraph', targetId: 'table-p-1-1', action: 'view', effect: 'deny', userIds: ['editor'] }])
  assert.throws(() => table.getSource(), /permission denied/); assert.throws(() => document.getTables(segmentId), /permission denied/)
  document.setPermissionRules([]); assert.equal(table.getCellText(0, 0), '0,0')
})

test('auxiliary bulk edits retain full-document authored section watermarks', t => {
  const host = hostCases[0][1], model = fixture(host)
  model.watermark = { version: 1, rules: [{ id: 'author', scope: { kind: 'section', sectionId: 'second' }, layer: 'behindText',
    watermark: createSheetWatermark('text', { content: 'Section author' }) }] }
  const { studio, document } = open(t, model), segmentId = documentSegmentIdForHost(document.getModel(), host), author = cloneModel(document.getModel().watermark)
  const table = document.getTable('table', segmentId), count = undoCount(studio, document)
  assert.equal(table.insertRowsAfter(1, 3), true); assert.equal(table.setCellText(0, 0, 'Edited header'), true)
  assert.deepEqual(document.getModel().watermark, author); assert.equal(undoCount(studio, document), count + 2)
  document.undo(); document.undo(); assert.deepEqual(document.getModel().watermark, author)
})

test('host publication rejects a foreign table ID hidden inside a structural container', () => {
  const host = hostCases[0][1], model = fixture(host)
  model.blocks.push(decorated('quote', 'foreign-quote', [tableBlock('foreign-table', 1, 1)]))
  const scoped = documentModelForBlockHost(cloneModel(model), host, true); scoped.blocks.push(tableBlock('foreign-table', 1, 1))
  const before = cloneModel(model)
  assert.throws(() => applyDocumentBlockHostModel(model, host, scoped), /多个内容区共享/); assert.deepEqual(model, before)
})

test('structured entity controls enter a host scope and survive unrelated table geometry changes', t => {
  const host = hostCases[0][1], model = fixture(host), blocks = model.sectionHeaderFooters.first.storyContent.header.blocks
  const wrapper = decorated('quote', 'story-wrapper', [blocks[1]])
  blocks.splice(1, 1, wrapper)
  model.contentControls = [{ id: 'wrapper-control', type: 'richText', blockId: wrapper.id, startOffset: 0, endOffset: 0, lock: 'unlocked', placement: 'block', blockRange: { blockIds: [wrapper.id] } }]
  const scoped = documentModelForBlockHost(model, host)
  assert.equal(scoped.contentControls[0].id, 'wrapper-control')
  const { document } = open(t, model), segmentId = documentSegmentIdForHost(document.getModel(), host), table = document.getTable('table', segmentId)
  assert.equal(table.setColumnWidth(0, 90), true); assert.equal(document.getModel().contentControls.some(control => control.id === 'wrapper-control'), true)
})

test('linked story aliases resolve the shared canonical table resource without duplicating its history', t => {
  const host = hostCases[0][1], model = fixture(host)
  model.sectionHeaderFooters.second = { ...EMPTY_SECTION_HEADER_FOOTER, storyLinkToPrevious: { header: true } }
  const { studio, document } = open(t, model), alias = documentSegmentIdForHost(document.getModel(), { ...host, sectionId: 'second' })
  const table = document.getTable('table', alias), initial = undoCount(studio, document), body = cloneModel(document.getModel().blocks)
  assert.equal(table.getSegmentId(), alias); assert.deepEqual(document.getSegmentHost(alias), host)
  assert.equal(table.insertRowsBefore(1, 2), true); assert.equal(document.getTable('table', documentSegmentIdForHost(document.getModel(), host)).getRowCount(), 5)
  assert.equal(document.getModel().sectionHeaderFooters.second.storyContent, undefined)
  assert.equal(undoCount(studio, document), initial + 1); assert.deepEqual(document.getModel().blocks, body)
})

test('handles reject a changed canonical story binding instead of editing a replacement owner', t => {
  const host = hostCases[0][1], model = fixture(host)
  putHost(model, { kind: 'story', sectionId: 'second', story: 'header' }, [paragraph('second-header'), tableBlock('second-table', 1, 1)])
  const { document } = open(t, model), table = new FDocumentTable(document, 'second-table', 'office:headerId:second:header')
  assert.equal(table.getRowCount(), 1)
  document.executeCommand({ id: 'doc.command.set-section-header-footer', sectionId: 'second', patch: { storyLinkToPrevious: { header: true } } }, caret('tail'))
  assert.throws(() => table.getSource(), /来源关联已改变|内容区不存在/)
})

test.each(['range', 'host', 'count'])('a bulk BeforeCommand %s mutation cannot redirect a scoped table transaction', (kind, t) => {
  const host = hostCases[0][1], { studio, document } = open(t, fixture(host)), segmentId = documentSegmentIdForHost(document.getModel(), host)
  const table = document.getTable('table', segmentId), before = persistent(document.getModel()), count = undoCount(studio, document)
  studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id !== 'doc.command.table-insert-row') return
    if (kind === 'range') event.params.command.range = rect(2, 0, 2, 2)
    if (kind === 'host') event.params.command.host.story = 'footer'
    if (kind === 'count') event.params.command.count = 3
  })
  assert.throws(() => table.insertRowsBefore(1, 2), /已改变/)
  assert.deepEqual(persistent(document.getModel()), before); assert.equal(undoCount(studio, document), count)
  // A rejected observer must not corrupt the handle's cached host object.
  assert.equal(table.getCellText(0, 0), '0,0'); assert.equal(table.getRowCount(), 3)
})

test('a bulk BeforeCommand input navigation invalidates the captured host transaction without restoring an old selection', t => {
  const host = hostCases[0][1], { studio, document } = open(t, fixture(host)), segmentId = documentSegmentIdForHost(document.getModel(), host)
  const table = document.getTable('table', segmentId); table.selectCell(0, 0)
  const before = persistent(document.getModel()), count = undoCount(studio, document)
  studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'doc.command.table-insert-row') document.setInputSelection(caret('tail')) })
  assert.throws(() => table.insertRowsBefore(1, 2), /已改变/)
  assert.deepEqual(persistent(document.getModel()), before); assert.equal(undoCount(studio, document), count)
  assert.equal(document.getInputState().location.host, undefined); assert.equal(document.getInputState().location.selection.focus.blockId, 'tail')
})

test('descriptor guards reject insertion, query and style accessors before invoking user code', t => {
  const { document } = open(t, fixture()), table = document.getTable('body-table'); let reads = 0
  const getter = key => Object.defineProperty({}, key, { enumerable: true, get() { reads++; return 'Unexpected' } })
  for (const run of [() => document.insertTable(1, 1, getter('segmentId')), () => document.insertTableFromData([['A']], getter('tableId')),
    () => document.findTables(getter('text')), () => table.setBorder(rect(0, 0), getter('patch')), () => table.setRowProperties(0, getter('height'))]) assert.throws(run, /普通数据/)
  assert.equal(reads, 0)
})

test('an auxiliary auto-width table resolves its own sections effective paper geometry', t => {
  const host = { kind: 'story', sectionId: 'second', story: 'header' }, model = fixture()
  model.page = { width: 1000, height: 1000, marginTop: 80, marginBottom: 80, marginLeft: 100, marginRight: 100 }
  model.blocks.find(block => block.id === 'second').sectionBreak.setup = { width: 500, height: 800, marginLeft: 50, marginRight: 50 }
  const block = tableBlock('second-table', 1, 2); tableForBlock(block).columnWidths = []
  putHost(model, host, [block])
  const { document } = open(t, model), segmentId = documentSegmentIdForHost(document.getModel(), host)
  const before = cloneModel(document.getModel().page), table = document.getTable('second-table', segmentId)
  assert.equal(document.getSegmentModel(segmentId).page.width, 500)
  assert.equal(table.getColumnWidth(0), 200); assert.equal(table.getColumnWidth(1), 200)
  assert.deepEqual(document.getModel().page, before)
})

test('equal visible text cannot hide a nested image from complete cell replacement', t => {
  const host = hostCases[0][1], model = fixture(), table = tableForBlock(model.sectionHeaderFooters.first.storyContent.header.blocks[1])
  table.rows[0].cells[0].blocks = [decorated('quote', 'image-quote', [paragraph('same-text', 'Same'),
    { ...paragraph('nested-image'), type: 'image', runs: [], metadata: { image: { src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==', width: 10, height: 10 } } }])]
  const { studio, document } = open(t, model), segmentId = documentSegmentIdForHost(document.getModel(), host), handle = document.getTable('table', segmentId)
  assert.equal(handle.getCellText(0, 0), 'Same'); const count = undoCount(studio, document)
  assert.equal(handle.setCellText(0, 0, 'Same'), true)
  assert.equal(findDocumentBlock(document.getSegmentModel(segmentId), 'nested-image'), undefined)
  assert.equal(undoCount(studio, document), count + 1); assert.equal(handle.getCellText(0, 0), 'Same')
  document.undo(); assert.equal(findDocumentBlock(document.getSegmentModel(segmentId), 'nested-image').type, 'image')
})

test('a batch inserted row inherits the actual nested paragraph format without copying its structure shell', t => {
  const host = hostCases[0][1], model = fixture(), table = tableForBlock(model.sectionHeaderFooters.first.storyContent.header.blocks[1])
  const text = paragraph('nested-format', 'Styled'); text.style.align = 'right'; text.style.lineHeight = 2
  const wrapper = decorated('quote', 'format-shell', [text]); wrapper.style.align = 'left'; wrapper.style.lineHeight = 1
  table.rows[0].cells[0].blocks = [wrapper]
  const { document } = open(t, model), segmentId = documentSegmentIdForHost(document.getModel(), host), handle = document.getTable('table', segmentId)
  assert.equal(handle.insertRowsAfter(0, 2), true)
  for (const row of handle.getSource().rows.slice(1, 3)) {
    assert.equal(row.cells[0].blocks[0].type, 'paragraph'); assert.equal(row.cells[0].blocks[0].style.align, 'right')
    assert.equal(row.cells[0].blocks[0].style.lineHeight, 2); assert.equal(row.cells[0].blocks[0].children, undefined)
  }
})


test.each(hostCases.slice(0, 6))('%s viewport stays in the bound segment without a history entry', (label, host, t) => {
  const { studio, document } = open(t, fixture(host)), source = studio.getDocumentModel(document.id)
  const segmentId = documentSegmentIdForHost(source, host), table = document.getTable('table', segmentId)
  const calls = [], count = undoCount(studio, document)
  const binding = bindDocumentTableViewport(studio, source, {
    read: tableId => ({ tableId, page: 0, viewportLeft: 10, viewportWidth: 160, leadingInsetLeft: 0,
      contentWidth: 240, scrollLeft: 22, maxScrollLeft: 80, isDraggingScrollbar: false }),
    apply: (id, change) => { calls.push([id, change]); return true },
  }, { ...host })
  assert.equal(getDocumentTableHorizontalViewport(studio, document.id, 'body-table'), null)
  assert.equal(document.getTable('body-table').setScrollLeft(20), false)
  assert.equal(getDocumentTableHorizontalViewport(studio, document.id, 'table', host).scrollLeft, 22)
  assert.equal(table.setScrollLeft(15), true)
  assert.equal(table.ensureColumnRangeVisible(1, 2), true)
  assert.deepEqual(calls, [['table', { scrollLeft: 15 }], ['table', { startColumn: 1, endColumn: 2 }]])
  binding.dispose()
  assert.equal(table.setScrollLeft(0), false)
  assert.equal(getDocumentTableHorizontalViewport(studio, document.id, 'table', host), null)
  assert.equal(undoCount(studio, document), count)
})
