// Deferred table host/command/public routing contracts. No test execution.
import assert from 'node:assert/strict'
import { onTestFinished, test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, tableForBlock } from '../src/features/document/model/document-model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { documentSegmentIdForHost } from '../src/api/document-segments.ts'
import { resolveDocumentTableEditorRequest } from '../src/api/document-table-command-host.ts'
import { documentModelForBlockHost } from '../src/features/document/services/document-block-host.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'

const host = { kind: 'story', sectionId: 'first', story: 'header' }
function model() {
  const model = createBlankDocument(); model.id = 'table-host-shared'; model.blocks = [{ ...createParagraph('Body'), id: 'body' }]
  model.sectionHeaderFooters = { first: { linkToPrevious: false, storyContent: { header: { runs: [], paragraphs: [], blocks: [{ ...createParagraph('Header'), id: 'header-p' }] } } } }
  model.footnotes = { note: { id: 'note', referenceBlockId: 'body', text: 'Note', content: { runs: [], paragraphs: [], blocks: [{ ...createParagraph('Note'), id: 'note-p' }] } } }
  return model
}
const pointSelection = blockId => ({ anchor: { blockId, offset: 0 }, focus: { blockId, offset: 0 } })
function state(t) {
  const studio = new OfficeStudio({ document: model(), currentUserId: 'editor' }), api = FOffice.newAPI(studio)
  api.setActiveKind('document'); onTestFinished(() => studio.dispose())
  const document = api.getActiveDocument(), segmentId = documentSegmentIdForHost(document.getModel(), host)
  return { studio, api, document, segmentId, current: () => document.getModel(), tables: () => documentModelForBlockHost(document.getModel(), host).blocks.filter(block => tableForBlock(block)) }
}
test('segment resolution supplies the same canonical host to command and selection without changing the source request', () => {
  const source = model(), segmentId = documentSegmentIdForHost(source, host), request = { unitId: source.id, command: { id: 'doc.command.insert-table', segmentId, rows: 2, cols: 2 }, selection: pointSelection('header-p') }, before = cloneModel(request)
  const routed = resolveDocumentTableEditorRequest(source, request)
  assert.deepEqual(routed.command.host, host); assert.deepEqual(routed.selectionHost, host); assert.deepEqual(request, before)
})
test('body segment, command host and explicit selection host cannot name different content owners', () => {
  const source = model(), segmentId = documentSegmentIdForHost(source, host)
  for (const override of [{ command: { segmentId: '', host } }, { command: { segmentId, host: { kind: 'note', noteKind: 'footnote', noteId: 'note' } } }, { command: { segmentId }, selectionHost: null }]) {
    assert.throws(() => resolveDocumentTableEditorRequest(source, { unitId: source.id, selection: pointSelection('header-p'), ...override, command: { id: 'doc.command.insert-table', rows: 1, cols: 1, ...override.command } }), /不一致/)
  }
})
test('wrapped insertion writes only the addressed story and uses one shared undo/redo entry', t => {
  const state = stateFixture(t), before = cloneModel(state.current().blocks), history = state.studio.editor.history.units[state.document.id].undo.length
  const result = state.studio.executeCommandSync('doc.command.insert-table', { unitId: state.document.id, command: { id: 'doc.command.insert-table', tableId: 'wrapped', rows: 2, cols: 2, segmentId: state.segmentId }, selection: pointSelection('header-p') })
  assert.equal(result.changed, true); assert.equal(state.tables().length, 1); assert.deepEqual(state.current().blocks, before)
  assert.equal(state.studio.editor.history.units[state.document.id].undo.length, history + 1)
  state.document.undo(); assert.equal(state.tables().length, 0); state.document.redo(); assert.equal(state.tables().length, 1)
})
function stateFixture(t) { return state(t) }
test('flat create-table retains all options and routes into the requested auxiliary host', t => {
  const state = stateFixture(t), body = cloneModel(state.current().blocks)
  const changed = state.studio.executeCommandSync('doc.command.create-table', { unitId: state.document.id, segmentId: state.segmentId, rowCount: 2, colCount: 2, values: [['A', 'B'], ['C', 'D']], titleRow: true, tableId: 'flat' })
  assert.equal(changed, true); assert.equal(state.tables()[0].id, 'flat'); assert.equal(tableForBlock(state.tables()[0]).titleRow, true); assert.deepEqual(state.current().blocks, body)
})
test('before-command content-owner parameter mutation is rejected without creating a table in either host', t => {
  const state = stateFixture(t), before = cloneModel(state.current())
  state.api.addEvent(state.api.Event.BeforeCommandExecute, event => { if (event.id === 'doc.command.insert-table') event.params.command.segmentId = 'note' })
  assert.throws(() => state.studio.executeCommandSync('doc.command.insert-table', { unitId: state.document.id, command: { id: 'doc.command.insert-table', rows: 1, cols: 1, segmentId: state.segmentId }, selection: pointSelection('header-p') }), /已改变/)
  assert.deepEqual(state.current(), before)
})
test('same-ID document reopen during before-command cannot consume a previous story selection', t => {
  const state = stateFixture(t)
  state.api.addEvent(state.api.Event.BeforeCommandExecute, event => { if (event.id === 'doc.command.insert-table') { state.api.disposeUnit(state.document.id); state.api.createDocument(model()) } })
  assert.throws(() => state.studio.executeCommandSync('doc.command.insert-table', { unitId: state.document.id, command: { id: 'doc.command.insert-table', rows: 1, cols: 1, segmentId: state.segmentId }, selection: pointSelection('header-p') }), /已改变/)
  assert.equal(state.document.isDisposed, true)
  const reopened = state.api.getActiveDocument()
  assert.equal(reopened.id, state.document.id)
  assert.equal(documentModelForBlockHost(reopened.getModel(), host).blocks.filter(block => tableForBlock(block)).length, 0)
})
test('a segment accessor is refused before invoking user code', t => {
  const state = stateFixture(t); let reads = 0
  const command = Object.defineProperty({ id: 'doc.command.insert-table', rows: 1, cols: 1 }, 'segmentId', { enumerable: true, get() { reads++; return state.segmentId } })
  assert.throws(() => state.document.executeCommand(command, pointSelection('header-p')), /普通数据/); assert.equal(reads, 0)
})
