// ONLYOFFICE DOC-02 case editing drafts. Execution is deferred with the full batch.
import assert from 'node:assert/strict'
import { onTestFinished, test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'
import { documentSegmentIdForHost } from '../src/api/document-segments.ts'
import { createParagraph, createRun, createTable, collapsedSelection, runText } from '../src/features/document/model/document-model.ts'
import { createDocumentTableViewSelection } from '../src/features/document/model/document-table-selection.ts'
import { executeDocumentCommand } from '../src/features/document/commands/document-commands.ts'
import { documentTextCaseEdits, changeDocumentTextCase } from '../src/features/document/services/document-text-case.ts'
import { createDocumentRibbon, documentCommandFromRibbon } from '../src/components/document/document-ribbon.ts'
import { documentToolbarState } from '../src/components/document/document-toolbar-state.ts'
import { EMPTY_SECTION_HEADER_FOOTER } from '../src/features/document/services/section-header-footer.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'

const context = { documentId: 'case-doc', userId: 'editor' }
const paragraph = (id, text) => ({ ...createParagraph(text), id })
function fixture(text = 'hELLO wORLD. nEXT!') {
  const model = createBlankDocument(); model.id = context.documentId; model.blocks = [paragraph('text', text)]
  return model
}
const select = (id, start, end) => ({ anchor: { blockId: id, offset: start }, focus: { blockId: id, offset: end } })
function open(model) {
  const studio = new OfficeStudio({ document: cloneModel(model), currentUserId: 'editor' }); studio.activateDocument(model.id)
  onTestFinished(() => studio.dispose())
  return { studio, document: new FDocument(studio, model.id) }
}
const count = state => state.studio.editor.history.units[state.document.id]?.undo.length ?? 0
function converted(text, mode, locale) {
  for (const edit of documentTextCaseEdits(text, 0, text.length, { mode, locale }).reverse()) text = text.slice(0, edit.start) + edit.text + text.slice(edit.end)
  return text
}

test.each([
  ['sentence', 'Hello world. Next!'], ['lower', 'hello world. next!'], ['upper', 'HELLO WORLD. NEXT!'],
  ['capitalize', 'Hello World. Next!'], ['toggle', 'Hello World. Next!'],
])('%s transforms actual text using the shared command', (mode, expected) => {
  const model = fixture(), selection = select('text', 0, runText(model.blocks[0].runs).length)
  const result = executeDocumentCommand(model, selection, { id: 'doc.command.change-text-case', mode }, context)
  assert.equal(runText(model.blocks[0].runs), expected)
  assert.deepEqual(result, selection)
})

test('Unicode expansion, final sigma, Chinese, emoji and an explicit locale keep UTF-16 coordinates', () => {
  assert.equal(converted('straße 中文😀 ΟΣ', 'upper'), 'STRASSE 中文😀 ΟΣ')
  assert.equal(converted('ΟΣ ΣΑ', 'lower'), 'ος σα')
  assert.equal(converted('i I ı İ', 'upper', 'tr'), 'İ I I İ')
  assert.equal(converted('i I ı İ', 'lower', 'tr'), 'i ı ı i')
  assert.throws(() => documentTextCaseEdits('😀', 1, 2, { mode: 'upper' }), RangeError)
})

test.each([
  ['use NASA with iPhone', 'Use NASA With Iphone'],
  ['Hello WORLD', 'Hello WORLD'],
  ['Powerful NASA Launch', 'Powerful Nasa Launch'],
  ['meet NASA, and call ESA', 'Meet NASA, And Call ESA'],
])('capitalizing words follows the source phrase casing in %s', (before, after) => {
  const state = open(fixture(before)), range = select('text', 0, before.length)
  state.document.executeCommand({ id: 'doc.command.change-text-case', mode: 'capitalize' }, range)
  assert.equal(runText(state.document.getModel().blocks[0].runs), after)
  assert.equal(count(state), before === after ? 0 : 1)
})

test('partial, reversed and multi-paragraph ranges retain paragraph identity and rich formatting', () => {
  const model = fixture(); model.blocks = [paragraph('first', ''), paragraph('second', 'unCHANGED')]
  model.blocks[0].runs = [createRun('pre ', { italic: true }), createRun('ßa', { bold: true, href: 'https://example.org', color: '#123456' }), createRun(' post', { underline: true })]
  const next = executeDocumentCommand(model, select('first', 6, 4), { id: 'doc.command.change-text-case', mode: 'upper' }, context)
  assert.equal(runText(model.blocks[0].runs), 'pre SSA post')
  assert.deepEqual([next.anchor.offset, next.focus.offset], [7, 4])
  assert.deepEqual(model.blocks[0].runs.flatMap(run => [...run.text].map(char => [char, run.bold, run.italic, run.underline])),
    [...'pre '].map(char => [char, false, true, false]).concat([...'SSA'].map(char => [char, true, false, false]),
      [...' post'].map(char => [char, false, false, true])))
  for (const run of model.blocks[0].runs.filter(run => run.bold)) {
    assert.equal(run.href, 'https://example.org'); assert.equal(run.color, '#123456')
  }
  executeDocumentCommand(model, select('first', 4, 7), { id: 'doc.command.change-text-case', mode: 'lower' }, context)
  const secondBefore = cloneModel(model.blocks[1])
  executeDocumentCommand(model, { anchor: { blockId: 'first', offset: 4 }, focus: { blockId: 'second', offset: 0 } },
    { id: 'doc.command.change-text-case', mode: 'upper' }, context)
  assert.deepEqual(model.blocks[1], secondBefore); assert.deepEqual(model.blocks.map(block => block.id), ['first', 'second'])
})

test('a collapsed caret changes its complete word and rechecks locks beyond the original caret', () => {
  const model = fixture('before straße after'), selection = collapsedSelection({ blockId: 'text', offset: 10 })
  const next = changeDocumentTextCase(model, selection, { mode: 'upper' }, context)
  assert.equal(runText(model.blocks[0].runs), 'before STRASSE after'); assert.equal(next.anchor.offset, 10)
  const locked = fixture('before straße after')
  locked.contentControls = [{ id: 'locked', type: 'richText', blockId: 'text', startOffset: 12, endOffset: 13, lock: 'contentLocked' }]
  const before = cloneModel(locked)
  assert.throws(() => executeDocumentCommand(locked, selection, { id: 'doc.command.change-text-case', mode: 'upper' }, context))
  assert.deepEqual(locked, before)
})

test('an expansion shifts a following editable content control without changing its anchored text', () => {
  const model = fixture('ß Keep')
  model.contentControls = [{ id: 'kept', type: 'richText', blockId: 'text', startOffset: 2, endOffset: 6, lock: 'unlocked' }]
  executeDocumentCommand(model, select('text', 0, 1), { id: 'doc.command.change-text-case', mode: 'upper' }, context)
  assert.equal(runText(model.blocks[0].runs), 'SS Keep')
  assert.deepEqual([model.contentControls[0].startOffset, model.contentControls[0].endOffset], [3, 7])
})

test('a rectangular table selection converts each selected cell independently and preserves its structure selection', () => {
  const model = fixture(), table = createTable(2, 2)
  model.blocks = [{ ...paragraph('table', ''), type: 'table', metadata: { table }, runs: [] }]
  for (const [row, line] of table.rows.entries()) for (const [column, cell] of line.cells.entries()) cell.blocks = [paragraph(`p-${row}-${column}`, row === 0 ? 'ßeta' : 'unchanged')]
  const selection = createDocumentTableViewSelection(model, 'table', { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 })
  const next = executeDocumentCommand(model, selection, { id: 'doc.command.change-text-case', mode: 'upper' }, context)
  const result = model.blocks[0].metadata.table
  assert.deepEqual(result.rows.map(row => row.cells.map(cell => runText(cell.blocks[0].runs))), [['SSETA', 'SSETA'], ['unchanged', 'unchanged']])
  assert.deepEqual(next.tableSelection, selection.tableSelection)
})

test.each([{ mode: 'invalid' }, { mode: 'upper', locale: '' }, { mode: 'lower', locale: 'not_a_locale' }])('invalid mode or locale rejects the detached candidate atomically', request => {
  const model = fixture(), before = cloneModel(model)
  assert.throws(() => executeDocumentCommand(model, select('text', 0, 3), { id: 'doc.command.change-text-case', ...request }, context))
  assert.deepEqual(model, before)
})

test('one command owns undo, redo, public reopening and no-op history', () => {
  const state = open(fixture('ßeta')), { document } = state, selection = select('text', 0, 4)
  document.setInputSelection(selection)
  assert.equal(document.executeCommand({ id: 'doc.command.change-text-case', mode: 'upper' }, selection).changed, true)
  assert.equal(document.getText(), 'SSETA'); assert.equal(count(state), 1)
  document.undo(); assert.equal(document.getText(), 'ßeta'); document.redo(); assert.equal(document.getText(), 'SSETA')
  const reopened = open(document.save()).document; assert.equal(reopened.getText(), 'SSETA')
  const before = count(state)
  assert.equal(document.executeCommand({ id: 'doc.command.change-text-case', mode: 'upper' }, select('text', 0, 5)).changed, false)
  assert.equal(count(state), before)
})

test.each(['header', 'footer'])('%s edits use the existing explicit host and keep body content isolated', story => {
  const model = fixture('Body unchanged'), host = { kind: 'story', sectionId: 'first', story }
  const projected = projectDocumentStoryBlocks({ blocks: [paragraph('story-text', 'straße')], runs: [], paragraphs: [] })
  model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, [story]: projected.text, storyContent: { [story]: projected.content } } }
  const { document } = open(model), segmentId = documentSegmentIdForHost(document.getModel(), host), body = cloneModel(document.getModel().blocks)
  document.executeCommand({ id: 'doc.command.change-text-case', mode: 'upper', host }, select('story-text', 0, 6))
  assert.equal(document.getParagraphInfos(segmentId)[0].text, 'STRASSE'); assert.deepEqual(document.getModel().blocks, body)
  assert.equal(open(document.save()).document.getParagraphInfos(segmentId)[0].text, 'STRASSE')
})

test('the new menu uses all five real commands and follows live text formatting capability', () => {
  const model = fixture(), state = documentToolbarState(model, select('text', 0, 2))
  const context = { state, canUndo: false, canRedo: false, outline: false, focus: false, fullscreen: false, paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: true }
  for (const disabled of [false, true]) {
    const items = createDocumentRibbon({ ...context, textFormattingDisabled: disabled }).flatMap(tab => tab.groups.flatMap(group => group.items))
    const menu = items.find(item => item.id === 'doc-change-case')
    assert.equal(menu.disabled, disabled); assert.equal(menu.children.length, 5)
    for (const item of menu.children) { assert.equal(item.disabled, disabled); assert.equal(documentCommandFromRibbon(item.commandId, item.params).mode, item.params.mode) }
  }
  for (const params of [{ mode: 'bad' }, { mode: 'upper', locale: '' }, { mode: 'lower', locale: 12 }]) assert.equal(documentCommandFromRibbon('doc.command.change-text-case', params), undefined)
})

test('case expansion preserves leading empty notes once and leaves visible custom note labels unchanged', () => {
  const model = fixture(), first = createRun('', { metadata: { note: { type: 'footnote', noteId: 'first-note' } } })
  const second = createRun('', { metadata: { note: { type: 'footnote', noteId: 'second-note' } } })
  const visible = createRun('x', { metadata: { note: { type: 'footnote', noteId: 'visible-note' } } })
  model.blocks[0].runs = [first, second, createRun('ß'), visible, createRun('tail')]
  model.footnotes = Object.fromEntries([[first, 'first-note'], [second, 'second-note'], [visible, 'visible-note']].map(([run, id]) => [id, {
    id, text: id, referenceBlockId: 'text', referenceRunId: run.id, customMark: run.text,
    content: { runs: [createRun(id)], paragraphs: [], blocks: [paragraph('content-' + id, id)] },
  }]))
  const noteIds = [first.id, second.id, visible.id]
  const selection = changeDocumentTextCase(model, select('text', 0, 6), { mode: 'upper' }, context)
  assert.equal(runText(model.blocks[0].runs), 'SSxTAIL')
  assert.deepEqual(model.blocks[0].runs.filter(run => run.metadata?.note).map(run => run.id), noteIds)
  assert.deepEqual(model.blocks[0].runs.filter(run => run.metadata?.note).map(run => run.text), ['', '', 'x'])
  assert.equal(model.footnotes['visible-note'].customMark, 'x'); assert.equal(selection.focus.offset, 7)
})

test('alphabetic note labels do not consume sentence initials or change their note mark', () => {
  const model = fixture(), reference = createRun('x', { metadata: { note: { type: 'footnote', noteId: 'note' } } })
  model.blocks[0].runs = [reference, createRun('hELLO')]
  model.footnotes = { note: { id: 'note', text: 'Kept', customMark: 'x', referenceBlockId: 'text', referenceRunId: reference.id,
    content: { runs: [createRun('Kept')], paragraphs: [], blocks: [paragraph('note-body', 'Kept')] } } }
  changeDocumentTextCase(model, select('text', 0, 6), { mode: 'sentence' }, context)
  assert.equal(runText(model.blocks[0].runs), 'xHello')
  assert.equal(model.blocks[0].runs[0].id, reference.id); assert.equal(model.footnotes.note.customMark, 'x')
})

test('word expansion cannot normalize an invalid caret inside a surrogate pair', () => {
  const model = fixture('A\u{10400}B'), before = cloneModel(model)
  assert.throws(() => changeDocumentTextCase(model, select('text', 2, 2), { mode: 'lower' }, context))
  assert.deepEqual(model, before)
})
