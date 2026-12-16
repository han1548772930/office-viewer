// ONLYOFFICE DOC-02 font-step command, history and public save/reopen contracts.
import assert from 'node:assert/strict'
import { onTestFinished, test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'
import { prepareCollapsedDocumentInputFormat } from '../src/api/document-input-commands.ts'
import { createParagraph, createRun, createTable, defaultParagraphStyle, runText } from '../src/features/document/model/document-model.ts'
import { documentNextFontSize, documentFontSizeSelection } from '../src/features/document/model/document-font-size.ts'
import { documentStoryParagraphs, documentStoryFieldDisplayRuns } from '../src/features/document/model/document-story.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { createDocumentTableViewSelection } from '../src/features/document/model/document-table-selection.ts'
import { executeDocumentCommand } from '../src/features/document/commands/document-commands.ts'
import { EMPTY_SECTION_HEADER_FOOTER } from '../src/features/document/services/section-header-footer.ts'
import { documentStorySelectionFormatting } from '../src/features/document/services/document-story-formatting.ts'
import { storyBuffer } from '../src/features/document/services/story-editor.ts'
import { createDocumentRibbon, documentCommandFromRibbon } from '../src/components/document/document-ribbon.ts'
import { documentToolbarState } from '../src/components/document/document-toolbar-state.ts'
import { confirmRibbonDraft } from '../src/platform/ribbon/ribbon-fonts.ts'
import { ribbonInvocation } from '../src/platform/ribbon/ribbon-schema.ts'

const context = { documentId: 'font-step', userId: 'editor' }
const select = (id, start, end = start) => ({ anchor: { blockId: id, offset: start }, focus: { blockId: id, offset: end } })
const step = direction => ({ id: 'doc.command.change-font-size', direction })
function fixture() {
  const model = createBlankDocument(); model.id = context.documentId
  model.blocks = [{ ...createParagraph(), id: 'p', runs: [createRun('ab', { fontSize: 10, bold: true }), createRun('CD', { fontSize: 20, italic: true })] }]
  return model
}
function open(model) {
  const studio = new OfficeStudio({ document: cloneModel(model), currentUserId: 'editor' }); studio.activateDocument(model.id)
  onTestFinished(() => studio.dispose())
  return { studio, document: new FDocument(studio, model.id) }
}
const count = ({ studio, document }) => studio.editor.history.units[document.id]?.undo.length ?? 0

test('Word font stepping follows SDK Hp boundaries rather than picker presets', () => {
  for (const [size, larger, smaller] of [[1, 2, 1], [5.5, 6, 4], [7.5, 8, 6], [8, 9, 7], [10.5, 11, 10],
    [12, 14, 11], [15, 16, 14], [28, 36, 26], [42, 48, 36], [72, 80, 48], [79, 80, 72], [80, 90, 72],
    [80.5, 90, 80], [290, 300, 280], [300, 310, 290], [350, 360, 340], [399.5, 400, 390], [400, 400, 390]]) {
    assert.equal(documentNextFontSize(size, 1), larger)
    assert.equal(documentNextFontSize(size, -1), smaller)
  }
  for (const size of [NaN, Infinity, 0, -1]) assert.throws(() => documentNextFontSize(size, 1))
  for (const direction of [0, 2, '1', null]) assert.throws(() => documentNextFontSize(11, direction))
})

test('partial reversed text ranges step every actual run and preserve unselected formatting', () => {
  const model = fixture(), selection = select('p', 3, 1)
  assert.deepEqual(executeDocumentCommand(model, selection, step(1), context), selection)
  assert.deepEqual(model.blocks[0].runs.map(run => [run.text, run.fontSize, run.bold, run.italic]),
    [['a', 10, true, false], ['b', 11, true, false], ['C', 22, false, true], ['D', 20, false, true]])
})

test('an interior caret changes its complete word and keeps the original selection', () => {
  const model = fixture(), caret = select('p', 2)
  assert.deepEqual(documentFontSizeSelection(model, caret), select('p', 0, 4))
  assert.equal(prepareCollapsedDocumentInputFormat(model, { unitId: model.id, command: step(1), selection: caret }, context), undefined)
  assert.deepEqual(executeDocumentCommand(model, caret, step(1), context), caret)
  assert.deepEqual(model.blocks[0].runs.map(run => run.fontSize), [11, 22])
  const locked = fixture(); locked.contentControls = [{ id: 'locked', type: 'richText', blockId: 'p', startOffset: 3, endOffset: 4, lock: 'contentLocked' }]
  const before = cloneModel(locked)
  assert.throws(() => executeDocumentCommand(locked, caret, step(1), context)); assert.deepEqual(locked, before)
})

test('word boundaries and empty paragraphs use pending input size without content history', () => {
  const state = open(fixture()), caret = select('p', 4), before = cloneModel(state.document.getModel())
  state.document.setInputSelection(caret)
  const first = state.document.changeFontSize(1, caret)
  assert.equal(first.changed, false); assert.equal(first.inputChanged, true)
  assert.equal(state.document.getInputMarks().fontSize, 22)
  state.document.changeFontSize(1, caret)
  assert.equal(state.document.getInputMarks().fontSize, 24); assert.equal(count(state), 0)
  assert.deepEqual(state.document.getModel(), before)
  state.document.executeCommand({ id: 'doc.command.insert-text', text: 'Z', marks: state.document.getInputMarks() }, caret)
  assert.equal(state.document.getModel().blocks[0].runs.at(-1).fontSize, 24); assert.equal(count(state), 1)
  const empty = fixture(); empty.blocks[0].runs = [createRun('', { fontSize: 36 })]
  const prepared = prepareCollapsedDocumentInputFormat(empty, { unitId: empty.id, selection: select('p', 0), command: step(-1) }, context)
  assert.deepEqual(prepared.patch, { fontSize: 28 })
})

test('rectangular cell selections include empty cells while retaining zero-width note entities', () => {
  const model = fixture(), table = createTable(1, 2), first = table.rows[0].cells[0].blocks[0], second = table.rows[0].cells[1].blocks[0]
  const note = createRun('', { metadata: { note: { type: 'footnote', noteId: 'n' } }, fontSize: 9 })
  first.runs = [createRun('A', { fontSize: 12 }), createRun('B', { fontSize: 48 })]
  second.runs = [note, createRun('', { fontSize: 20 })]
  model.blocks = [{ ...createParagraph(), id: 'table', type: 'table', runs: [], metadata: { table } }]
  const selection = createDocumentTableViewSelection(model, 'table', { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 }, 'range')
  executeDocumentCommand(model, selection, step(1), context)
  assert.deepEqual(first.runs.map(run => run.fontSize), [14, 72])
  assert.deepEqual(second.runs.map(run => run.fontSize), [9, 22]); assert.deepEqual(second.runs[0], note)
})

test('selected content uses one undo entry, redo and public save reopen', () => {
  const state = open(fixture()), selection = select('p', 0, 4), before = cloneModel(state.document.getModel().blocks)
  assert.equal(state.document.executeCommand(step(1), selection).changed, true); assert.equal(count(state), 1)
  const changed = cloneModel(state.document.getModel().blocks)
  assert.equal(state.document.undo(), true); assert.deepEqual(state.document.getModel().blocks, before)
  assert.equal(state.document.redo(), true); assert.deepEqual(state.document.getModel().blocks, changed)
  const reopened = open(state.document.save()).document.getModel().blocks
  assert.equal(reopened.length, changed.length)
  for (const [index, block] of changed.entries()) {
    const actual = reopened[index]
    assert.equal(actual.id, block.id); assert.equal(actual.type, block.type); assert.equal(actual.level, block.level)
    // Public import adds source provenance and resolves absent paragraph defaults.
    // Compare every authored style and run field, not the new provenance envelope.
    for (const [field, value] of Object.entries(block.style)) assert.deepEqual(actual.style[field], value, field)
    const editableRuns = runs => runs.map(({ metadata: _source, ...run }) => run)
    assert.deepEqual(editableRuns(actual.runs), editableRuns(block.runs))
  }
})

test('permission, Unicode and invalid-direction failures do not publish a transaction', () => {
  const state = open(fixture()), before = cloneModel(state.document.getModel()), selection = select('p', 0, 4)
  assert.throws(() => state.document.executeCommand(step(0), selection)); assert.deepEqual(state.document.getModel(), before); assert.equal(count(state), 0)
  const unicode = fixture(); unicode.blocks[0].runs = [createRun('a😀b')]
  assert.throws(() => executeDocumentCommand(unicode, select('p', 2), step(1), context)); assert.equal(runText(unicode.blocks[0].runs), 'a😀b')
  const denied = fixture(); denied.permissionRules = [{ id: 'deny-font', scope: 'document', action: 'edit', effect: 'deny', userIds: [] }]
  const deniedBefore = cloneModel(denied)
  assert.throws(() => executeDocumentCommand(denied, selection, step(1), context)); assert.deepEqual(denied, deniedBefore)
})

test.each(['header', 'footer', 'firstPageHeader', 'firstPageFooter', 'evenPageHeader', 'evenPageFooter'])('%s legacy literal and PAGE cache sizes step independently', story => {
  const model = fixture(), body = cloneModel(model.blocks), text = 'abCD'
  const content = { runs: [createRun('ab', { fontSize: 10 }), createRun('CD', { fontSize: 20 })], paragraphs: documentStoryParagraphs(text, defaultParagraphStyle()) }
  const field = { story, field: 'PAGE', offset: 2, cachedResult: '12', metadata: { officeStoryFieldCache: { version: 1,
    runs: [createRun('1', { fontSize: 12 }), createRun('2', { fontSize: 28 })] } } }
  model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, [story]: text, storyContent: { [story]: content }, pageFields: [field] } }
  const buffer = storyBuffer(model.sectionHeaderFooters.first, story), range = { sectionId: 'first', story, start: 0, end: buffer.value.length }
  executeDocumentCommand(model, select('p', 0), { ...step(1), story: range }, context)
  const section = model.sectionHeaderFooters.first
  assert.deepEqual(section.storyContent[story].runs.map(run => run.fontSize), [11, 22])
  assert.deepEqual(documentStoryFieldDisplayRuns(section.pageFields[0], '12', model.defaultStyle.text).map(run => run.fontSize), [14, 36])
  assert.deepEqual(model.blocks, body); assert.equal(section[story], text)
})

test('rich header ranges and a header word caret retain source blocks and body selection', () => {
  const model = fixture(), blocks = [{ ...createParagraph(), id: 'hp', runs: [createRun('ab', { fontSize: 10 }), createRun('CD', { fontSize: 20 })] }]
  const projection = projectDocumentStoryBlocks({ blocks, runs: [], paragraphs: [] })
  model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, header: projection.text, storyContent: { header: projection.content } } }
  const range = { sectionId: 'first', story: 'header', start: 2, end: 2 }, before = cloneModel(model.blocks)
  executeDocumentCommand(model, select('p', 1), { ...step(1), story: range }, context)
  assert.deepEqual(model.sectionHeaderFooters.first.storyContent.header.blocks[0].runs.map(run => run.fontSize), [11, 22])
  assert.deepEqual(model.blocks, before)
  const caret = { ...range, start: 4, end: 4 }, state = open(model)
  state.document.setInputSelection(select('p', 1), caret)
  state.document.executeCommand({ ...step(1), story: caret }, select('p', 1))
  assert.equal(state.document.getInputMarks().fontSize, 24)
  assert.equal(documentStorySelectionFormatting(model, caret).styles[0].fontSize, 22)
})

test('auxiliary block hosts isolate selected font steps from the body and another story', () => {
  const model = fixture(), host = { kind: 'story', sectionId: 'first', story: 'footer' }
  const projection = projectDocumentStoryBlocks({ blocks: [{ ...createParagraph('footer'), id: 'fp', runs: [createRun('footer', { fontSize: 48 })] }], runs: [], paragraphs: [] })
  model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, footer: projection.text, storyContent: { footer: projection.content }, header: 'kept' } }
  const body = cloneModel(model.blocks)
  executeDocumentCommand(model, select('fp', 0, 6), { ...step(1), host }, context)
  assert.equal(model.sectionHeaderFooters.first.storyContent.footer.blocks[0].runs[0].fontSize, 72)
  assert.deepEqual(model.blocks, body); assert.equal(model.sectionHeaderFooters.first.header, 'kept')
})

test('font-size roots are real shared commands and follow text-format availability', () => {
  const model = fixture(), state = documentToolbarState(model, select('p', 0, 4))
  const roots = disabled => createDocumentRibbon({ state, canUndo: false, canRedo: false, outline: false, focus: false, fullscreen: false,
    paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: true, editingDisabled: disabled }).flatMap(tab => tab.groups).flatMap(group => group.items)
  for (const [id, direction] of [['doc-font-size-increase', 1], ['doc-font-size-decrease', -1]]) {
    const item = roots(false).find(entry => entry.id === id)
    assert.ok(item); assert.deepEqual(documentCommandFromRibbon(item.commandId, item.params), step(direction))
    assert.equal(roots(true).find(entry => entry.id === id).disabled, true)
  }
  assert.equal(documentCommandFromRibbon('doc.command.change-font-size', { direction: '1' }), undefined)
})


test('font-size ribbon rejects absent, scalar and array payloads without throwing', () => {
  for (const params of [undefined, null, false, 1, '1', [], { direction: 0 }, { direction: '1' }]) {
    assert.equal(documentCommandFromRibbon('doc.command.change-font-size', params), undefined)
  }
})

test('Docs font picker uses locale presets and emits real half-point commands', () => {
  const model = fixture(), selection = select('p', 0, 4)
  const fontSize = (locale, fontSizeNotation) => createDocumentRibbon({ locale, state: documentToolbarState(model, selection), fontSizeNotation, canUndo: false, canRedo: false, outline: false, focus: false, fullscreen: false,
    paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: true }).flatMap(tab => tab.groups).flatMap(group => group.items)
    .find(item => item.id === 'doc-font-size')
  const en = fontSize('en-US'), zh = fontSize('zh-CN')
  assert.deepEqual(en.options.map(option => option.value), [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72, 96])
  assert.deepEqual(fontSize('zh-TW').options, en.options)
  assert.deepEqual(zh.options.slice(0, 16).map(option => [option.label, option.params.patch.fontSize]),
    [['初号', 42], ['小初', 36], ['一号', 26], ['小一', 24], ['二号', 22], ['小二', 18], ['三号', 16], ['小三', 15], ['四号', 14], ['小四', 12], ['五号', 10.5], ['小五', 9], ['六号', 7.5], ['小六', 6.5], ['七号', 5.5], ['八号', 5]])
  assert.equal(zh.options.at(-1).value, 96)
  const resolve = (item, value) => {
    const invocation = ribbonInvocation(item, value)
    return documentCommandFromRibbon(invocation.commandId, invocation.params)
  }
  executeDocumentCommand(model, selection, resolve(zh, '五号'), context)
  assert.deepEqual(model.blocks[0].runs.map(run => run.fontSize), [10.5, 10.5])
  assert.equal(fontSize('zh-CN').value, '五号')
  assert.equal(fontSize('zh-CN', 'numeric').value, 10.5)
  assert.equal(fontSize('zh-TW').value, 10.5)
  executeDocumentCommand(model, selection, resolve(en, confirmRibbonDraft(en, '13')), context)
  assert.equal(fontSize('zh-CN', 'named').value, 13)
  for (const [draft, expected] of [['12.1', 12.5], ['12.61', 13], ['0', 1], ['350', 350], ['400', 400], ['401', 400]]) {
    assert.equal(resolve(en, confirmRibbonDraft(en, draft)).patch.fontSize, expected)
  }
  assert.equal(confirmRibbonDraft(en, 'invalid'), undefined)
  assert.equal(documentCommandFromRibbon('doc.command.format-text', { patch: { fontSize: 400 } }).patch.fontSize, 400)
})
