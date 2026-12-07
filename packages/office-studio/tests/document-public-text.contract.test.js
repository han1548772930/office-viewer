import assert from 'node:assert/strict'
import { afterEach, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio'
import { FDocument } from '../src/api/facade'
import * as domain from '../src/domain/model'
import * as model from '../src/features/document/model/document-model'
import * as structures from '../src/features/document/model/document-structural-blocks'
import * as sections from '../src/features/document/services/section-header-footer'
import * as fields from '../src/features/document/model/document-text-fields'
const studios = new Set(), copy = value => structuredClone(value)
afterEach(() => { for (const studio of studios) studio.dispose(); studios.clear() })
const paragraph = (id, text = id) => ({ ...model.createParagraph(text), id })
const selection = (id, offset = 0) => ({ anchor: { blockId: id, offset }, focus: { blockId: id, offset } })
function open(input = { ...domain.createBlankDocument(), id: 'public-text', blocks: [paragraph('a', 'Alpha'), paragraph('tail', 'Tail')] }) {
  const studio = new OfficeStudio({ document: input, currentUserId: 'owner' }); studios.add(studio); studio.activateDocument(input.id)
  return { studio, document: new FDocument(studio, input.id) }
}
const story = blocks => ({ version: 1, blocks, runs: [], paragraphs: [] })
function noteFixture(label = '', nested = false) {
  const reference = { ...model.createRun(label), id: 'note-reference', metadata: { note: { type: 'footnote', noteId: 'note' } } }
  const header = { ...paragraph('header', ''), runs: [model.createRun('H'), reference, model.createRun('T')] }
  const body = paragraph('note-body', 'Note body'), value = { ...domain.createBlankDocument(), id: 'public-text', blocks: [paragraph('a', 'Body')] }
  value.sectionHeaderFooters = { first: { ...sections.EMPTY_SECTION_HEADER_FOOTER, header: 'H' + label + 'T', storyContent: { header: story([header]) } } }
  value.footnotes = { note: { id: 'note', text: 'Note body', referenceBlockId: header.id, referenceRunId: reference.id, customMark: label, content: story([body]) } }
  value.contentControls = [{ id: 'note-control', type: 'richText', blockId: body.id, startOffset: 0, endOffset: 4, metadata: {} }]
  value.comments = { note: { id: 'note', anchor: [{ blockId: body.id, startOffset: 0, endOffset: 4, text: 'Note' }], referenceText: 'Note', messages: [],
    resolved: false, createdAt: '2026-12-04T00:00:00Z', updatedAt: '2026-12-04T00:00:00Z' } }
  if (nested) {
    const run = { ...model.createRun(''), id: 'nested-reference', metadata: { note: { type: 'endnote', noteId: 'nested' } } }
    body.runs = [model.createRun('N'), run, model.createRun('ote body')]
    value.endnotes = { nested: { id: 'nested', text: 'Nested body', referenceBlockId: body.id, referenceRunId: run.id, customMark: '',
      content: story([paragraph('nested-body', 'Nested body')]) } }
  }
  return value
}
function noteRange(document, segmentId, noteId = 'note') {
  const range = document.getBody(segmentId).customRanges.find(range => [8, 9].includes(range.rangeType) && range.properties?.noteId === noteId)
  assert.ok(range)
  return { startOffset: range.startIndex, endOffset: range.endIndex + 1, segmentId }
}

test('multiline public insertion assigns each new CR a new ID and keeps the original right paragraph', () => {
  const { studio, document } = open(), retained = document.getParagraph('a'), events = []
  studio.events.addEvent('CommandExecuted', event => events.push(event.id))
  assert.equal(document.insertText(2, 'X\r\nY\nZ\r'), true)
  assert.equal(document.getBody().dataStream, 'AlX\rY\rZ\rpha\rTail\r\n')
  const paragraphs = document.getParagraphs()
  assert.deepEqual(paragraphs.map(paragraph => paragraph.getText()), ['AlX', 'Y', 'Z', 'pha', 'Tail'])
  assert.equal(retained.getText(), 'pha'); assert.equal(retained.getInfo().paragraphIndex, 3)
  assert.equal(new Set(paragraphs.map(paragraph => paragraph.getId())).size, 5)
  assert.equal(studio.editor.history.units[document.id].undo.length, 1); assert.deepEqual(events, ['doc.command.replace-public-range'])
  assert.equal(document.undo(), true); assert.equal(retained.getText(), 'Alpha')
  assert.equal(document.redo(), true); assert.equal(open(document.save()).document.getParagraph('a').getText(), 'pha')
})

test('paragraph setText and range setText retain paragraph identity and normalize line breaks without consuming the UI typing override', () => {
  const { document } = open(), handle = document.getParagraph('a')
  document.setInputSelection(selection('tail', 2)); document.executeCommand({ id: 'doc.command.format-text', patch: { bold: true } }, selection('tail', 2))
  const input = copy(document.getInputState())
  assert.equal(handle.setText('New\nEnd'), true)
  assert.equal(handle.getText(), 'End'); assert.equal(document.getParagraphs()[0].getText(), 'New')
  assert.deepEqual(document.getInputState().location, input.location); assert.deepEqual(document.getInputState().marks, input.marks)
  assert.equal(document.getTextRange(handle.getInfo().startOffset, handle.getInfo().endOffset).setText('Final'), true)
  assert.equal(handle.getText(), 'Final')
  assert.equal(handle.appendText('!'), true); assert.equal(handle.getText(), 'Final!')
})

test('cross-paragraph replacement composes deletion and multiline insertion into one history step', () => {
  const { studio, document } = open(), right = document.getParagraph('tail'), start = right.getInfo().startOffset
  assert.equal(document.replaceRange(2, start + 2, 'X\nY'), true)
  assert.equal(document.getBody().dataStream, 'AlX\rYil\r\n'); assert.equal(right.getText(), 'Yil')
  assert.equal(document.getParagraph('a'), null); assert.equal(studio.editor.history.units[document.id].undo.length, 1)
  assert.equal(document.undo(), true); assert.equal(document.getParagraph('a').getText(), 'Alpha'); assert.equal(right.getText(), 'Tail')
})

test('API insertion maps a pending caret within the retained suffix and keeps its marks', () => {
  const { document } = open()
  document.setInputSelection(selection('a', 4)); document.executeCommand({ id: 'doc.command.format-text', patch: { italic: true } }, selection('a', 4))
  const marks = copy(document.getInputState().marks)
  assert.equal(document.insertText(2, 'X\nY'), true)
  assert.equal(document.getInputState().location.selection.focus.blockId, 'a'); assert.equal(document.getInputState().location.selection.focus.offset, 3)
  assert.deepEqual(document.getInputState().marks, marks); assert.equal(document.getInputState().valid, true)
})

test('public text before a complete table stays outside the grid and supports unterminated source text', () => {
  const table = model.createTable(1, 1), input = { ...domain.createBlankDocument(), id: 'public-text', blocks: [
    { ...paragraph('table', ''), type: 'table', runs: [], metadata: { table } }, paragraph('tail', 'Tail'),
  ] }
  const { document } = open(input), before = copy(document.getModel().blocks[0]), offset = document.getBody().tables[0].startIndex
  assert.equal(document.insertText(offset, 'Prefix'), true)
  assert.deepEqual(document.getModel().blocks.find(block => block.id === 'table'), before)
  assert.ok(document.getBody().dataStream.startsWith('Prefix\x1a'))
  assert.equal(open(document.save()).document.getBody().dataStream, document.getBody().dataStream)
})

test('text insertion following BLOCK_END stays outside the code and preserves the code content', () => {
  const code = { ...paragraph('code', ''), type: 'code', runs: [], children: [paragraph('inside', 'Code')], code: structures.defaultDocumentCodeConfig() }
  const { document } = open({ ...domain.createBlankDocument(), id: 'public-text', blocks: [code, paragraph('tail', 'Tail')] })
  const before = copy(document.getModel().blocks[0]), offset = document.getParagraph('tail').getRange().startOffset
  assert.equal(document.insertText(offset, 'Prefix\n'), true)
  assert.deepEqual(document.getModel().blocks[0], before); assert.equal(document.getParagraph('tail').getText(), 'Tail')
  assert.ok(document.getBody().dataStream.includes('\x11Prefix\rTail\r'))
})

test('selected table replacement inserts at the surviving document boundary instead of flattening table cells', () => {
  const table = model.createTable(1, 1), input = { ...domain.createBlankDocument(), id: 'public-text', blocks: [paragraph('before', 'Before'),
    { ...paragraph('table', ''), type: 'table', runs: [], metadata: { table } }, paragraph('tail', 'Tail'),
  ] }
  const { document } = open(input), range = document.getBody().tables[0]
  assert.equal(document.replaceRange(range.startIndex, range.endIndex, 'X\n'), true)
  assert.equal(document.getModel().blocks.some(block => block.id === 'table'), false)
  assert.equal(document.getBody().dataStream, 'Before\rX\rTail\r\n')
})

test('header public replacement shares history and preserves body content and interactive body input', () => {
  const { studio, document } = open(), header = document.ensurePageHeader(), handle = document.appendParagraph('Header', header)
  document.setInputSelection(selection('a', 2)); const input = copy(document.getInputState().location), before = copy(document.getModel().blocks)
  assert.equal(handle.setText('One\nTwo'), true); assert.equal(handle.getText(), 'Two')
  assert.deepEqual(document.getModel().blocks, before); assert.deepEqual(document.getInputState().location, input)
  assert.equal(document.undo(), true); assert.equal(handle.getText(), 'Header')
  assert.equal(document.redo(), true); assert.equal(open(document.save()).document.getParagraph(handle.getId(), header).getText(), 'Two')
  assert.equal(studio.editor.history.units[document.id].undo.length, 3)
})

test('range locks and Unicode boundaries reject before any deletion or insertion is published', () => {
  const input = { ...domain.createBlankDocument(), id: 'public-text', blocks: [paragraph('a', 'A😀B'), paragraph('tail', 'Tail')],
    contentControls: [{ id: 'lock', type: 'richText', blockId: 'tail', startOffset: 0, endOffset: 4, lock: 'contentLocked', metadata: {} }] }
  const { studio, document } = open(input), before = copy(document.getModel())
  assert.throws(() => document.insertText(2, 'X'), RangeError)
  assert.throws(() => document.replaceRange(1, document.getParagraph('tail').getRange().endOffset, 'X\nY'), /locked/)
  assert.deepEqual(document.getModel(), before); assert.equal(studio.editor.history.units[document.id].undo.length, 0)
})

test('BeforeCommandExecute cannot change the captured replacement plan or its source revision', () => {
  for (const kind of ['params', 'revision']) {
    const { studio, document } = open(), before = document.getBody().dataStream
    const listener = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id !== 'doc.command.replace-public-range') return
      if (kind === 'params') event.params.command.text = 'Redirected'
      else document.setName('Changed by observer')
    })
    assert.throws(() => document.insertText(2, 'X'), /改变|更改/)
    assert.equal(document.getBody().dataStream, before); listener.dispose()
  }
})

test('header deletion removes an empty note atom, nested note scopes and owned anchors in one undoable saveable edit', () => {
  const { studio, document } = open(noteFixture('', true)), segmentId = 'first:header', before = copy(document.getModel())
  document.setInputSelection(selection('a', 2)); const input = copy(document.getInputState().location)
  assert.equal(document.deleteRange(noteRange(document, segmentId)), true)
  assert.equal(document.getParagraph('header', segmentId).getText(), 'HT')
  assert.equal(document.getModel().footnotes.note, undefined); assert.equal(document.getModel().endnotes.nested, undefined)
  assert.equal(document.getModel().contentControls.some(control => control.id === 'note-control'), false)
  assert.equal(document.getModel().comments.note, undefined); assert.deepEqual(document.getModel().blocks, before.blocks)
  assert.deepEqual(document.getInputState().location, input); assert.equal(studio.editor.history.units[document.id].undo.length, 1)
  assert.equal(document.undo(), true); assert.ok(document.getModel().footnotes.note); assert.ok(document.getModel().endnotes.nested)
  assert.equal(document.redo(), true)
  const reopened = open(document.save()).document
  assert.equal(reopened.getParagraph('header', segmentId).getText(), 'HT'); assert.equal(reopened.getModel().footnotes?.note, undefined)
})

test('normal header note replacement removes the complete note scope while retaining the owning header paragraph', () => {
  const { document } = open(noteFixture('*')), segmentId = 'first:header', handle = document.getParagraph('header', segmentId)
  const range = noteRange(document, segmentId)
  assert.equal(document.replaceRange(range.startOffset, range.endOffset, 'X', segmentId), true)
  assert.equal(handle.getText(), 'HXT'); assert.equal(document.getModel().footnotes.note, undefined)
  assert.equal(document.getModel().comments.note, undefined); assert.equal(document.undo(), true)
  assert.equal(handle.getText(), 'H\ufffcT'); assert.equal(document.getModel().footnotes.note.customMark, '*')
  assert.equal(model.runText(document.getModel().sectionHeaderFooters.first.storyContent.header.blocks[0].runs), 'H*T')
})

test('zero-display reference deletion inside a note retains its parent scope and remaps adjacent fields by reference identity', () => {
  const input = noteFixture('', true), block = input.footnotes.note.content.blocks[0]
  fields.setDocumentTextFields(block, [{ id: 'suffix-field', field: 'REF', instruction: 'REF suffix', startOffset: 1, endOffset: 4,
    startNoteReferenceCount: 1, endNoteReferenceCount: 1, cachedResult: 'ote' }])
  const { document } = open(input), range = noteRange(document, 'note', 'nested')
  assert.equal(document.deleteRange(range), true); assert.ok(document.getModel().footnotes.note)
  assert.equal(document.getModel().endnotes.nested, undefined)
  const live = document.getModel().footnotes.note.content.blocks[0], field = fields.documentTextFields(live).find(field => field.id === 'suffix-field')
  assert.equal(model.runText(live.runs), 'Note body'); assert.equal(live.runs.some(run => run.id === 'nested-reference'), false)
  assert.deepEqual([field.startOffset, field.endOffset, field.startNoteReferenceCount ?? 0, field.endNoteReferenceCount ?? 0], [1, 4, 0, 0])
  assert.equal(document.undo(), true); assert.ok(document.getModel().endnotes.nested)
})

for (const kind of ['note-body', 'nested-body', 'reference-control', 'note-field']) test(`public note removal rejects ${kind} locks before publishing model, input or history`, () => {
    const input = noteFixture('', true)
    if (kind === 'note-body') input.footnotes.note.content.locks = [{ id: 'lock', startOffset: 0, endOffset: 1, lock: 'sdtContentLocked' }]
    if (kind === 'nested-body') input.endnotes.nested.content.locks = [{ id: 'lock', startOffset: 0, endOffset: 1, lock: 'sdtContentLocked' }]
    if (kind === 'reference-control') input.contentControls.push({ id: 'reference-lock', type: 'richText', blockId: 'header', startOffset: 1, endOffset: 1,
      startNoteReferenceCount: 0, endNoteReferenceCount: 1, lock: 'sdtContentLocked', metadata: {} })
    if (kind === 'note-field') fields.setDocumentTextFields(input.endnotes.nested.content.blocks[0], [
      { id: 'locked-note-content', field: 'REF', startOffset: 0, endOffset: 6, locked: true },
    ])
    const { studio, document } = open(input), range = noteRange(document, 'first:header')
    document.setInputSelection(selection('a', 2)); const before = copy(document.getModel()), inputBefore = copy(document.getInputState())
    assert.throws(() => document.deleteRange(range), /locked|锁定/, kind)
    assert.deepEqual(document.getModel(), before); assert.deepEqual(document.getInputState(), inputBefore)
    assert.equal(studio.editor.history.units[document.id].undo.length, 0)
})

test('a note entity edit denial rejects a header reference deletion through the same full-document permission gate', () => {
  const input = noteFixture('')
  input.permissionRules = [{ id: 'deny-note', scope: 'entity', targetId: 'footnote:note', action: 'edit', effect: 'deny', userIds: ['owner'] }]
  const { studio, document } = open(input), before = copy(document.getModel()), range = noteRange(document, 'first:header')
  assert.throws(() => document.deleteRange(range), /permission|权限/i)
  assert.deepEqual(document.getModel(), before); assert.equal(studio.editor.history.units[document.id].undo.length, 0)
})


test('a content-only lock permits removing its entire note wrapper and undo restores the note and control', () => {
  // ONLYOFFICE sdkjs 9d213886, InlineLevel.js CanBeDeleted allows ContentLocked.
  const input = noteFixture('')
  input.contentControls.push({ id: 'reference-lock', type: 'richText', blockId: 'header', startOffset: 1, endOffset: 1,
    startNoteReferenceCount: 0, endNoteReferenceCount: 1, lock: 'contentLocked', metadata: {} })
  const { studio, document } = open(input), before = copy(document.getModel())
  assert.equal(document.deleteRange(noteRange(document, 'first:header')), true)
  assert.equal(document.getModel().footnotes.note, undefined)
  assert.equal(document.getModel().contentControls.some(control => control.id === 'reference-lock'), false)
  assert.equal(studio.editor.history.units[document.id].undo.length, 1)
  assert.equal(document.undo(), true); assert.deepEqual(document.getModel(), before)
})
