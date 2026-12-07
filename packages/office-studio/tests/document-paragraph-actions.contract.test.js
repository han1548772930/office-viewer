import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { DOCUMENT_BODY_TOKENS as T } from '../src/api/document-body-types.ts'

let server, OfficeStudio, FDocument, domain, model, sections, segments, structures, inputMapping
const studios = new Set(), copy = value => structuredClone(value)
beforeAll(async () => {
  server = await createServer({ configFile: process.cwd() + '/vite.config.ts', root: process.cwd(), cacheDir: 'node_modules/.vite/document-paragraph-actions',
    optimizeDeps: { noDiscovery: true }, server: { middlewareMode: true, hmr: false, ws: false, watch: null }, appType: 'custom', logLevel: 'error' })
  ;({ OfficeStudio } = await server.ssrLoadModule('/packages/office-studio/src/api/office-studio.ts'))
  ;({ FDocument } = await server.ssrLoadModule('/packages/office-studio/src/api/facade.ts'))
  ;[domain, model, sections, segments, structures, inputMapping] = await Promise.all(['domain/model', 'features/document/model/document-model',
    'features/document/services/section-header-footer', 'api/document-segments', 'features/document/model/document-structural-blocks',
    'api/document-api-input-selection'].map(path => server.ssrLoadModule('/packages/office-studio/src/' + path + '.ts')))
})
afterEach(() => { for (const studio of studios) studio.dispose(); studios.clear() })
afterAll(async () => { await server?.close() })
const paragraph = (id, text = id) => ({ ...model.createParagraph(text), id })
const selection = (id, offset = 0) => ({ anchor: { blockId: id, offset }, focus: { blockId: id, offset } })
const history = (studio, id) => studio.editor.history.units[id].undo.length
function open(value = { ...domain.createBlankDocument(), id: 'paragraph-actions', blocks: [paragraph('a', 'Alpha'), paragraph('b', 'Beta'), paragraph('tail', 'Tail')] }) {
  const studio = new OfficeStudio({ document: value, currentUserId: 'editor' }); studios.add(studio); studio.activateDocument(value.id)
  return { studio, document: new FDocument(studio, value.id) }
}
function codeFixture() {
  const code = { ...paragraph('code', ''), type: 'code', runs: [], children: [paragraph('inside', 'Code')], code: structures.defaultDocumentCodeConfig() }
  return { ...domain.createBlankDocument(), id: 'paragraph-actions', blocks: [code, paragraph('tail', 'Tail')] }
}
function storyFixture() {
  const value = { ...domain.createBlankDocument(), id: 'paragraph-actions', blocks: [paragraph('a', 'Body')] }
  value.sectionHeaderFooters = { first: { ...sections.EMPTY_SECTION_HEADER_FOOTER, header: 'Head\nTail',
    storyContent: { header: { blocks: [paragraph('header', 'Head'), paragraph('header-tail', 'Tail')], runs: [], paragraphs: [] } } } }
  return value
}

test('stable paragraph handles and current public metadata survive independent insertion before duplicate text', () => {
  const { studio, document } = open(), retained = document.getParagraph('b'), before = copy(document.getModel().blocks[1])
  const inserted = document.insertParagraph(1, 'Beta')
  assert.notEqual(inserted.getId(), retained.getId()); assert.equal(retained.getText(), 'Beta')
  assert.equal(retained.getInfo().paragraphIndex, 2); assert.equal(retained.getInfo().paragraph.paragraphId, 'b')
  assert.deepEqual(document.getModel().blocks[2], before)
  assert.equal(document.findParagraphByText('Beta').getId(), inserted.getId())
  assert.deepEqual(document.findParagraphs({ text: 'Beta' }).map(value => value.getId()), [inserted.getId(), 'b'])
  assert.equal(history(studio, document.id), 1)
  assert.equal(document.undo(), true); assert.equal(retained.getInfo().paragraphIndex, 1)
  assert.equal(document.redo(), true); assert.equal(retained.getInfo().paragraphIndex, 2)
  assert.equal(open(document.save()).document.getParagraph('b').getText(), 'Beta')
})

test('literal paragraph search uses UTF-16 Unicode case folding without changing coordinate lengths', () => {
  const text = 'A a [a]. 😀𐐀𐐨 Kk', { document } = open({ ...domain.createBlankDocument(), id: 'paragraph-actions', blocks: [paragraph('search', text)] })
  const handle = document.getParagraph('search')
  assert.equal(handle.getSegmentId(), ''); assert.deepEqual(handle.getRange(), { startOffset: 0, endOffset: text.length, segmentId: '' })
  assert.deepEqual(handle.findAllText('[a].').map(range => range.getText()), ['[a].'])
  assert.equal(handle.findText('a', { occurrence: 1 }).getRange().startOffset, 5)
  assert.equal(handle.findText('a', { occurrence: 10 }), null)
  const nonBmp = handle.findAllText('𐐀', { matchCase: false })
  assert.deepEqual(nonBmp.map(range => range.getRange().startOffset), [text.indexOf('𐐀'), text.indexOf('𐐨')])
  assert.ok(nonBmp.every(range => range.getRange().endOffset - range.getRange().startOffset === 2))
  assert.deepEqual(handle.findAllText('k', { matchCase: false }).map(range => range.getText()), ['K', 'k'])
  for (const occurrence of [-1, 0.5, NaN]) assert.throws(() => handle.findText('a', { occurrence }), RangeError)
  assert.throws(() => handle.findAllText(''), TypeError)
})

test('append always creates an independent paragraph and keeps the blank starting paragraph', () => {
  const { document } = open({ ...domain.createBlankDocument(), id: 'paragraph-actions', blocks: [paragraph('empty', '')] })
  const added = document.appendParagraph('New')
  assert.deepEqual(document.getParagraphs().map(value => value.getText()), ['', 'New'])
  assert.equal(document.getParagraphs()[0].getId(), 'empty'); assert.notEqual(added.getId(), 'empty')
  assert.equal(document.getBody().dataStream, '\rNew\r\n')
})

test('paragraph insertion and drawing deletion remain real edits when the body initially has no text targets', () => {
  const image = { ...paragraph('drawing', ''), type: 'image', runs: [], metadata: { image: {
    src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAAB', alt: 'sample', width: 20, height: 20,
  } } }
  const { document } = open({ ...domain.createBlankDocument(), id: 'paragraph-actions', blocks: [image] })
  const inserted = document.insertParagraph(0, 'First')
  assert.equal(inserted.getText(), 'First'); assert.equal(document.getModel().blocks[0].id, inserted.getId())
  assert.equal(document.undo(), true)
  const drawing = document.getBody().customBlocks.find(block => block.blockId === 'drawing')
  assert.equal(document.deleteRange({ startOffset: drawing.startIndex, endOffset: drawing.startIndex + 1 }), true)
  assert.equal(document.getModel().blocks.some(block => block.id === 'drawing'), false)
  assert.ok(document.getParagraphs().length)
})

test('insertion after BLOCK_END remains outside the code and preserves the code child and following paragraph IDs', () => {
  const { document } = open(codeFixture()), inside = copy(document.getModel().blocks[0]), tail = document.getParagraph('tail')
  const inserted = document.insertParagraph(1, 'Between')
  assert.deepEqual(document.getModel().blocks[0], inside)
  assert.equal(document.getModel().blocks[1].id, inserted.getId()); assert.equal(document.getModel().blocks[2].id, 'tail')
  assert.equal(tail.getInfo().paragraphIndex, 2)
  assert.ok(document.getBody().dataStream.includes('\x11Between\rTail\r'))
})

test('inherited task assignment authors only listType, remains idempotent and keeps later parent list changes live on reopen', () => {
  const { studio, document } = open({ id: 'paragraph-actions', styles: {
    base: { bullet: { listId: 'original', listType: 'CHECK_LIST', nestingLevel: 0 } }, child: { basedOn: 'base', bullet: { nestingLevel: 1 } },
  }, body: { dataStream: 'Task\rOff\r\n', paragraphs: [
    { startIndex: 4, paragraphId: 'task', styleId: 'child' }, { startIndex: 8, paragraphId: 'off', styleId: 'child', bullet: null },
  ] } })
  const task = document.getParagraph('task'), off = document.getParagraph('off')
  assert.equal(task.isTask(), true); assert.equal(task.isListItem(), true)
  assert.equal(off.isTask(), false); assert.equal(off.isListItem(), false); assert.equal(off.setTaskChecked(true), false)
  assert.equal(task.setTaskChecked(true), true); assert.equal(task.setTaskChecked(true), false)
  assert.equal(history(studio, document.id), 1)
  assert.deepEqual(document.getBody().paragraphs[0].bullet, { listType: 'CHECK_LIST_CHECKED' })
  const saved = document.save(); saved.styles.base.bullet.listId = 'changed'
  const reopened = open(saved).document
  assert.equal(reopened.getModel().blocks[0].checklist.listId, 'changed'); assert.equal(reopened.getModel().blocks[0].level, 1)
  assert.equal(reopened.getModel().blocks[0].checklist.checked, true)
  assert.equal(task.setTaskChecked(false), true)
  assert.deepEqual(document.getBody().paragraphs[0].bullet, { listType: 'CHECK_LIST' })
  assert.equal(document.undo(), true); assert.equal(document.getModel().blocks[0].checklist.checked, true)
})

test('paragraph removal invalidates only the removed stable handle and protects the final CR/LF', () => {
  const { studio, document } = open(), removed = document.getParagraph('b'), tail = document.getParagraph('tail')
  assert.equal(removed.remove(), true); assert.equal(document.getParagraph('b'), null)
  assert.equal(tail.getText(), 'Tail'); assert.throws(() => removed.getInfo(), /not found/); assert.throws(() => removed.remove(), /not found/)
  assert.equal(document.undo(), true); assert.equal(removed.getText(), 'Beta')
  assert.equal(tail.remove(), true); assert.equal(tail.getText(), ''); assert.ok(document.getBody().dataStream.endsWith('\r\n'))
  const count = history(studio, document.id); assert.equal(tail.remove(), false); assert.equal(history(studio, document.id), count)
})

test('public deletion keeps the right surviving CR identity and records a single history/event', () => {
  const { studio, document } = open(), events = [], right = document.getParagraph('b'), second = right.getInfo()
  studio.events.addEvent('CommandExecuted', event => events.push(event.id))
  assert.equal(document.deleteRange({ startOffset: 2, endOffset: second.startOffset + 2 }), true)
  assert.equal(document.getBody().dataStream, 'Alta\rTail\r\n'); assert.equal(document.getParagraph('a'), null)
  assert.equal(right.getText(), 'Alta'); assert.equal(history(studio, document.id), 1); assert.deepEqual(events, ['doc.command.delete-public-range'])
  assert.equal(document.undo(), true); assert.equal(document.getParagraph('a').getText(), 'Alpha'); assert.equal(right.getText(), 'Beta')
  assert.equal(document.redo(), true); assert.equal(open(document.save()).document.getParagraph('b').getText(), 'Alta')
})

test('partially selected code sentinels keep the structure and required CR while selected content is deleted', () => {
  const { document } = open(codeFixture()), child = document.getParagraph('inside').getInfo(), tail = document.getParagraph('tail').getInfo()
  assert.equal(document.deleteRange({ startOffset: child.startOffset, endOffset: tail.endOffset }), true)
  assert.equal(document.getModel().blocks[0].id, 'code'); assert.equal(document.getModel().blocks[0].children[0].id, 'inside')
  assert.equal(document.getParagraph('inside').getText(), ''); assert.equal(document.getParagraph('tail').getText(), '')
  assert.equal(document.getBody().dataStream, '\x10\r\x11\r\n')
})

test('drawing-token deletion removes real drawing resources and restores them through undo without moving the caret', () => {
  const image = { ...paragraph('drawing', ''), type: 'image', runs: [], metadata: { image: {
    src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAAB', alt: 'sample', width: 20, height: 20,
  } } }
  const { document } = open({ ...domain.createBlankDocument(), id: 'paragraph-actions', blocks: [image, paragraph('tail', 'Tail')] })
  document.setInputSelection(selection('tail', 2)); const input = copy(document.getInputState().location), before = document.save()
  const drawing = document.getBody().customBlocks.find(block => block.blockId === 'drawing')
  assert.equal(document.deleteRange({ startOffset: drawing.startIndex, endOffset: drawing.startIndex + 1 }), true)
  assert.equal(document.getModel().blocks.some(block => block.id === 'drawing'), false)
  assert.equal(document.save().drawings?.drawing, undefined); assert.deepEqual(document.getInputState().location, input)
  assert.equal(document.undo(), true); assert.deepEqual(document.save().drawings.drawing, before.drawings.drawing)
  assert.equal(document.redo(), true); assert.equal(document.save().drawings?.drawing, undefined)
})

test('partial cell boundaries preserve the grid and final cell paragraph; full table deletion removes the actual structure', () => {
  const table = model.createTable(1, 1); table.rows[0].cells[0].blocks = [paragraph('cell', 'Cell')]
  const value = { ...domain.createBlankDocument(), id: 'paragraph-actions', blocks: [
    { ...paragraph('table', ''), type: 'table', runs: [], metadata: { table } }, paragraph('tail', 'Tail'),
  ] }
  const { document } = open(value), cell = document.getParagraph('cell').getInfo(), tableId = document.getBody().tables[0].tableId
  assert.equal(document.deleteRange({ startOffset: cell.startOffset - 1, endOffset: cell.endOffset + 2 }), true)
  assert.equal(document.getParagraph('cell').getText(), ''); assert.equal(document.getModel().blocks[0].id, tableId)
  assert.equal(document.getModel().blocks[0].metadata.table.rows.length, 1)
  assert.equal(document.undo(), true)
  const range = document.getBody().tables[0]
  assert.equal(document.deleteRange({ startOffset: range.startIndex, endOffset: range.endIndex }), true)
  assert.equal(document.getModel().blocks.some(block => block.id === tableId), false); assert.equal(document.getParagraph('tail').getText(), 'Tail')
})

test('segment query and paragraph append use the header history while preserving body and unrelated caret/marks', () => {
  const { studio, document } = open(storyFixture()), host = { kind: 'story', sectionId: 'first', story: 'header' }
  const segmentId = segments.documentSegmentIdForHost(document.getModel(), host), body = copy(document.getModel().blocks)
  document.setInputSelection(selection('a', 2)); document.executeCommand({ id: 'doc.command.format-text', patch: { bold: true } }, selection('a', 2))
  const input = copy(document.getInputState()), added = document.appendParagraph('Extra', segmentId)
  assert.equal(added.getSegmentId(), segmentId); assert.equal(document.findParagraphs({ text: 'Extra', segmentId })[0].getId(), added.getId())
  assert.equal(document.findParagraphByText('Head', segmentId).getId(), 'header')
  assert.deepEqual(document.getModel().blocks, body); assert.deepEqual(document.getInputState().location, input.location)
  assert.deepEqual(document.getInputState().marks, input.marks); assert.equal(document.getInputState().valid, true)
  assert.equal(history(studio, document.id), 1); assert.equal(document.undo(), true)
  assert.equal(document.getParagraph(added.getId(), segmentId), null)
})

test('range deletion maps an active caret within the retained right paragraph and preserves typing marks', () => {
  const { document } = open(), right = document.getParagraph('b').getInfo()
  document.setInputSelection(selection('b', 3)); document.executeCommand({ id: 'doc.command.format-text', patch: { italic: true } }, selection('b', 3))
  const marks = copy(document.getInputState().marks)
  assert.equal(document.deleteRange({ startOffset: 2, endOffset: right.startOffset + 2 }), true)
  assert.equal(document.getInputState().location.selection.focus.blockId, 'b'); assert.equal(document.getInputState().location.selection.focus.offset, 3)
  assert.deepEqual(document.getInputState().marks, marks); assert.equal(document.getInputState().valid, true)
})

test('paragraph APIs do not create or revive an invalid input session', () => {
  const { studio, document } = open(), before = document.getInputState()
  document.appendParagraph('First')
  assert.equal(document.getInputState()?.valid === true, before?.valid === true)
  document.setInputSelection(selection('a', 1)); studio.documentInput.invalidate(document.id)
  const invalid = copy(document.getInputState()); document.appendParagraph('Second')
  assert.equal(document.getInputState().valid, false); assert.deepEqual(document.getInputState().location, invalid.location)
})

test('ACL and inline/block content locks reject paragraph removal and range deletion atomically', () => {
  for (const kind of ['permission', 'inline', 'block']) {
    const value = { ...domain.createBlankDocument(), id: 'paragraph-actions', blocks: [paragraph('a', 'Alpha'), paragraph('tail', 'Tail')] }
    if (kind === 'permission') value.permissionRules = [{ id: 'deny', scope: 'paragraph', targetId: 'a', action: 'edit', effect: 'deny', userIds: [] }]
    else value.contentControls = [{ id: 'locked', type: 'richText', blockId: 'a', startOffset: 0, endOffset: 5,
      lock: 'contentLocked', placement: kind === 'block' ? 'block' : 'inline', ...(kind === 'block' ? { blockRange: { blockIds: ['a'] } } : {}), metadata: {} }]
    const { studio, document } = open(value), before = copy(document.getModel())
    assert.throws(() => document.getParagraph('a').remove()); assert.deepEqual(document.getModel(), before)
    assert.throws(() => document.deleteRange({ startOffset: 0, endOffset: 2 })); assert.deepEqual(document.getModel(), before)
    assert.equal(history(studio, document.id), 0)
  }
})

test('public text deletion updates content-control scalar peers through the existing binding transaction', () => {
  const binding = { storeItemID: 'store', xpath: '/root/value', cachedResult: 'Alpha' }
  const value = { ...domain.createBlankDocument(), id: 'paragraph-actions', blocks: [paragraph('a', 'Alpha'), paragraph('peer', 'Alpha'), paragraph('tail', 'Tail')],
    contentControls: ['a', 'peer'].map(id => ({ id: 'control-' + id, type: 'text', blockId: id, startOffset: 0, endOffset: 5,
      placement: 'inline', value: 'Alpha', dataBinding: { ...binding }, metadata: {} })) }
  const { studio, document } = open(value)
  const startOffset = document.getBody().dataStream.indexOf('Alpha')
  assert.ok(startOffset > 0, 'the public body includes the content-control opening marker')
  assert.equal(document.deleteRange({ startOffset, endOffset: startOffset + 2 }), true)
  assert.equal(document.getParagraph('a').getText(), T.rangeStart + 'pha' + T.rangeEnd)
  assert.equal(document.getParagraph('peer').getText(), T.rangeStart + 'pha' + T.rangeEnd)
  assert.deepEqual(document.getModel().blocks.slice(0, 2).map(block => model.runText(block.runs)), ['pha', 'pha'])
  assert.ok(document.getModel().contentControls.every(control => control.value === 'pha'))
  assert.equal(history(studio, document.id), 1)
  assert.equal(document.undo(), true); assert.equal(document.getParagraph('peer').getText(), T.rangeStart + 'Alpha' + T.rangeEnd)
})

test('legacy story input mapping retains the same story and maps paragraph insertions by stable identity', () => {
  const { document } = open(storyFixture()), host = { kind: 'story', sectionId: 'first', story: 'header' }, before = copy(document.getModel())
  const segment = segments.documentSegmentIdForHost(before, host)
  document.insertParagraph(0, 'Prefix', segment)
  const location = { kind: 'story', range: { sectionId: 'first', story: 'header', start: 6, end: 6 } }
  const mapped = inputMapping.mapDocumentApiInputLocation(before, document.getModel(), location,
    { id: 'doc.command.insert-paragraph', placement: 'start', text: 'Prefix', host, preserveInputSelection: true })
  assert.deepEqual(mapped, { kind: 'story', range: { sectionId: 'first', story: 'header', start: 13, end: 13 } })
})
