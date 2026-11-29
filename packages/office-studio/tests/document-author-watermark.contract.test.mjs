// Deferred authored-model, transaction, permissions and page-scene contracts. No execution.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, cloneDocument, normalizeDocument } from '../src/features/document/model/document-model.ts'
import { createSheetWatermark } from '../src/features/sheet-watermark/sheet-watermark-model.ts'
import { normalizeDocumentWatermark } from '../src/features/document/watermark/document-watermark-model.ts'
import { DOCUMENT_WATERMARK_COMMAND, documentWatermarkRulesForPage, setDocumentWatermarks } from '../src/features/document/watermark/document-watermark.ts'
import { assertDocumentWatermarkCommandParams } from '../src/api/document-watermark-commands.ts'
import { executeDocumentCommand } from '../src/features/document/commands/document-commands.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { sceneFromDocument } from '../src/features/document/rendering/document-scene.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'
import { applyImportedDocumentWatermark } from '../src/parser/documentWatermarks.ts'

const copy = value => JSON.parse(JSON.stringify(value)), measurer = { measure: text => [...text].length * 8 }
const context = { documentId: 'author-watermark', userId: 'editor' }
function fixture() {
  const model = createBlankDocument(); model.id = context.documentId
  model.page = { width: 360, height: 200, marginTop: 30, marginBottom: 30, marginLeft: 30, marginRight: 30 }
  const first = createParagraph('A'.repeat(240)); first.id = 'body'
  model.blocks = [first, { ...createParagraph(), id: 'second', type: 'sectionBreak', runs: [], sectionBreak: { type: 'nextPage', setup: { pageNumberStart: 1 } } }, { ...createParagraph('Second'), id: 'tail' }]
  return model
}
const rule = (id = 'author', scope = { kind: 'document' }, layer = 'behindText') => ({ id, scope, layer, watermark: createSheetWatermark('text', { content: 'Author 中文😀', repeat: false, x: 100, y: 100 }) })
const author = (...rules) => ({ version: 1, rules })
const selection = { anchor: { blockId: 'body', offset: 0 }, focus: { blockId: 'body', offset: 0 } }
const history = (studio, doc) => ({ undo: studio.editor.history.units[doc.id]?.undo.length ?? 0, redo: studio.editor.history.units[doc.id]?.redo.length ?? 0, revision: doc.getModelRevision() })

test('normalized author objects preserve scope, order, layers and detached shared configuration', () => {
  const input = author(rule(), rule('section', { kind: 'section', sectionId: 'second' }, 'inFrontOfText'), rule('pages', { kind: 'pages', startPage: 2, endPage: 3 }))
  const before = copy(input), result = normalizeDocumentWatermark(input)
  result.rules[0].watermark.config.text.content = 'Detached'
  assert.deepEqual(input, before); assert.deepEqual(result.rules.map(rule => rule.id), ['author', 'section', 'pages'])
  assert.equal(result.rules[1].layer, 'inFrontOfText'); assert.deepEqual(result.rules[2].scope, { kind: 'pages', startPage: 2, endPage: 3 })
})

test.each(['nan', 'infinity', 'undefined', 'hole', 'accessor', 'symbol', 'cycle'])('invalid author %s is rejected before JSON cloning can erase or execute it', kind => {
  const model = fixture(); model.watermark = author(rule()); let reads = 0
  if (kind === 'nan') model.watermark.rules[0].watermark.config.text.fontSize = NaN
  if (kind === 'infinity') model.watermark.rules[0].watermark.config.text.opacity = Infinity
  if (kind === 'undefined') model.watermark.rules[0].watermark.config.text.content = undefined
  if (kind === 'hole') delete model.watermark.rules[0]
  if (kind === 'accessor') Object.defineProperty(model.watermark.rules[0].watermark.config.text, 'content', { enumerable: true, get: () => { reads++; return 'Hidden getter' } })
  if (kind === 'symbol') model.watermark[Symbol('hidden')] = true
  if (kind === 'cycle') model.watermark.rules[0].watermark.config.text.content = model.watermark
  assert.throws(() => cloneDocument(model)); assert.equal(reads, 0)
})

test('an accessor on the author model field itself is rejected without invoking it', () => {
  const model = fixture(); let reads = 0
  Object.defineProperty(model, 'watermark', { enumerable: true, get: () => { reads++; return author(rule()) } })
  assert.throws(() => cloneDocument(model)); assert.equal(reads, 0)
})

test.each([{ kind: 'pages', startPage: 0, endPage: 2 }, { kind: 'pages', startPage: 3, endPage: 2 }, { kind: 'pages', startPage: 1.5, endPage: 2 }, { kind: 'pages', startPage: 1, endPage: 40001 }])('invalid physical page range %j is rejected without source changes', scope => {
  const model = fixture(), before = copy(model)
  assert.throws(() => setDocumentWatermarks(model, author(rule('invalid', scope)), context)); assert.deepEqual(model, before)
})

test('duplicate author identities and aggregate UTF-8 media/text budgets are validated before cloning', () => {
  assert.throws(() => normalizeDocumentWatermark(author(rule(), rule())), /重复/)
  const model = fixture(), watermark = createSheetWatermark('text', { content: '水'.repeat(32768) })
  model.watermark = author(...Array.from({ length: 256 }, (_, index) => ({ ...rule(`large-${index}`), watermark })))
  assert.throws(() => cloneDocument(model), /预算/)
})

test('section targets are validated before any author model mutation', () => {
  const model = fixture(), before = copy(model)
  assert.throws(() => setDocumentWatermarks(model, author(rule('missing', { kind: 'section', sectionId: 'gone' })), context))
  assert.deepEqual(model, before)
})

test('physical page scopes ignore logical PAGE resets while section/document objects retain their own matches', () => {
  const model = fixture(); model.watermark = author(rule('document'), rule('section', { kind: 'section', sectionId: 'second' }), rule('physical', { kind: 'pages', startPage: 2, endPage: 2 }))
  const layout = layoutDocument(model, measurer)
  assert.ok(layout.pages.length >= 2)
  const physical = layout.pages.filter(page => documentWatermarkRulesForPage(model, page).some(rule => rule.id === 'physical'))
  assert.deepEqual(physical.map(page => page.index), [1])
  assert.ok(layout.pages.filter(page => page.sectionId === 'second').every(page => documentWatermarkRulesForPage(model, page).some(rule => rule.id === 'section')))
  assert.ok(layout.pages.every(page => documentWatermarkRulesForPage(model, page).some(rule => rule.id === 'document')))
})

test.each([{ scope: 'document' }, { scope: 'section', targetId: 'second' }, { scope: 'entity', targetId: 'watermark:author' }, { scope: 'entity', targetId: 'second:header' }])('author edits honor %j denials before changing content', denial => {
  const model = fixture(); model.permissionRules = [{ id: 'denied', action: 'edit', effect: 'deny', userIds: [], ...denial }]
  const before = copy(model)
  assert.throws(() => executeDocumentCommand(model, selection, { id: DOCUMENT_WATERMARK_COMMAND, watermark: author(rule()) }, context))
  assert.deepEqual(model, before)
})

test('a section author edit is independent of a protected caret in a different section', () => {
  const model = fixture(); model.permissionRules = [{ id: 'first-only', scope: 'section', targetId: 'first', action: 'edit', effect: 'deny', userIds: [] }]
  const source = copy(model.blocks)
  assert.deepEqual(executeDocumentCommand(model, selection, { id: DOCUMENT_WATERMARK_COMMAND, watermark: author(rule('other', { kind: 'section', sectionId: 'second' })) }, context), selection)
  assert.equal(model.watermark.rules[0].scope.sectionId, 'second'); assert.deepEqual(model.blocks, source)
})

test('section removal preserves author identity and stack order on the surviving section, with atomic destination permission checks', () => {
  const model = fixture(); model.watermark = author(rule('first', { kind: 'section', sectionId: 'first' }), rule('second', { kind: 'section', sectionId: 'second' }))
  const caret = { anchor: { blockId: 'tail', offset: 0 }, focus: { blockId: 'tail', offset: 0 } }
  const denied = copy(model); denied.permissionRules = [{ id: 'dest-denied', scope: 'entity', targetId: 'first:header', action: 'edit', effect: 'deny', userIds: [] }]
  const original = copy(denied)
  assert.throws(() => executeDocumentCommand(denied, caret, { id: 'doc.command.delete', direction: -1 }, context))
  assert.deepEqual(denied, original)
  executeDocumentCommand(model, caret, { id: 'doc.command.delete', direction: -1 }, context)
  assert.deepEqual(model.watermark.rules.map(rule => [rule.id, rule.scope.sectionId]), [['first', 'first'], ['second', 'first']])
  assert.equal(model.blocks.some(block => block.id === 'second'), false)
})

test('reordering equal author objects still checks entity permissions and invalid section references are rejected at normalization', () => {
  const model = fixture(); model.watermark = author(rule('first'), rule('second'))
  model.permissionRules = [{ id: 'locked-order', scope: 'entity', targetId: 'watermark:first', action: 'edit', effect: 'deny', userIds: [] }]
  const before = copy(model)
  assert.throws(() => setDocumentWatermarks(model, author(...copy(model.watermark.rules).reverse()), context))
  assert.deepEqual(model, before)
  model.watermark = author(rule('dangling', { kind: 'section', sectionId: 'deleted' }))
  assert.throws(() => normalizeDocument(model))
})

test('denied author objects are omitted from page display without deleting persisted data', () => {
  const model = fixture(); model.watermark = author(rule())
  model.permissionRules = [{ id: 'private', scope: 'entity', targetId: 'watermark:author', action: 'view', effect: 'deny', userIds: [] }]
  assert.deepEqual(documentWatermarkRulesForPage(model, { index: 0, sectionId: 'first' }, context), [])
  assert.equal(model.watermark.rules.length, 1)
})

test('paper watermark layers are clipped to their physical page and remain separate from caret and instance overlays', () => {
  const model = fixture(), layout = layoutDocument(model, measurer), back = {}, front = {}, viewport = { width: 900, height: 600, scrollLeft: 15, scrollTop: 20, zoom: 125 }
  const scene = sceneFromDocument(model, layout, viewport, { selection, focused: true, caretVisible: true, composing: false, images: new Map(), authorWatermarks: new Map([[0, [
    { id: 'back', layer: 'behindText', source: back, sourceVersion: 2 }, { id: 'front', layer: 'inFrontOfText', source: front, sourceVersion: 4 }]]]) })
  const a = scene.commands.findIndex(command => command.source === back), b = scene.commands.findIndex(command => command.source === front), text = scene.commands.findIndex(command => command.kind === 'text')
  assert.ok(a >= 0 && a < text && b > text); assert.deepEqual(scene.commands[a].clip, { x: scene.commands[a].x, y: scene.commands[a].y, width: scene.commands[a].width, height: scene.commands[a].height })
  assert.equal(scene.commands[a].width, layout.pages[0].width * 1.25); assert.equal(scene.commands[b].sourceVersion, 4)
})

test('flat and wrapped envelopes reject source getters before command signatures execute them', () => {
  for (const wrapped of [false, true]) {
    let reads = 0
    const params = wrapped ? { unitId: context.documentId, command: { id: DOCUMENT_WATERMARK_COMMAND, watermark: author(rule()) }, selection } : { unitId: context.documentId, watermark: author(rule()) }
    Object.defineProperty(wrapped ? params.command : params, 'watermark', { enumerable: true, get: () => { reads++; return author(rule()) } })
    assert.throws(() => assertDocumentWatermarkCommandParams(params)); assert.equal(reads, 0)
  }
})

test('Facade and wrapped commands share one content history and public save/reopen author model', () => {
  const studio = new OfficeStudio({ document: fixture(), currentUserId: 'editor' }), doc = new FDocument(studio, context.documentId)
  studio.activateDocument(doc.id)
  try {
    doc.setInputSelection(selection); const marks = copy(doc.getInputMarks()), input = copy(doc.getInputState().location), original = copy(doc.getModel().blocks)
    assert.equal(doc.setWatermark(author(rule())), doc); assert.equal(history(studio, doc).undo, 1)
    assert.deepEqual(doc.getInputState().location, input); assert.deepEqual(doc.getInputMarks(), marks); assert.deepEqual(doc.getModel().blocks, original)
    doc.setWatermark(author(rule())); assert.equal(history(studio, doc).undo, 1)
    doc.undo(); assert.equal(doc.getWatermark(), undefined); doc.redo(); const saved = doc.save()
    assert.deepEqual(saved.officeStudio.watermark, doc.getWatermark())
    const reopened = new OfficeStudio({ document: saved, currentUserId: 'editor' })
    try { assert.deepEqual(new FDocument(reopened, doc.id).getWatermark(), doc.getWatermark()) } finally { reopened.dispose() }
    doc.executeCommand({ id: DOCUMENT_WATERMARK_COMMAND, watermark: null }, selection)
    assert.equal(doc.getWatermark(), undefined); assert.equal(history(studio, doc).undo, 2)
  } finally { studio.dispose() }
})

test('command cancellation and a Before hook input change cannot publish a stale author candidate', () => {
  const studio = new OfficeStudio({ document: fixture(), currentUserId: 'editor' }), doc = new FDocument(studio, context.documentId)
  studio.activateDocument(doc.id); doc.setInputSelection(selection)
  try {
    const original = copy(doc.getModel()), initial = history(studio, doc), cancel = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === DOCUMENT_WATERMARK_COMMAND) event.cancel = true })
    assert.throws(() => doc.setWatermark(author(rule()))); cancel.dispose(); assert.deepEqual(doc.getModel(), original); assert.deepEqual(history(studio, doc), initial)
    const change = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === DOCUMENT_WATERMARK_COMMAND) doc.setInputSelection({ anchor: { blockId: 'body', offset: 2 }, focus: { blockId: 'body', offset: 2 } }) })
    assert.throws(() => doc.setWatermark(author(rule()))); change.dispose(); assert.deepEqual(doc.getModel(), original); assert.deepEqual(history(studio, doc), initial)
  } finally { studio.dispose() }
})

test('validated native payloads map actual section indices and permit relocated safe OPC header paths', () => {
  const model = fixture()
  applyImportedDocumentWatermark(model, { version: 1, author: author(rule('native', { kind: 'section', sectionId: 'old-marker' })), sectionIndices: { native: 1 }, projections: [{
    partName: 'relocated/headers/header.data', drawingId: '12', relationshipId: 'rId1', nativeSignature: '1234567890abcdef', mediaSignature: 'fedcba0987654321' }] })
  assert.equal(model.watermark.rules[0].scope.sectionId, 'second'); assert.equal(model.metadata.nativeDocumentWatermarkSource.projections[0].partName, 'relocated/headers/header.data')
})
