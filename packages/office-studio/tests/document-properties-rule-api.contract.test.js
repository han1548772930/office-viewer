import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
let server, OfficeStudio, FDocument, domain, model, sections, layout
const studios = new Set(), copy = value => structuredClone(value)
beforeAll(async () => {
  server = await createServer({ configFile: process.cwd() + '/vite.config.ts', root: process.cwd(), cacheDir: 'node_modules/.vite/document-properties-rule-api',
    optimizeDeps: { noDiscovery: true }, server: { middlewareMode: true, hmr: false, ws: false, watch: null }, appType: 'custom', logLevel: 'error' })
  ;({ OfficeStudio } = await server.ssrLoadModule('/packages/office-studio/src/api/office-studio.ts'))
  ;({ FDocument } = await server.ssrLoadModule('/packages/office-studio/src/api/facade.ts'))
  ;[domain, model, sections, layout] = await Promise.all(['domain/model', 'features/document/model/document-model',
    'features/document/services/section-header-footer', 'features/document/layout/document-layout']
    .map(path => server.ssrLoadModule('/packages/office-studio/src/' + path + '.ts')))
})
afterEach(() => { for (const studio of studios) studio.dispose(); studios.clear() })
afterAll(async () => { await server?.close() })
const paragraph = (id, text = id) => ({ ...model.createParagraph(text), id })
const selection = (id, offset = 0) => ({ anchor: { blockId: id, offset }, focus: { blockId: id, offset } })
function open(input = { ...domain.createBlankDocument(), id: 'properties-rule', blocks: [paragraph('a', 'Alpha'), paragraph('tail', 'Tail')] }) {
  const studio = new OfficeStudio({ document: input, currentUserId: 'owner' }); studios.add(studio); studio.activateDocument(input.id)
  return { studio, document: new FDocument(studio, input.id) }
}

test('public document flavor distinguishes explicit unspecified, traditional and modern', () => {
  for (const flavor of [0, 1, 2]) {
    const { document } = open({ id: 'properties-rule', documentStyle: { documentFlavor: flavor }, body: { dataStream: 'Text\r\n', paragraphs: [{ startIndex: 4, paragraphId: 'a' }] } })
    assert.equal(document.getDocumentFlavor(), flavor); assert.equal(document.isTraditional(), flavor === 1); assert.equal(document.isModern(), flavor === 2)
  }
  assert.equal(open().document.isTraditional(), true)
})

test('document header/footer properties and page variants create real addressable segments in one history per change', () => {
  const { studio, document } = open()
  assert.equal(document.setHeaderFooterOptions({ useFirstPageHeaderFooter: 1, evenAndOddHeaders: 1, marginHeader: 36, marginFooter: 40 }), true)
  assert.deepEqual(document.getHeaderFooterOptions(), { useFirstPageHeaderFooter: 1, evenAndOddHeaders: 1, marginHeader: 36, marginFooter: 40 })
  const firstHeader = document.ensurePageHeader(0), evenHeader = document.ensurePageHeader(1), defaultHeader = document.ensurePageHeader(2)
  assert.equal(new Set([firstHeader, evenHeader, defaultHeader]).size, 3)
  assert.equal(document.ensurePageHeader(0), firstHeader); assert.equal(document.ensurePageHeader(3), evenHeader)
  const footers = [0, 1, 2].map(page => document.ensurePageFooter(page))
  assert.equal(new Set(footers).size, 3)
  document.appendParagraph('First header', firstHeader)
  assert.equal(document.findParagraphByText('First header', firstHeader).getText(), 'First header')
  const saved = document.save(), reopened = open(saved).document
  assert.equal(reopened.ensurePageHeader(0), firstHeader); assert.deepEqual(reopened.getHeaderFooterOptions(), document.getHeaderFooterOptions())
  assert.equal(studio.editor.history.units[document.id].undo.length, 8)
})

test('unspecified document permits legacy header/footer APIs while modern document rejects mutations', () => {
  const base = { id: 'properties-rule', documentStyle: { documentFlavor: 0 }, body: { dataStream: 'Text\r\n', paragraphs: [{ startIndex: 4, paragraphId: 'a' }] } }
  const unspecified = open(base).document
  assert.equal(unspecified.setHeaderFooterOptions({ marginHeader: 24 }), true); assert.ok(unspecified.ensurePageHeader())
  assert.equal(unspecified.getDocumentFlavor(), 0)
  base.documentStyle.documentFlavor = 2
  const modern = open(base).document, before = copy(modern.getModel())
  assert.throws(() => modern.ensurePageHeader(), /modern/); assert.throws(() => modern.setHeaderFooterOptions({ marginHeader: 24 }), /modern/)
  assert.deepEqual(modern.getModel(), before)
})

test('horizontal rule insertion at a paragraph start returns a real removable border paragraph and preserves the existing ID', () => {
  const { studio, document } = open(), retained = document.getParagraph('a'), rule = document.insertHorizontalRule(0)
  assert.ok(rule); assert.equal(rule.getText(), ''); assert.notEqual(rule.getId(), retained.getId())
  assert.equal(retained.getText(), 'Alpha'); assert.equal(retained.getInfo().paragraphIndex, 1)
  const raw = document.getBody().paragraphs.find(paragraph => paragraph.paragraphId === rule.getId())
  assert.deepEqual(raw.paragraphStyle.borderBottom, { padding: 5, color: { rgb: '#CDD0D8' }, width: 1, dashStyle: 1 })
  const reloaded = open(document.save()).document
  assert.equal(reloaded.getParagraph(rule.getId()).getText(), '')
  assert.ok(layout.layoutDocument(reloaded.getModel(), { measure: text => text.length * 8 }).dividers.some(line => line.blockId === rule.getId() && line.paragraphBorderSide === 'bottom'))
  assert.equal(studio.editor.history.units[document.id].undo.length, 1)
  assert.equal(rule.remove(), true); assert.equal(retained.getText(), 'Alpha'); assert.throws(() => rule.getInfo(), /not found/)
  assert.equal(document.undo(), true); assert.equal(rule.getText(), '')
})

test('middle-text horizontal rule assigns the inserted CR to the prefix and retains the original right-side paragraph', () => {
  const { document } = open(), retained = document.getParagraph('a')
  const rule = document.insertHorizontalRule(2, { width: 2, padding: 3, color: { rgb: '#123456' }, dashStyle: 3 })
  assert.equal(rule.getText(), 'Al'); assert.equal(retained.getText(), 'pha')
  assert.equal(document.getBody().dataStream, 'Al\rpha\rTail\r\n')
  assert.equal(rule.getInfo().paragraph.paragraphStyle.borderBottom.width, 2)
  assert.equal(retained.getInfo().paragraph.paragraphStyle.borderBottom, undefined)
  assert.equal(document.undo(), true); assert.equal(retained.getText(), 'Alpha')
})

test('horizontal rule insertion maps a retained caret and typing marks to the right source paragraph', () => {
  const { document } = open()
  document.setInputSelection(selection('a', 4)); document.executeCommand({ id: 'doc.command.format-text', patch: { bold: true } }, selection('a', 4))
  const marks = copy(document.getInputState().marks)
  document.insertHorizontalRule(2)
  assert.equal(document.getInputState().location.selection.focus.blockId, 'a'); assert.equal(document.getInputState().location.selection.focus.offset, 2)
  assert.deepEqual(document.getInputState().marks, marks); assert.equal(document.getInputState().valid, true)
})

test('header horizontal rule uses its segment owner and leaves the body and footer intact through save/reopen', () => {
  const { document } = open(), header = document.ensurePageHeader(), footer = document.ensurePageFooter()
  const text = document.appendParagraph('Header', header), body = copy(document.getModel().blocks), footerBody = copy(document.getBody(footer))
  const rule = document.insertHorizontalRule(text.getRange().startOffset, { width: 0.75, padding: 2, color: { th: 4 }, dashStyle: 1 }, header)
  assert.ok(rule); assert.equal(rule.getSegmentId(), header)
  assert.deepEqual(document.getModel().blocks, body); assert.deepEqual(document.getBody(footer), footerBody)
  assert.equal(open(document.save()).document.getParagraph(rule.getId(), header).getText(), '')
})

test('invalid borders and protected paragraph insertion reject atomically without creating a decorative placeholder', () => {
  const { studio, document } = open(), before = copy(document.getModel())
  for (const border of [{ width: -1 }, { padding: -2 }, { color: { th: 99 } }, { dashStyle: 9 }]) {
    assert.throws(() => document.insertHorizontalRule(0, border)); assert.deepEqual(document.getModel(), before)
  }
  assert.equal(studio.editor.history.units[document.id].undo.length, 0)
  const protectedModel = copy(before); protectedModel.contentControls = [{ id: 'lock', type: 'richText', blockId: 'a', startOffset: 0, endOffset: 5, lock: 'contentLocked', metadata: {} }]
  const locked = open(protectedModel).document, protectedBefore = copy(locked.getModel())
  assert.throws(() => locked.insertHorizontalRule(2)); assert.deepEqual(locked.getModel(), protectedBefore)
})
