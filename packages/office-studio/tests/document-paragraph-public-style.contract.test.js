import assert from 'node:assert/strict'
import { afterEach, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'
import * as domain from '../src/domain/model.ts'
import * as modelUtils from '../src/features/document/model/document-model.ts'
import * as codec from '../src/api/document-body-codec.ts'
import { documentParagraphTabs } from '../src/features/document/layout/document-paragraph-tabs.ts'
import * as layout from '../src/features/document/layout/document-layout.ts'
import * as borders from '../src/features/document/model/document-horizontal-line.ts'
import * as segments from '../src/api/document-segments.ts'
import * as sections from '../src/features/document/services/section-header-footer.ts'

const studios = new Set(), copy = value => structuredClone(value)
afterEach(() => { for (const studio of studios) studio.dispose(); studios.clear() })
const paragraph = (id, text = id) => ({ ...modelUtils.createParagraph(text), id })
const edge = (color = '#123456') => ({ width: 0.5, padding: 4, color: { rgb: color }, dashStyle: 1, style: 'double', future: 'retained' })
const allEdges = () => Object.fromEntries(['Top', 'Left', 'Bottom', 'Right', 'Between'].map(side => ['border' + side, edge()]))
const selection = id => ({ anchor: { blockId: id, offset: 0 }, focus: { blockId: id, offset: 0 } })
const history = (studio, id) => studio.editor.history.units[id].undo.length
function open(value = { ...domain.createBlankDocument(), id: 'public-paragraph-style', blocks: [paragraph('a', 'Author'), paragraph('b', 'Tail')] }) {
  const studio = new OfficeStudio({ document: value, currentUserId: 'editor' }); studios.add(studio); studio.activateDocument(value.id)
  return { studio, document: new FDocument(studio, value.id) }
}

test('the fixed setStyle command applies all five edges and text formatting in one real history/event and public save/reopen', () => {
  const { studio, document } = open(), before = copy(document.getModel()), events = []
  document.setInputSelection(selection('b'))
  const input = copy(document.getInputState().location)
  studio.events.addEvent('CommandExecuted', event => events.push(event.id))
  const style = { ...allEdges(), horizontalAlign: 2, spaceAbove: { v: 9, u: 3 }, textStyle: { fs: 18, bl: 1 }, keepNext: 0 }
  assert.equal(document.getParagraph('a').setStyle(style), true)
  assert.equal(history(studio, document.id), 1); assert.deepEqual(events, ['doc.command.update-paragraph-style'])
  assert.deepEqual(document.getInputState().location, input)
  const changed = document.getModel().blocks[0]
  assert.equal(changed.style.align, 'center'); assert.equal(changed.style.spaceBefore, 9); assert.equal(changed.style.keepNext, false)
  assert.equal(changed.runs[0].fontSize, 18); assert.equal(changed.runs[0].bold, true)
  const publicParagraph = document.getBody().paragraphs.find(paragraph => paragraph.paragraphId === 'a')
  for (const field of borders.DOCUMENT_PARAGRAPH_BORDER_FIELDS) assert.deepEqual(publicParagraph.paragraphStyle[field], style[field])
  assert.equal(document.undo(), true); assert.deepEqual(document.getModel().blocks, before.blocks)
  assert.equal(document.redo(), true)
  const saved = document.save(), reopened = open(saved).document
  assert.equal(reopened.getParagraph('a').getText(), 'Author')
  for (const field of borders.DOCUMENT_PARAGRAPH_BORDER_FIELDS) assert.deepEqual(reopened.getBody().paragraphs[0].paragraphStyle[field], style[field])
  assert.ok(layout.layoutDocument(reopened.getModel(), { measure: text => text.length * 8 }).dividers.some(rule => rule.paragraphBorderSide === 'left'))
})

test('the existing local paragraph command accepts five edges in their original source without adding a second style authority', () => {
  const { studio, document } = open(), value = allEdges()
  assert.equal(document.getParagraph('a').setParagraphStyle({ align: 'right', ...value }), true)
  const block = document.getModel().blocks[0]
  assert.equal(block.style.align, 'right')
  for (const field of borders.DOCUMENT_PARAGRAPH_BORDER_FIELDS) {
    assert.equal(Object.hasOwn(block.style, field), false)
    assert.deepEqual(block.metadata.univerBodyParagraphSource.paragraph.paragraphStyle[field], value[field])
  }
  assert.equal(history(studio, document.id), 1)
  assert.equal(document.getParagraph('a').setParagraphStyle({ borderLeft: null, borderTop: { width: 0 } }), true)
  const measured = layout.layoutDocument(document.getModel(), { measure: text => text.length * 8 })
  assert.equal(measured.dividers.some(rule => rule.blockId === 'a' && ['left', 'top'].includes(rule.paragraphBorderSide)), false)
})

test('direct public command guards exact paragraph identity and stream bounds, with stale handles returning false', () => {
  const { studio, document } = open(), info = document.getParagraph('a').getInfo(), initial = copy(document.getModel())
  const input = { unitId: document.id, paragraphId: 'a', startOffset: info.startOffset, endOffset: info.endOffset, style: allEdges() }
  for (const patch of [{ startOffset: 1 }, { endOffset: info.endOffset + 1 }, { paragraphId: 'missing' }]) {
    assert.equal(studio.executeCommandSync('doc.command.update-paragraph-style', { ...input, ...patch }), false)
  }
  assert.deepEqual(document.getModel(), initial); assert.equal(history(studio, document.id), 0)
  assert.equal(studio.executeCommandSync('doc.command.update-paragraph-style', input), true)
  const handle = document.getParagraph('a')
  assert.equal(document.replaceRange(0, document.getParagraph('b').getInfo().startOffset, ''), true)
  assert.equal(handle.setStyle(allEdges()), false)
})

test('table paragraphs and header segments use their real owners and preserve unrelated body source through history', () => {
  const value = { ...domain.createBlankDocument(), id: 'public-paragraph-style', blocks: [paragraph('a', 'Body')] }
  const table = modelUtils.createTable(1, 1); table.rows[0].cells[0].blocks = [paragraph('cell', 'Cell')]
  value.blocks.push({ ...paragraph('table', ''), type: 'table', runs: [], metadata: { table } })
  value.sectionHeaderFooters = { first: { ...sections.EMPTY_SECTION_HEADER_FOOTER, header: 'Header',
    storyContent: { header: { blocks: [paragraph('header', 'Header')], runs: [], paragraphs: [] } } } }
  const { studio, document } = open(value), host = { kind: 'story', sectionId: 'first', story: 'header' }
  const segment = segments.documentSegmentIdForHost(document.getModel(), host), body = copy(document.getModel().blocks[0])
  assert.equal(document.getParagraph('cell').setStyle(allEdges()), true)
  assert.equal(document.getParagraph('header', segment).setStyle({ ...allEdges(), textStyle: { it: 1 } }), true)
  assert.deepEqual(document.getModel().blocks[0], body); assert.equal(history(studio, document.id), 2)
  assert.equal(document.getBody(segment).paragraphs[0].paragraphStyle.borderTop.width, 0.5)
  assert.equal(document.undo(), true); assert.equal(document.getBody(segment).paragraphs[0].paragraphStyle.borderTop, undefined)
  assert.equal(document.redo(), true); assert.equal(document.getBody(segment).paragraphs[0].paragraphStyle.borderTop.width, 0.5)
})

test('public style rejects invalid values atomically and preserves false pagination overrides', () => {
  const { studio, document } = open(), initial = copy(document.getModel())
  for (const style of [{ borderTop: { width: -1 } }, { borderLeft: { padding: -1 } }, { borderBottom: { dashStyle: 4 } },
    { borderRight: 3 }, { borderTop: { width: 'bad' } }, { borderBetween: { color: { th: 99 } } }, { borderLeft: { style: '' } },
    { keepLines: false }, { unknownParagraphField: 1 }, { textStyle: { fs: -1 }, ...allEdges() }]) {
    assert.throws(() => document.getParagraph('a').setStyle(style))
    assert.deepEqual(document.getModel(), initial); assert.equal(history(studio, document.id), 0)
  }
  assert.equal(document.getParagraph('a').setStyle({ keepLines: 1, keepNext: 1, widowControl: 1, pageBreakBefore: 1 }), true)
  assert.equal(document.getParagraph('a').setStyle({ keepLines: 0, keepNext: 0, widowControl: 0, pageBreakBefore: 0 }), true)
  for (const field of ['keepLines', 'keepNext', 'widowControl', 'pageBreakBefore']) assert.equal(document.getBody().paragraphs[0].paragraphStyle[field], 0)
})

test('ACL denial and locked content controls reject combined public text and border changes without partial mutations', () => {
  for (const lock of ['permission', 'control']) {
    const value = { ...domain.createBlankDocument(), id: 'public-paragraph-style', blocks: [paragraph('a', 'Author'), paragraph('b', 'Tail')] }
    if (lock === 'permission') value.permissionRules = [{ id: 'deny', scope: 'paragraph', targetId: 'a', action: 'edit', effect: 'deny', userIds: [] }]
    else value.contentControls = [{ id: 'locked', type: 'richText', blockId: 'a', startOffset: 0, endOffset: 6, lock: 'contentLocked', metadata: {} }]
    const { studio, document } = open(value), before = copy(document.getModel())
    assert.throws(() => document.getParagraph('a').setStyle({ ...allEdges(), textStyle: { bl: 1 } }))
    assert.deepEqual(document.getModel(), before); assert.equal(history(studio, document.id), 0)
  }
})

test('late BeforeCommandExecute parameter edits and document mutations cannot redirect the public paragraph target', () => {
  for (const kind of ['params', 'model']) {
    const { studio, document } = open(), cancel = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id !== 'doc.command.update-paragraph-style') return
      if (kind === 'params') event.params.style.borderTop.width = 8
      else document.setName('Changed by observer')
    })
    assert.throws(() => document.getParagraph('a').setStyle(allEdges()))
    assert.equal(document.getBody().paragraphs[0].paragraphStyle.borderTop, undefined)
    assert.equal(history(studio, document.id), kind === 'params' ? 0 : 1)
    cancel.dispose()
  }
})

test('empty styled paragraphs stay editable and public paragraph extensions survive saving without entering local geometry', () => {
  const { document } = open({ ...domain.createBlankDocument(), id: 'public-paragraph-style', blocks: [paragraph('a', '')] })
  const style = { ...allEdges(), textStyle: { fs: 20, bl: 1 }, paragraphMarkTextStyle: { it: 1 }, fontAlign: 'center',
    tabStops: [{ offset: 120, alignment: 3 }], contextualSpacing: 0, shading: { backgroundColor: { rgb: '#eeeeee' } } }
  assert.equal(document.getParagraph('a').setStyle(style), true)
  const body = document.getBody(), block = document.getModel().blocks[0]
  assert.equal(block.type, 'paragraph'); assert.equal(block.runs[0].fontSize, 20); assert.equal(block.runs[0].bold, true)
  for (const field of ['fontAlign', 'tabStops', 'contextualSpacing', 'shading', 'paragraphMarkTextStyle']) assert.deepEqual(body.paragraphs[0].paragraphStyle[field], style[field])
  const reopened = codec.decodeDocumentBody(body).content.blocks[0]
  assert.equal(reopened.type, 'paragraph'); assert.equal(reopened.metadata.univerBodyParagraphSource.paragraph.paragraphStyle.borderRight.width, 0.5)
})

function tabGeometry(model, id) {
  const line = layout.layoutDocument(model, { measure: text => [...text].length * 8 }).lines.find(item => item.target.blockId === id)
  return line.glyphs.filter(glyph => glyph.text === '\t').map(glyph => ({ positionPx: glyph.tab.positionPx,
    width: glyph.width, alignment: glyph.tab.alignment, leader: glyph.tab.leader }))
}

test('public setStyle applies a paragraph tab destination and a paragraph-specific grid through history and snapshot reopen', () => {
  const value = { ...domain.createBlankDocument(), id: 'public-tab-grid', blocks: [paragraph('a', 'A\tB\tC'), paragraph('b', 'A\tB')] }
  value.metadata.documentStyle = { defaultTabStop: 48 }
  const { document, studio } = open(value)
  const style = { defaultTabStop: 30, tabStops: [{ offset: 72, alignment: 3, leader: 2 }] }
  assert.equal(document.getParagraph('a').setStyle(style), true)
  assert.equal(history(studio, document.id), 1)
  const expected = [{ positionPx: 72, width: 56, alignment: 'right', leader: 'dots' }, { positionPx: 90, width: 18, alignment: 'left', leader: 'none' }]
  assert.deepEqual(tabGeometry(document.getModel(), 'a'), expected)
  assert.equal(tabGeometry(document.getModel(), 'b')[0].positionPx, 48)
  assert.equal(document.undo(), true)
  assert.deepEqual(tabGeometry(document.getModel(), 'a').map(tab => tab.positionPx), [48, 96])
  assert.equal(document.redo(), true)
  const reopened = open(document.save()).document
  assert.deepEqual(reopened.getBody().paragraphs.find(item => item.paragraphId === 'a').paragraphStyle.tabStops, style.tabStops)
  assert.deepEqual(tabGeometry(reopened.getModel(), 'a'), expected)
})

test('inherited public tab declarations merge by offset before direct clear and default-step overrides', () => {
  const styles = { parent: { paragraphStyle: { defaultTabStop: 35, tabStops: [{ offset: 50, alignment: 3, leader: 2 }, { offset: 80, alignment: 1 }] } },
    child: { basedOn: 'parent', paragraphStyle: { tabStops: [{ offset: 50, alignment: 1, clear: true }, { offset: 110, alignment: 1 }] } } }
  const { content } = codec.decodeDocumentBody({ dataStream: 'A\tB\tC\tD\r\n', paragraphs: [
    { startIndex: 7, paragraphId: 'a', styleId: 'child', paragraphStyle: { defaultTabStop: 0 } },
  ] }, {}, { styles })
  const model = { ...domain.createBlankDocument(), blocks: content.blocks }
  assert.deepEqual(tabGeometry(model, 'a'), [{ positionPx: 80, width: 72, alignment: 'left', leader: 'none' },
    { positionPx: 110, width: 22, alignment: 'left', leader: 'none' }, { positionPx: 118, width: 0, alignment: 'left', leader: 'none' }])
})

test('fixed tab stops retain inheritance and an explicit off switch through history and public snapshots', () => {
  const styles = { base: { paragraphStyle: { fixedTabStops: 1, tabStops: [{ offset: 36, alignment: 1 }] } }, child: { basedOn: 'base' } }
  const { document, studio } = open({ id: 'fixed-tabs', styles, body: { dataStream: 'A\tB\rC\tD\r\n', paragraphs: [
    { startIndex: 3, paragraphId: 'a', styleId: 'child' }, { startIndex: 7, paragraphId: 'b', styleId: 'child' },
  ] } })
  const flags = doc => doc.getModel().blocks.map(block => documentParagraphTabs(block).grid.fixedTabStops === true)
  const authored = doc => doc.getBody().paragraphs.map(item => item.paragraphStyle.fixedTabStops)
  assert.deepEqual(flags(document), [true, true])
  assert.throws(() => document.getParagraph('a').setStyle({ fixedTabStops: 2 }), /fixedTabStops/)
  assert.equal(document.getParagraph('a').setStyle({ fixedTabStops: 0 }), true)
  assert.equal(history(studio, document.id), 1)
  assert.deepEqual(flags(document), [false, true])
  assert.equal(document.undo(), true)
  assert.deepEqual(authored(document), [undefined, undefined])
  assert.equal(document.redo(), true)
  const reopened = open(document.save()).document
  assert.deepEqual(authored(reopened), [0, undefined])
  assert.deepEqual(flags(reopened), [false, true])
  assert.equal(reopened.getParagraph('a').setStyle({ fixedTabStops: 1 }), true)
  assert.deepEqual(authored(reopened), [1, undefined])
})
