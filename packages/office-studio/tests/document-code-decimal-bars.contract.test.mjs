// Deferred decimal/bar layout and rendering contracts; no browser/Office run.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createRun } from '../src/features/document/model/document-model.ts'
import { captureDocumentCodeTabSource, documentCodeTabGrid } from '../src/features/document/code-blocks/document-code-tabs.ts'
import { documentCodeDecimalAnchor, documentCodeDecimalFormat } from '../src/features/document/code-blocks/document-code-decimal.ts'
import { measureDocumentParagraphLines } from '../src/features/document/layout/document-paragraph-layout.ts'
import { wrapRuns, positionLine } from '../src/features/document/layout/document-text-layout.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { translateDocumentLine } from '../src/features/document/layout/document-block-measurement.ts'
import { documentCodeScrollRegions, projectDocumentCodeScroll } from '../src/features/document/layout/document-code-scroll.ts'
import { sceneFromDocument } from '../src/features/document/rendering/document-scene.ts'
import { layoutDocumentAuxiliaryBlocks } from '../src/features/document/layout/document-auxiliary-layout.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { EMPTY_SECTION_HEADER_FOOTER } from '../src/features/document/services/section-header-footer.ts'

const code = { language: 'plain', showLineNumbers: false, tabSize: 4, wrap: false }
const measurer = { measure: (text, font) => text.length * Number(font.match(/([\d.]+)px/)[1]) / 2 }
function paragraph(text, stops, id = 'p') {
  const p = { ...createParagraph(text, { fontFamily: 'Courier New', fontSize: 12 }), id }
  p.metadata.source = { details: { style: { tabStops: stops }, sourceFormat: { version: 1, propertiesXml: '<w:pPr/>' } } }
  captureDocumentCodeTabSource(p, code, 450)
  return p
}
const container = (p, id = 'code') => ({ ...createParagraph(), id, type: 'code', runs: [], children: [p], code: { ...code } })
function positioned(p, locale = 'en-US') {
  const grid = documentCodeTabGrid(p, 4, 32, locale)
  const raw = wrapRuns(p.runs, 800, measurer, false, undefined, undefined, undefined, { tabSize: 4, softWrap: false, codeTabGrid: grid })[0]
  return positionLine(raw, { blockId: p.id }, 20, 30, 800, 24, 0, 'left', false)
}

test.each([
  ['12.50 kg', 'en-US', 2], ['12,50 kg', 'de-DE', 2], ['EUR -1,234 kg', 'en-US', 10],
  ['1\u202f234 kg', 'fr-FR', 5], ['من ١٢٫٥', 'ar-EG', 5], ['no number', 'en-US', 9], ['12kg 34', 'en-US', 2],
])('decimal anchor for %s uses platform symbols and the first numerical value', (text, locale, offset) => {
  assert.equal(documentCodeDecimalAnchor(text, documentCodeDecimalFormat(locale)), offset)
})

test('decimal positioning measures all fonts before the separator and preserves source offsets', () => {
  const p = paragraph('i\tEUR 123.45 kg', [{ alignment: 'decimal', positionTwips: 1800 }])
  p.runs = [createRun('i\tEUR ', { fontFamily: 'Courier New', fontSize: 12 }), createRun('123.45 kg', { fontFamily: 'Arial', fontSize: 24 })]
  captureDocumentCodeTabSource(p, code, 450)
  const line = positioned(p), decimal = line.glyphs.find(glyph => glyph.text === '.')
  assert.equal(decimal.x, 140); assert.equal(decimal.offset, 9); assert.equal(line.glyphs.find(glyph => glyph.text === '\t').end, 2)
})

test('comma decimal and grouping use their actual first separator', () => {
  const p = paragraph('i\t1.234,50 EUR', [{ alignment: 'decimal', positionTwips: 1800 }])
  assert.equal(positioned(p, 'de-DE').glyphs.find(glyph => glyph.text === ',').x, 140)
})

test('without a decimal symbol only the first numerical value anchors, leaving following text after the stop', () => {
  const p = paragraph('i\tEUR 12kg 34', [{ alignment: 'decimal', positionTwips: 1800 }])
  assert.equal(positioned(p).glyphs.find(glyph => glyph.text === 'k').x, 140)
})

test('native bars exist without tabs, consume no width, survive font edits and translate as decoration', () => {
  const p = paragraph('abc', [{ alignment: 'bar', positionTwips: 1200 }, { alignment: 'bar', positionTwips: 1800 }])
  const raw = measureDocumentParagraphLines(p, undefined, 400, measurer, undefined, code).lines[0]
  assert.equal(raw.width, 24); assert.deepEqual(raw.tabBars, [80, 120]); assert.equal(raw.glyphs.length, 3)
  const line = positionLine(raw, { blockId: p.id }, 20, 30, 400, 24, 0, 'center', false)
  assert.deepEqual(line.tabBars, [100, 140]); assert.deepEqual(translateDocumentLine(line, 35, 12).tabBars, [135, 175])
  p.runs[0].fontSize = 18
  assert.deepEqual(documentCodeTabGrid(p, 4, 48).barsPx, [80, 120])
  assert.equal(p.runs[0].text, 'abc')
})

test('bars never become positioning stops for real tabs or suppress the native default interval', () => {
  const p = paragraph('i\tA', [{ alignment: 'bar', positionTwips: 300 }])
  const line = positioned(p)
  assert.equal(line.glyphs.find(glyph => glyph.text === 'A').x, 50); assert.deepEqual(line.tabBars, [40])
})

test('bar geometry reaches code overflow, scroll projection, page arrangement and clipped scene strokes', () => {
  const p = paragraph('short', [{ alignment: 'bar', positionTwips: 18000 }]), model = { ...createBlankDocument(), blocks: [container(p)] }
  const layout = layoutDocument(model, measurer), region = documentCodeScrollRegions(layout)[0], original = layout.lines.find(line => line.tabBars?.length)
  assert.ok(region.maxScroll > 0)
  const projected = projectDocumentCodeScroll(layout, { [region.key]: region.maxScroll }), line = projected.lines.find(line => line.tabBars?.length)
  assert.equal(line.tabBars[0], original.tabBars[0] - region.maxScroll); assert.notEqual(line, original); assert.ok(line.clip)
  const scene = sceneFromDocument(model, projected, { width: 900, height: 700, scrollLeft: 0, scrollTop: 0, zoom: 100 }, {
    selection: { anchor: { blockId: p.id, offset: 0 }, focus: { blockId: p.id, offset: 0 } }, focused: false, caretVisible: false, composing: false, images: new Map() })
  assert.ok(scene.commands.some(command => command.kind === 'line' && command.x1 === command.x2 && command.y2 > command.y1 && command.clip))
  assert.equal(p.metadata.tabBars, undefined); assert.equal(model.metadata.tabBars, undefined)
})

test('stored header and note block hosts receive the same bar geometry without adding logical characters', () => {
  const model = createBlankDocument(), header = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [container(paragraph('header', [{ alignment: 'bar', positionTwips: 1200 }], 'header-p'), 'header-code')] }).content
  model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, header: 'header', storyContent: { header } } }
  const note = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [container(paragraph('note', [{ alignment: 'bar', positionTwips: 1200 }], 'note-p'), 'note-code')] }, 'display').content
  model.footnotes = { n: { id: 'n', text: 'note', content: note } }
  for (const host of [{ kind: 'story', sectionId: 'first', story: 'header' }, { kind: 'note', noteKind: 'footnote', noteId: 'n' }]) {
    const content = layoutDocumentAuxiliaryBlocks(model, host, { x: 40, y: 30, width: 400, height: 500 }, 0, 1, 1, measurer)
    assert.ok(content.lines.some(line => line.tabBars?.length === 1))
    assert.equal(content.lines.flatMap(line => line.glyphs).some(glyph => glyph.text === '\t'), false)
  }
})

test('mixed physical page widths center bar coordinates with the paragraph exactly once', () => {
  const first = paragraph('first', [{ alignment: 'bar', positionTwips: 1200 }], 'first-p'), second = paragraph('second', [{ alignment: 'bar', positionTwips: 1200 }], 'second-p')
  const model = createBlankDocument(); model.page = { ...model.page, width: 620 }
  model.blocks = [container(first, 'first-code'), { ...createParagraph(), id: 'next', type: 'sectionBreak', runs: [], sectionBreak: { type: 'nextPage', setup: { width: 800 } } }, container(second, 'second-code')]
  const layout = layoutDocument(model, measurer)
  for (const id of [first.id, second.id]) {
    const line = layout.lines.find(line => (line.target.cellBlockId ?? line.target.blockId) === id), page = layout.pages[line.page]
    assert.equal(line.tabBars[0] - page.content.x, 92)
    assert.equal(line.tabBars[0] - line.x, 80)
  }
})
