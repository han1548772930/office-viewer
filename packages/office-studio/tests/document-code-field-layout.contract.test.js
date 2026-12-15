import { setDocumentImageAtom } from '../src/features/document/images/document-image-atom.ts'
// Deferred real field/Code/auxiliary geometry contracts. No execution in this batch.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createRun, createTable, runText } from '../src/features/document/model/document-model.ts'
import { setDocumentTextFields } from '../src/features/document/model/document-text-fields.ts'
import { resolveDocumentPageFieldResult } from '../src/features/document/model/document-page-field-result.ts'
import { captureDocumentCodeTabSource } from '../src/features/document/code-blocks/document-code-tabs.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { EMPTY_SECTION_HEADER_FOOTER } from '../src/features/document/services/section-header-footer.ts'
import { layoutDocumentAuxiliaryBlocks } from '../src/features/document/layout/document-auxiliary-layout.ts'
import { documentStoryCaretRect, hitTestDocumentStory } from '../src/features/document/layout/document-layout.ts'

const code = { language: 'plain', showLineNumbers: false, tabSize: 4, wrap: false }
const measurer = { measure: (text, font) => text.length * Number(font.match(/([\d.]+)px/)[1]) / 2 }
const separator = new Intl.NumberFormat().formatToParts(1.1).find(part => part.type === 'decimal').value
const bounds = { x: 40, y: 30, width: 500, height: 450 }, host = { kind: 'story', sectionId: 'first', story: 'header' }
function paragraph(cache = '8888', instruction = 'PAGE \\*ROMAN', kind = 'PAGE', prefix = '', tail = separator + '50 kg') {
  const p = { ...createParagraph(prefix + cache + tail, { fontFamily: 'Courier New', fontSize: 12 }), id: 'field-p' }
  Object.assign(p.style, { align: 'center', spaceBefore: 0, spaceAfter: 0, wordWrap: true })
  p.metadata.source = { details: { style: { tabStops: [{ alignment: 'decimal', positionTwips: 1800 }] }, sourceFormat: { version: 1, propertiesXml: '<w:pPr/>' } } }
  setDocumentTextFields(p, [{ id: 'page', field: kind, instruction, cachedResult: cache, startOffset: prefix.length, endOffset: prefix.length + cache.length }])
  captureDocumentCodeTabSource(p, code, 720)
  return p
}
function documentWith(p, config = code, extra = []) {
  const root = { ...createParagraph(), id: 'field-code', type: 'code', runs: [], children: [p, ...extra], code: { ...config } }
  const content = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [root] }).content
  const model = createBlankDocument()
  model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, header: runText(content.runs), storyContent: { header: content } } }
  return model
}
const output = (model, page = 16, total = 28, area = bounds) => layoutDocumentAuxiliaryBlocks(model, host, area, 0, page, total, measurer)
const linesFor = content => content.lines.filter(line => line.target.blockId === 'field-p')

test('vertical header and footer combs map expanded page values back to source cells and caret stops', () => {
  for (const story of ['header', 'footer']) for (const direction of ['tbRlV', 'tbLrV', 'btLr']) {
    const p = paragraph('1', 'PAGE', 'PAGE', '', 'XY')
    Object.assign(p.style, { align: 'left' })
    const table = createTable(1, 1), row = table.rows[0]
    table.columnWidths = [140]
    row.height = 140
    row.heightRule = 'exact'
    row.cells[0].style = { textDirection: direction }
    row.cells[0].blocks = [p]
    const root = { ...createParagraph(), id: 'header-table', type: 'table', metadata: { table }, runs: [] }
    const content = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [root] }).content
    const model = createBlankDocument()
    model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, [story]: runText(content.runs), storyContent: { [story]: content } } }
    model.contentControls = [{ id: 'comb', type: 'text', blockId: p.id, startOffset: 1, endOffset: 3,
      textForm: { maxCharacters: 2, comb: { widthRule: 'exact', widthTwips: 300 } } }]
    const before = structuredClone(model)
    const output = layoutDocumentAuxiliaryBlocks(model, { ...host, story }, bounds, 0, 16, 28, measurer, story === 'footer')
    const line = output.lines.find(candidate => candidate.target.cellBlockId === p.id)
    assert.ok(line?.verticalBaseline != null)
    const comb = line.glyphs.find(glyph => glyph.comb)
    assert.deepEqual([comb.offset, comb.end], [1, 3])
    assert.deepEqual(comb.comb.cells.map(({ glyph }) => [glyph.text, glyph.offset, glyph.end]), [['X', 1, 2], ['Y', 2, 3]])
    const caret = documentStoryCaretRect([line], 2)
    assert.equal(hitTestDocumentStory([line], caret.x + caret.width / 2, caret.y), 2)
    assert.deepEqual(model, before)
  }
})

test.each([
  ['PAGE', 'PAGE \\*ROMAN', 16, 28, 'XVI'],
  ['PAGE', 'PAGE \\*roman \\*Upper', 16, 28, 'XVI'],
  ['PAGE', 'PAGE \\*alphabetic', 28, 28, 'bb'],
  ['NUMPAGES', 'NUMPAGES \\*roman', 3, 9, 'ix'],
  ['PAGE', 'PAGE \\*ArabicDash', 16, 28, '- 16 -'],
  ['PAGE', 'PAGE \\*"ROMAN" \\*Lower', 16, 28, 'xvi'],
])('formatted %s instruction %s supplies real per-page glyph widths to the implicit decimal anchor', (kind, instruction, page, total, expected) => {
  const p = paragraph('8888', instruction, kind), model = documentWith(p), before = structuredClone(model), line = linesFor(output(model, page, total))[0]
  assert.equal(line.glyphs.map(glyph => glyph.text).join(''), expected + separator + '50 kg')
  assert.equal(line.glyphs.find(glyph => glyph.text === separator).x - line.x, 120)
  const fieldGlyphs = line.glyphs.slice(0, expected.length)
  assert.ok(fieldGlyphs.every(glyph => glyph.offset === 0 && glyph.end === 4))
  assert.equal(line.glyphs[expected.length].offset, 4); assert.equal(line.end, p.runs[0].text.length)
  assert.equal(line.glyphs.some(glyph => glyph.text === '\t'), false); assert.deepEqual(model, before)
})

test.each(['center', 'right'])('an explicit native %s Tab aligns the complete live formatted field, retaining its actual one-character source Tab', alignment => {
  const p = paragraph('8888', 'PAGE \\*ROMAN', 'PAGE', '\t', '')
  p.metadata.source.details.style.tabStops = [{ alignment, positionTwips: 1800 }]; captureDocumentCodeTabSource(p, code, 720)
  const line = linesFor(output(documentWith(p)))[0], field = line.glyphs.filter(glyph => glyph.text !== '\t')
  const left = field[0].x - line.x, right = field.at(-1).x + field.at(-1).width - line.x
  assert.equal(field.map(glyph => glyph.text).join(''), 'XVI')
  assert.equal(alignment === 'center' ? (left + right) / 2 : right, 120)
  assert.equal(line.glyphs[0].text, '\t'); assert.equal(line.glyphs[0].end - line.glyphs[0].offset, 1)
})

test('unchanged numeric results keep each actual source-character offset and native run formatting', () => {
  const p = paragraph('16', 'PAGE'), model = documentWith(p), before = structuredClone(model), line = linesFor(output(model))[0]
  assert.deepEqual(line.glyphs.slice(0, 2).map(glyph => [glyph.offset, glyph.end]), [[0, 1], [1, 2]])
  assert.deepEqual(model, before)
})

test('unsupported switches retain current result runs instead of stale metadata and do not collapse their source offsets', () => {
  const p = paragraph('actual', 'PAGE \\# "0.00"'); p.metadata.documentTextFields.fields[0].cachedResult = 'stale'
  const model = documentWith(p), before = structuredClone(model), line = linesFor(output(model))[0]
  assert.equal(line.glyphs.map(glyph => glyph.text).join(''), 'actual' + separator + '50 kg')
  assert.deepEqual(line.glyphs.slice(0, 6).map(glyph => glyph.offset), [0, 1, 2, 3, 4, 5]); assert.deepEqual(model, before)
})

test.each([{ locked: true }, { containsNestedFields: true }, { metadata: { source: { locked: true } } }])('a blocked native field %j keeps the current cached text and logical boundaries', properties => {
  const p = paragraph(), field = p.metadata.documentTextFields.fields[0]; Object.assign(field, properties)
  const model = documentWith(p), before = structuredClone(model), line = linesFor(output(model))[0]
  assert.equal(line.glyphs.map(glyph => glyph.text).join(''), '8888' + separator + '50 kg')
  assert.deepEqual(line.glyphs.slice(0, 4).map(glyph => glyph.offset), [0, 1, 2, 3]); assert.deepEqual(model, before)
})

test('actual nested field topology prevents outer replacement even when the optional nested flag is absent', () => {
  const p = paragraph(), outer = { ...p.metadata.documentTextFields.fields[0], endBlockId: p.id }
  setDocumentTextFields(p, [outer, { id: 'inner', field: 'REF', instruction: 'REF Source', cachedResult: '88', startOffset: 1, endOffset: 3 }])
  const model = documentWith(p), before = structuredClone(model), line = linesFor(output(model))[0]
  assert.equal(line.glyphs.map(glyph => glyph.text).join(''), '8888' + separator + '50 kg'); assert.deepEqual(model, before)
})

test('an explicit same-paragraph endBlockId refreshes through the same formatted field path', () => {
  const p = paragraph(); p.metadata.documentTextFields.fields[0].endBlockId = p.id
  const line = linesFor(output(documentWith(p)))[0]
  assert.equal(line.glyphs.map(glyph => glyph.text).join(''), 'XVI' + separator + '50 kg')
})

test('mixed field-result fonts and following decimal text retain current widths without updating the source cache', () => {
  const p = paragraph(); p.runs = [createRun('88', { fontFamily: 'Courier New', fontSize: 12 }), createRun('88', { fontFamily: 'Arial', fontSize: 24 }), createRun(separator + '50 kg', { fontFamily: 'Courier New', fontSize: 12 })]
  captureDocumentCodeTabSource(p, code, 720)
  const model = documentWith(p), before = structuredClone(model), line = linesFor(output(model))[0]
  assert.deepEqual(new Set(line.glyphs.slice(0, 3).map(glyph => glyph.run.fontSize)), new Set([12, 24]))
  assert.equal(line.glyphs.find(glyph => glyph.text === separator).x - line.x, 120); assert.deepEqual(model, before)
})

test('a formatted field that wraps across physical lines retains one source result range and stable leading/trailing carets', () => {
  const p = paragraph('9', 'PAGE \\*ROMAN', 'PAGE', '', ''), model = documentWith(p, { ...code, wrap: true })
  const lines = linesFor(output(model, 3888, 4000, { ...bounds, width: 80 }))
  assert.ok(lines.length > 1); assert.equal(lines.flatMap(line => line.glyphs).map(glyph => glyph.text).join(''), 'MMMDCCCLXXXVIII')
  assert.ok(lines.flatMap(line => line.glyphs).every(glyph => glyph.offset === 0 && glyph.end === 1))
  // Layout publication is shared with painting and navigation; caret lookup
  // must leave the wrapped field's source order and glyph order intact.
  for (const line of lines) Object.freeze(line.glyphs)
  Object.freeze(lines)
  assert.equal(documentStoryCaretRect(lines, 0).x, lines[0].glyphs[0].x)
  const final = lines.at(-1), last = final.glyphs.at(-1)
  assert.equal(documentStoryCaretRect(lines, 1).x, last.x + last.width)
  assert.equal(hitTestDocumentStory(lines, lines[0].glyphs[0].x - 1, lines[0].y + 1), 0)
  assert.equal(hitTestDocumentStory(lines, last.x + last.width + 1, final.y + 1), 1)
})

test('story pointer gaps use the nearest line center, half-open vertical edges and stable ties without changing layout order', () => {
  const first = { ...linesFor(output(documentWith(paragraph('1234', 'REF Name', 'REF', '', ''))))[0], y: 0, height: 20 }
  const second = { ...linesFor(output(documentWith(paragraph('67', 'REF Name', 'REF', '', ''))))[0], y: 40, height: 20 }
  const lines = Object.freeze([first, second]), before = structuredClone(lines), right = 1000
  assert.equal(hitTestDocumentStory(lines, right, 0), 4)
  assert.equal(hitTestDocumentStory(lines, right, 29), 4)
  assert.equal(hitTestDocumentStory(lines, right, 31), 2)
  assert.equal(hitTestDocumentStory(lines, right, 40), 2)
  assert.equal(hitTestDocumentStory(lines, right, 30), 4)
  assert.equal(hitTestDocumentStory(Object.freeze([second, first]), right, 30), 2)
  // At a shared boundary, the ending line must yield to the starting line.
  assert.equal(hitTestDocumentStory(Object.freeze([first, { ...second, y: 20 }]), right, 20), 2)
  assert.equal(hitTestDocumentStory(lines, right, -50), 4)
  assert.equal(hitTestDocumentStory(lines, right, 100), 2)
  assert.deepEqual(lines, before)
})

test('empty stories and empty physical lines retain valid hit and caret fallbacks', () => {
  assert.equal(hitTestDocumentStory([], 10, 10), 0)
  assert.equal(documentStoryCaretRect([], 0), undefined)
  const line = { x: 40, y: 30, width: 0, height: 20, start: 7, end: 7, glyphs: Object.freeze([]) }
  const lines = Object.freeze([line])
  assert.equal(hitTestDocumentStory(lines, 100, 35), 7)
  assert.deepEqual(documentStoryCaretRect(lines, 7), { x: 40, y: 30, width: 1, height: 20 })
  assert.deepEqual(documentStoryCaretRect(lines, 100), { x: 40, y: 30, width: 1, height: 20 })
})

test('ArabicDash is an ordered PAGE switch and unsupported instructions preserve the supplied cache', () => {
  assert.equal(resolveDocumentPageFieldResult({ field: 'PAGE', instruction: 'PAGE \\*ArabicDash', cachedResult: 'old' }, 16, 28), '- 16 -')
  assert.equal(resolveDocumentPageFieldResult({ field: 'PAGE', instruction: 'PAGE \\*ArabicDash \\*roman', cachedResult: 'old' }, 16, 28), 'xvi')
  assert.equal(resolveDocumentPageFieldResult({ field: 'NUMPAGES', instruction: 'NUMPAGES \\*ArabicDash', cachedResult: 'old' }, 16, 28), 'old')
  assert.equal(resolveDocumentPageFieldResult({ field: 'PAGE', instruction: 'PAGE \\*ArabicDash extra', cachedResult: 'old' }, 16, 28), 'old')
})


test('inline pictures after dynamic header fields retain the source selection offsets on every page', () => {
  const p = paragraph('8888', 'PAGE', 'PAGE', '', '')
  const run = createRun('\uFFFC')
  setDocumentImageAtom(run, 'photo', { src: 'data:image/png;base64,AA==', alt: 'logo', width: 24, height: 14, wrappingStyle: 'inline' })
  p.runs.push(run)
  const content = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [p] }).content
  const model = createBlankDocument()
  model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, header: runText(content.runs), storyContent: { header: content } } }
  for (const page of [1, 15, 10000]) {
    const result = output(model, page, 10000), image = result.images.find(item => item.blockId === 'photo')
    const glyph = result.lines.flatMap(line => line.glyphs).find(item => item.imageAtom?.imageId === 'photo')
    assert.deepEqual([image.anchor.startOffset, image.anchor.endOffset], [4, 5])
    assert.deepEqual([glyph.offset, glyph.end], [4, 5])
  }
})
