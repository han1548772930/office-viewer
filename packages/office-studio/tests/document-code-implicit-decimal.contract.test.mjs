// Deferred implicit native table-cell alignment contracts. No product execution in this batch.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createRun, createTable } from '../src/features/document/model/document-model.ts'
import { captureDocumentCodeTabSource, documentCodeTabGrid } from '../src/features/document/code-blocks/document-code-tabs.ts'
import { measureDocumentParagraphLines } from '../src/features/document/layout/document-paragraph-layout.ts'
import { positionLine } from '../src/features/document/layout/document-text-layout.ts'
import { measureDocumentBlockCollections } from '../src/features/document/layout/document-block-measurement.ts'
import { measureDocumentTable } from '../src/features/document/layout/document-table-measurement.ts'
import { layoutDocument, caretRect } from '../src/features/document/layout/document-layout.ts'
import { prepareDocumentCodeTabExport } from '../src/features/document/services/document-code-tab-export.ts'

const code = { language: 'plain', showLineNumbers: false, tabSize: 4, wrap: false }
const measurer = { measure: (text, font) => text.length * Number(font.match(/([\d.]+)px/)[1]) / 2 }
const separator = new Intl.NumberFormat().formatToParts(1.1).find(part => part.type === 'decimal').value
function paragraph(text = '123' + separator + '45 kg') {
  const p = { ...createParagraph(text, { fontFamily: 'Courier New', fontSize: 12 }), id: 'implicit-p' }
  p.style = { ...p.style, align: 'center', spaceBefore: 0, spaceAfter: 0 }
  p.metadata.source = { details: { style: { tabStops: [{ alignment: 'decimal', positionTwips: 1800 }] }, sourceFormat: { version: 1, propertiesXml: '<w:pPr/>' } } }
  captureDocumentCodeTabSource(p, code, 450)
  return p
}
const container = p => ({ ...createParagraph(), id: 'code', type: 'code', runs: [], children: [p], code: { ...code } })

test('one native decimal stop aligns table-mapped code text without adding a source character', () => {
  const p = paragraph(), before = structuredClone(p)
  const raw = measureDocumentParagraphLines(p, undefined, 500, measurer, undefined, code).lines[0]
  assert.equal(raw.leadingAdvance, 96); assert.equal(raw.start, 0); assert.equal(raw.end, p.runs[0].text.length)
  const line = positionLine(raw, { blockId: p.id }, 20, 30, 500, 24, 0, p.style.align, false)
  assert.equal(line.glyphs.find(glyph => glyph.text === separator).x, 140); assert.equal(line.glyphs[0].offset, 0)
  assert.equal(line.glyphs.some(glyph => glyph.text === '\t'), false); assert.deepEqual(p, before)
})

test('implicit decimal position is independent of the explicit Tab font baseline and code tabSize', () => {
  const p = paragraph(); p.runs[0].fontSize = 18
  const raw = measureDocumentParagraphLines(p, undefined, 500, measurer, undefined, { ...code, tabSize: 8 }).lines[0]
  assert.equal(raw.leadingAdvance, 84)
  const line = positionLine(raw, { blockId: p.id }, 0, 0, 500, 24, 0, 'center', false)
  assert.equal(line.glyphs.find(glyph => glyph.text === separator).x, 120)
})

test('ordinary paragraphs, source-less code and multiple decimal stops do not invent an implicit character or offset', () => {
  const ordinary = paragraph(), plain = measureDocumentParagraphLines(ordinary, undefined, 500, measurer).lines[0]
  assert.equal(plain.leadingAdvance, undefined)
  const unproven = paragraph(); delete unproven.metadata.officeCodeTabSource
  assert.equal(measureDocumentParagraphLines(unproven, undefined, 500, measurer, undefined, code).lines[0].leadingAdvance, undefined)
  const multiple = paragraph(); multiple.metadata.source.details.style.tabStops.push({ alignment: 'decimal', positionTwips: 2400 }); captureDocumentCodeTabSource(multiple, code, 450)
  assert.equal(documentCodeTabGrid(multiple, 4, 32, undefined, true).implicitDecimal, undefined)
  const leader = paragraph(); leader.metadata.source.details.style.tabStops[0].leader = 'dot'; captureDocumentCodeTabSource(leader, code, 450)
  assert.equal(documentCodeTabGrid(leader, 4, 32, undefined, true).implicitDecimal, undefined)
})

test('existing real tabs, raw carriage returns and empty source retain their separate explicit or remaining-unmapped semantics', () => {
  for (const text of ['i\t123' + separator + '45', '123' + separator + '45\r67' + separator + '89', '']) {
    const p = paragraph(text), raw = measureDocumentParagraphLines(p, undefined, 500, measurer, undefined, code).lines[0]
    assert.equal(raw.leadingAdvance, undefined)
  }
})

test('continuations recompute their native implicit offset without adding an empty prefix line', () => {
  const p = paragraph('123' + separator + '456789 kg'), opening = measureDocumentParagraphLines(p, undefined, 135, measurer, undefined, { ...code, wrap: true })
  assert.ok(opening.lines[0].glyphs.length > 0)
  const suffix = measureDocumentParagraphLines(p, undefined, 135, measurer, undefined, { ...code, wrap: true }, 1, 5)
  assert.notEqual(suffix.lines[0].leadingAdvance, undefined); assert.equal(suffix.lines[0].glyphs[0].offset, 0)
  assert.ok(suffix.lines[0].glyphs.length > 0); assert.ok(suffix.lines[0].width <= 135)
})

test('mixed run fonts and native bars share the actual implicit anchor and original logical offsets', () => {
  const p = paragraph(); p.runs = [createRun('EUR ', { fontFamily: 'Courier New', fontSize: 12 }), createRun('123' + separator + '45', { fontFamily: 'Arial', fontSize: 24 })]
  p.metadata.source.details.style.tabStops.push({ alignment: 'bar', positionTwips: 3000 }); captureDocumentCodeTabSource(p, code, 450)
  const raw = measureDocumentParagraphLines(p, undefined, 500, measurer, undefined, code).lines[0], line = positionLine(raw, { blockId: p.id }, 20, 30, 500, 24, 0, 'center', false)
  assert.equal(line.glyphs.find(glyph => glyph.text === separator).x, 140); assert.deepEqual(line.tabBars, [220])
  assert.equal(line.glyphs.length, p.runs.reduce((sum, run) => sum + run.text.length, 0))
})

test('nested table and relative code hosts use the same implicit width and preserve the source-only export path', async () => {
  const p = paragraph(), table = createTable(1, 1); table.rows[0].cells[0].blocks = [p]
  const nested = { ...createParagraph(), id: 'table', type: 'table', runs: [], metadata: { table } }, root = container(nested)
  const measured = measureDocumentBlockCollections([[root]], { width: 500, markers: new Map(), measurer, measureTable: measureDocumentTable })
  const line = measured.lines.find(line => (line.target.cellBlockId ?? line.target.blockId) === p.id), decimal = line.glyphs.find(glyph => glyph.text === separator)
  assert.equal(decimal.x - line.x, 120)
  const model = { ...createBlankDocument(), blocks: [root] }, result = await prepareDocumentCodeTabExport(model, { requestId: 'implicit', deadline: performance.now() + 5000, maxWorkingBytes: 64 * 1024 * 1024 })
  assert.equal(result.metadata.officeCodeTabMetrics, undefined); assert.equal(result.blocks[0].children[0].metadata.table.rows[0].cells[0].blocks[0].runs[0].text.includes('\t'), false)
})

test('the first logical caret follows the first actual glyph instead of an invented tab position', () => {
  const p = paragraph(), model = { ...createBlankDocument(), blocks: [container(p)] }, layout = layoutDocument(model, measurer)
  const line = layout.lines.find(line => line.target.blockId === p.id), caret = caretRect(layout, { blockId: p.id, offset: 0 })
  assert.equal(caret.x, line.glyphs[0].x); assert.ok(caret.x > line.x); assert.equal(line.start, 0)
})

test('legacy paragraph code inside a real table receives cell context while body legacy code keeps ordinary semantics', () => {
  const p = paragraph(); p.metadata.codeBlock = { source: p.runs[0].text, language: 'plain', lineNumbers: false, tabSize: 4, wrap: false }
  const table = createTable(1, 1); table.rows[0].cells[0].blocks = [p]
  const block = { ...createParagraph(), id: 'legacy-table', type: 'table', runs: [], metadata: { table } }
  const measured = measureDocumentTable(block, 500, new Map(), measurer), line = measured.lines.find(line => line.target.cellBlockId === p.id)
  assert.equal(line.glyphs.find(glyph => glyph.text === separator).x - line.x, 120)
  assert.equal(measureDocumentParagraphLines(p, undefined, 500, measurer).lines[0].leadingAdvance, undefined)
})
