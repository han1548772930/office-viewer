import { describe, test } from 'vitest'
import assert from 'node:assert/strict'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createRun, createTable } from '../src/features/document/model/document-model.ts'
import { captureDocumentCodeTabSource, documentCodeTabGrid } from '../src/features/document/code-blocks/document-code-tabs.ts'
import { measureDocumentParagraphLines } from '../src/features/document/layout/document-paragraph-layout.ts'
import { positionLine } from '../src/features/document/layout/document-text-layout.ts'
import { layoutDocument, caretRect } from '../src/features/document/layout/document-layout.ts'
import { translateDocumentLine, measureDocumentBlockCollections } from '../src/features/document/layout/document-block-measurement.ts'
import { documentCodeScrollRegions, projectDocumentCodeScroll } from '../src/features/document/layout/document-code-scroll.ts'
import { layoutDocumentAuxiliaryBlocks } from '../src/features/document/layout/document-auxiliary-layout.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { EMPTY_SECTION_HEADER_FOOTER } from '../src/features/document/services/section-header-footer.ts'
import { measureDocumentTable } from '../src/features/document/layout/document-table-measurement.ts'
import { prepareDocumentCodeTabExport } from '../src/features/document/services/document-code-tab-export.ts'

describe('code implicit lines', () => {
  // Deferred physical-line/continuation contracts. No tests or product execution in this batch.














  const code = { language: 'plain', showLineNumbers: false, tabSize: 4, wrap: false }
  const measurer = { measure: (text, font) => text.length * Number(font.match(/([\d.]+)px/)[1]) / 2 }
  const separator = new Intl.NumberFormat().formatToParts(1.1).find(part => part.type === 'decimal').value
  function paragraph(text, positionTwips = 1800, id = 'implicit-p') {
    const p = { ...createParagraph(text, { fontFamily: 'Courier New', fontSize: 12 }), id }
    p.style = { ...p.style, align: 'center', wordWrap: true, spaceBefore: 0, spaceAfter: 0 }
    p.metadata.source = { details: { style: { tabStops: [{ alignment: 'decimal', positionTwips }] }, sourceFormat: { version: 1, propertiesXml: '<w:pPr/>' } } }
    captureDocumentCodeTabSource(p, code, 450)
    return p
  }
  const container = (p, id = 'code', config = code) => ({ ...createParagraph(), id, type: 'code', runs: [], children: [p], code: { ...config } })
  const measured = (p, width = 500, config = code, lineIndex = 0, baseOffset = 0) => measureDocumentParagraphLines(p, undefined, width, measurer, undefined, config, lineIndex, baseOffset)
  const positioned = raw => positionLine(raw, { blockId: 'implicit-p' }, 20, 30, 500, 24, 0, 'center', false)

  test.each(['\n', '\u2028'])('each physical line separated by %j owns an anchor and consumes only its actual UTF-16 source', hardBreak => {
    const text = '123' + separator + '45 kg' + hardBreak + '67' + separator + '89 kg', p = paragraph(text), before = structuredClone(p)
    const result = measured(p).lines
    assert.equal(result.length, 2)
    for (const raw of result) {
      const line = positioned(raw)
      assert.equal(line.glyphs.find(glyph => glyph.text === separator).x, 140)
      assert.equal(line.glyphs.some(glyph => glyph.text === '\t' || glyph.tab), false)
      assert.equal(line.glyphs.map(glyph => glyph.text).join(''), text.slice(raw.start, raw.end))
    }
    assert.equal(result[1].start, result[0].end + hardBreak.length); assert.deepEqual(p, before)
  })

  test('soft wrapping fills physical lines before assigning each actual numeric anchor', () => {
    const p = paragraph('12345678901234567890', 600), result = measured(p, 64, { ...code, wrap: true }).lines
    assert.deepEqual(result.map(line => line.glyphs.map(glyph => glyph.text).join('')), ['12345678', '90123456', '7890'])
    assert.deepEqual(result.map(line => line.leadingAdvance), [0, 0, 8])
    assert.deepEqual(result.map(line => line.width), [64, 64, 40])
    assert.deepEqual(result.map(line => [line.start, line.end]), [[0, 8], [8, 16], [16, 20]])
  })

  test('a long decimal suffix consumes the available gap without overflowing or creating a blank line', () => {
    const p = paragraph('12' + separator + '3456 kg', 600), result = measured(p, 72, { ...code, wrap: true }).lines
    assert.deepEqual(result.map(line => line.glyphs.map(glyph => glyph.text).join('')), ['12' + separator + '3456 k', 'g'])
    assert.equal(result[0].leadingAdvance, 0); assert.equal(result[0].width, 72)
    assert.ok(result.every(line => line.glyphs.length && line.width <= 72))
    assert.equal(positioned(result[0]).glyphs.find(glyph => glyph.text === separator).x, 36)
  })

  test('nowrap retains the native decimal position and real overflow on every hard line', () => {
    const p = paragraph('123' + separator + '456789\n67' + separator + '890123'), result = measured(p, 32).lines
    assert.equal(result.length, 2); assert.ok(result.every(line => line.width > 32))
    assert.ok(result.every(line => positioned(line).glyphs.find(glyph => glyph.text === separator).x === 140))
  })

  test('first-line and continuation indents retain one native paragraph origin', () => {
    const p = paragraph('123' + separator + '4\n67' + separator + '8'); p.style.indentStart = 24; p.style.indentFirstLine = 16
    const result = measured(p), origins = [result.geometry.firstIndent, result.geometry.indent]
    assert.deepEqual(origins, [40, 24])
    result.lines.forEach((raw, index) => {
      const line = positionLine(raw, { blockId: p.id }, origins[index], 0, result.geometry.width(index), 24, 0, 'center', false)
      assert.equal(line.glyphs.find(glyph => glyph.text === separator).x, 120)
    })
  })

  test('page or column suffix measurement reproduces that physical line with local offsets and a fresh anchor', () => {
    const p = paragraph('123' + separator + '45\n67' + separator + '89\n5' + separator + '2'), whole = measured(p)
    const baseOffset = whole.lines[1].start, suffix = measured(p, 500, code, 1, baseOffset)
    assert.equal(suffix.lines[0].leadingAdvance, whole.lines[1].leadingAdvance)
    assert.equal(suffix.lines[0].glyphs[0].offset, 0)
    assert.equal(suffix.lines[0].end + baseOffset, whole.lines[1].end)
    assert.equal(suffix.lines[1].leadingAdvance, whole.lines[2].leadingAdvance)
  })

  test('consecutive and trailing hard breaks keep empty lines and do not add fake glyphs or a leading Tab', () => {
    const p = paragraph('1' + separator + '2\n\n3' + separator + '4\n'), result = measured(p).lines
    assert.deepEqual(result.map(line => [line.start, line.end]), [[0, 3], [4, 4], [5, 8], [9, 9]])
    assert.deepEqual(result.filter(line => !line.glyphs.length).map(line => line.leadingAdvance), [undefined, undefined])
    assert.equal(result.flatMap(line => line.glyphs).length, 6)
  })

  test('mixed run fonts determine the current line anchor and leave bars and model text intact', () => {
    const p = paragraph(''), beforeText = 'USD 12' + separator + '3\n9' + separator + '8'
    p.runs = [createRun('USD ', { fontFamily: 'Courier New', fontSize: 12 }), createRun('12' + separator + '3\n', { fontFamily: 'Arial', fontSize: 24 }), createRun('9' + separator + '8', { fontFamily: 'Arial', fontSize: 6 })]
    p.metadata.source.details.style.tabStops.push({ alignment: 'bar', positionTwips: 3000 }); captureDocumentCodeTabSource(p, code, 450)
    const before = structuredClone(p), result = measured(p).lines
    assert.deepEqual(result.map(line => line.leadingAdvance), [56, 116])
    for (const raw of result) { const line = positioned(raw); assert.equal(line.glyphs.find(glyph => glyph.text === separator).x, 140); assert.deepEqual(line.tabBars, [220]) }
    assert.equal(p.runs.map(run => run.text).join(''), beforeText); assert.deepEqual(p, before)
  })

  test('every hard-line caret uses the original source offset at its own first visible glyph', () => {
    const p = paragraph('123' + separator + '45\n67' + separator + '89'), model = { ...createBlankDocument(), blocks: [container(p)] }, layout = layoutDocument(model, measurer)
    const lines = layout.lines.filter(line => line.target.blockId === p.id)
    assert.equal(lines.length, 2)
    for (const line of lines) {
      const caret = caretRect(layout, { blockId: p.id, offset: line.start })
      assert.equal(caret.x, line.glyphs[0].x); assert.equal(line.glyphs[0].offset, line.start)
      assert.equal(line.glyphs.find(glyph => glyph.text === separator).x - line.x, 120)
    }
  })

  test('relative translation and shared code scrolling move each line anchor exactly once', () => {
    const p = paragraph('123' + separator + '45\n67' + separator + '89', 18000), model = { ...createBlankDocument(), blocks: [container(p)] }, layout = layoutDocument(model, measurer)
    const lines = layout.lines.filter(line => line.target.blockId === p.id), region = documentCodeScrollRegions(layout)[0]
    assert.ok(region.maxScroll > 0)
    const projected = projectDocumentCodeScroll(layout, { [region.key]: region.maxScroll })
    for (const line of lines) {
      const translated = translateDocumentLine(line, 37, 19), shifted = projected.lines.find(candidate => candidate.target.blockId === p.id && candidate.start === line.start)
      assert.equal(translated.glyphs[0].x, line.glyphs[0].x + 37); assert.equal(translated.baseline, line.baseline + 19)
      assert.equal(shifted.glyphs.find(glyph => glyph.text === separator).x, line.glyphs.find(glyph => glyph.text === separator).x - region.maxScroll)
      assert.ok(shifted.clip)
    }
  })

  test('stored header and note code hosts share the physical-line anchor without creating content characters', () => {
    const model = createBlankDocument(), text = '123' + separator + '45\n67' + separator + '89'
    const header = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [container(paragraph(text, 1800, 'header-p'), 'header-code')] }).content
    model.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, header: text, storyContent: { header } } }
    const note = projectDocumentStoryBlocks({ runs: [], paragraphs: [], blocks: [container(paragraph(text, 1800, 'note-p'), 'note-code')] }, 'display').content
    model.footnotes = { n: { id: 'n', text, content: note } }
    for (const host of [{ kind: 'story', sectionId: 'first', story: 'header' }, { kind: 'note', noteKind: 'footnote', noteId: 'n' }]) {
      const content = layoutDocumentAuxiliaryBlocks(model, host, { x: 40, y: 30, width: 400, height: 500 }, 0, 1, 1, measurer)
      const lines = content.lines.filter(line => line.glyphs.some(glyph => glyph.text === separator))
      assert.equal(lines.length, 2)
      assert.ok(lines.every(line => line.glyphs.find(glyph => glyph.text === separator).x - line.x === 120))
      assert.equal(content.lines.flatMap(line => line.glyphs).some(glyph => glyph.tab), false)
    }
  })

  test('multiline text does not make stale native stops or unverified implicit leaders current', () => {
    const stale = paragraph('123' + separator + '45\n67' + separator + '89'); stale.metadata.source.details.style.tabStops[0].positionTwips = 2400
    assert.equal(documentCodeTabGrid(stale, 4, 32, undefined, true).implicitDecimal, undefined)
    const leader = paragraph('123' + separator + '45\n67' + separator + '89'); leader.metadata.source.details.style.tabStops[0].leader = 'dot'; captureDocumentCodeTabSource(leader, code, 450)
    assert.equal(documentCodeTabGrid(leader, 4, 32, undefined, true).implicitDecimal, undefined)
    assert.equal(measured(leader).lines.some(line => line.glyphs.some(glyph => glyph.tab)), false)
  })
})

describe('code implicit decimal', () => {
  // Deferred implicit native table-cell alignment contracts. No product execution in this batch.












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
})
