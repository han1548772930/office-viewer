import { describe, test } from 'vitest'
import assert from 'node:assert/strict'
import { createParagraph, createRun } from '../src/features/document/model/document-model.ts'
import { captureDocumentCodeTabSource, documentCodeTabGrid, documentCodeNativeDirection, documentCodeNativeTabSource } from '../src/features/document/code-blocks/document-code-tabs.ts'
import { measureDocumentParagraphLines } from '../src/features/document/layout/document-paragraph-layout.ts'
import { createBlankDocument } from '../src/domain/model.ts'
import { prepareDocumentCodeTabExport } from '../src/features/document/services/document-code-tab-export.ts'
import { normalizeDocumentStructures } from '../src/parser/documentStructures.ts'
import { nativeStructureFixture } from './fixtures/document-native-structures.js'
import { documentCodeDecimalAnchor, documentCodeDecimalFormat } from '../src/features/document/code-blocks/document-code-decimal.ts'
import { wrapRuns, positionLine } from '../src/features/document/layout/document-text-layout.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { translateDocumentLine } from '../src/features/document/layout/document-block-measurement.ts'
import { documentCodeScrollRegions, projectDocumentCodeScroll } from '../src/features/document/layout/document-code-scroll.ts'
import { sceneFromDocument } from '../src/features/document/rendering/document-scene.ts'
import { layoutDocumentAuxiliaryBlocks } from '../src/features/document/layout/document-auxiliary-layout.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'
import { EMPTY_SECTION_HEADER_FOOTER } from '../src/features/document/services/section-header-footer.ts'

describe('code native tabs', () => {
  // Deferred actual paragraph-kernel contracts. Synthetic metrics do not prove Word equivalence.






  const code = { language: 'plain', showLineNumbers: false, tabSize: 4, wrap: false }
  const measure = (text, font) => text.length * Number(font.match(/([\d.]+)px/)[1]) / 2
  const measurer = { measure }
  function paragraph(stops, text = 'i\tAB\tCD\tE') {
    const p = createParagraph(text, { fontFamily: 'Courier New', fontSize: 12 })
    p.metadata.source = { details: { style: { tabStops: stops }, sourceFormat: { version: 1, propertiesXml: '<w:pPr/>' } } }
    captureDocumentCodeTabSource(p, code, 450)
    return p
  }
  function fields(p, config = code, width = 800) {
    const lines = measureDocumentParagraphLines(p, undefined, width, measurer, undefined, config).lines
    return lines.flatMap((line, lineIndex) => {
      let x = lineIndex === 0 ? p.style.indentStart ?? 0 : p.style.indentStart ?? 0
      const glyphs = line.glyphs.map(glyph => { const result = { ...glyph, x }; x += glyph.width; return result })
      return glyphs.flatMap((glyph, index) => {
        if (glyph.text !== '\t') return []
        const following = []
        for (const next of glyphs.slice(index + 1)) { if (next.text === '\t') break; following.push(next) }
        const left = following[0]?.x ?? glyph.x + glyph.width, right = following.at(-1) ? following.at(-1).x + following.at(-1).width : left
        return [{ left, right, center: (left + right) / 2, tab: glyph, line: lineIndex }]
      })
    })
  }

  test('same-position clears hide a bar and an unsupported stop before laying out native code', () => {
    const stops = [{ alignment: 'bar', positionTwips: 750 }, { alignment: 'left', leader: 'future', positionTwips: 1200 },
      { alignment: 'clear', positionTwips: 750 }, { alignment: 'clear', positionTwips: 1200 },
      { alignment: 'decimal', positionTwips: 1500 }]
    const p = paragraph(stops, '12.3'), grid = documentCodeTabGrid(p, 4, 40, 'en-US', true)
    assert.equal(grid.barsPx, undefined)
    assert.deepEqual(grid.stopsPx, [100])
    assert.equal(grid.implicitDecimal, true)
    assert.deepEqual(documentCodeNativeTabSource(p, 4).stops, stops)
  })

  test('a later bar replaces a decimal stop and a restored right stop owns the leader', () => {
    const p = paragraph([{ alignment: 'decimal', positionTwips: 750 }, { alignment: 'bar', positionTwips: 750 },
      { alignment: 'clear', positionTwips: 1500 }, { alignment: 'right', leader: 'heavy', positionTwips: 1500 }], 'i\tAB')
    const grid = documentCodeTabGrid(p, 4, 40)
    assert.deepEqual(grid.barsPx, [50]); assert.deepEqual(grid.stopsPx, [100]); assert.equal(grid.decimal, undefined)
    assert.equal(fields(p)[0].right, 100); assert.equal(fields(p)[0].tab.tab.leader, 'heavy')
  })

  test('native right, center and left stops align the entire following field and retain one UTF-16 tab', () => {
    const p = paragraph([{ alignment: 'right', positionTwips: 1500 }, { alignment: 'center', positionTwips: 2400 }, { alignment: 'left', positionTwips: 3300 }])
    const result = fields(p)
    assert.equal(result[0].right, 100); assert.equal(result[1].center, 160); assert.equal(result[2].left, 220)
    for (const item of result) assert.equal(item.tab.end - item.tab.offset, 1)
    assert.equal(p.runs.map(run => run.text).join(''), 'i\tAB\tCD\tE')
  })

  test.each([['dot', 'dots', '.'], ['hyphen', 'dashes', '-'], ['underscore', 'underline', '_'], ['heavy', 'heavy', '•'], ['middleDot', 'middleDots', '·']])('native %s leaders fill only the tab advance', (native, leader, character) => {
    const p = paragraph([{ alignment: 'right', leader: native, positionTwips: 1500 }], 'i\tAB'), item = fields(p)[0]
    assert.equal(item.right, 100); assert.equal(item.tab.tab.leader, leader)
    assert.ok(item.tab.tab.leaderText.length > 0); assert.ok([...item.tab.tab.leaderText].every(value => value === character))
    assert.ok(item.tab.tab.leaderWidth <= item.tab.width + 1e-7)
    assert.equal(item.tab.text, '\t'); assert.equal(p.runs[0].text.includes(character.repeat(2)), false)
  })

  test('following mixed fonts determine the alignment anchor without changing the paragraph tab owner', () => {
    const p = paragraph([{ alignment: 'right', positionTwips: 1500 }], 'i\tAB')
    p.runs = [createRun('i\t', { fontFamily: 'Courier New', fontSize: 12 }), createRun('AB', { fontFamily: 'Arial', fontSize: 24 })]
    captureDocumentCodeTabSource(p, code, 450)
    const item = fields(p)[0]
    assert.equal(item.right, 100); assert.equal(item.right - item.left, 32)
    assert.match(item.tab.font, /16px Courier New/)
  })

  test('the native default grid resumes after the final aligned custom stop', () => {
    const p = paragraph([{ alignment: 'right', positionTwips: 1500 }], 'i\tAB\tC'), result = fields(p)
    assert.equal(result[0].right, 100); assert.equal(result[1].left, 120)
    assert.equal(result[1].tab.tab.leader, 'none')
  })

  test('native aligned stops are relative to the same paragraph origin when an indent exists', () => {
    const p = paragraph([{ alignment: 'center', positionTwips: 1500 }], 'i\tAB'); p.style.indentStart = 12
    assert.equal(fields(p)[0].center, 100)
  })

  test('soft wrapping moves a colliding aligned field to a new line with the same source stop', () => {
    const p = paragraph([{ alignment: 'right', positionTwips: 900 }], 'WWWWWW\tAB'), result = fields(p, { ...code, wrap: true }, 100)
    assert.equal(result[0].line, 1); assert.equal(result[0].right, 60)
  })

  test('list tabs and unknown leaders retain complete source and use the explicit unsupported fallback', () => {
    for (const stop of [{ alignment: 'num', positionTwips: 900 }, { alignment: 'right', leader: 'future', positionTwips: 900 }]) {
      const p = paragraph([stop]), before = structuredClone(p.metadata.source)
      assert.deepEqual(documentCodeTabGrid(p, 4, 32), { stepPx: 32 }); assert.deepEqual(p.metadata.source, before)
    }
  })
})

describe('code native direction', () => {
  // Deferred contracts for current parser provenance; no RTL shaping acceptance implied.










  const code = { language: 'plain', showLineNumbers: false, tabSize: 4, wrap: false }, measure = (text, font) => text.length * Number(font.match(/([\d.]+)px/)[1]) / 2
  function paragraph(direction = 'ltr') {
    const p = { ...createParagraph('i\tAB\tCD', { fontFamily: 'Courier New', fontSize: 12 }), id: 'native-direction-p' }
    p.metadata.source = { details: { style: { tabStops: [{ alignment: 'left', positionTwips: 1500 }, { alignment: 'left', positionTwips: 2400 }] },
      officeParagraphTabs: { version: 1, direction, stops: [{ alignment: 'start', positionTwips: 1500, leader: 'none' }, { alignment: 'end', positionTwips: 2400, leader: 'none' }] },
      sourceFormat: { version: 1, propertiesXml: '<w:pPr/>', namespaces: {} } } }
    captureDocumentCodeTabSource(p, code, 720)
    return p
  }

  test('actual parser start/end stops supersede Duke enum fallbacks and align LTR fields correctly', () => {
    const p = paragraph(), grid = documentCodeTabGrid(p, 4, 32)
    assert.deepEqual(grid.nativeStops.map(stop => stop.alignment), ['left', 'right'])
    const line = measureDocumentParagraphLines(p, undefined, 500, { measure }, undefined, code).lines[0]
    let width = 0, starts = []
    for (const glyph of line.glyphs) { if (glyph.text === 'A' || glyph.text === 'C') starts.push(width); width += glyph.width }
    assert.deepEqual(starts, [100, 144]); assert.equal(width, 160)
    assert.deepEqual(p.metadata.officeCodeTabSource.stops.map(stop => stop.alignment), ['start', 'end'])
  })

  test('source direction is based on resolved native paragraph properties and survives the baseline capture', () => {
    const p = paragraph('rtl')
    assert.equal(documentCodeNativeDirection(p), 'rtl'); assert.equal(documentCodeNativeTabSource(p, 4).direction, 'rtl')
    const grid = documentCodeTabGrid(p, 4, 32)
    assert.equal(grid.direction, 'rtl')
    assert.deepEqual(grid.nativeStops.map(stop => stop.alignment), ['right', 'left'])
    const line = measureDocumentParagraphLines(p, undefined, 500, { measure }, undefined, code).lines[0]
    assert.equal(line.tabDirection, 'rtl')
    assert.equal(line.width, 160)
    assert.deepEqual(p.metadata.officeCodeTabSource.stops.map(stop => stop.alignment), ['start', 'end'])
  })

  test('changing the current native direction invalidates a previously captured grid', () => {
    const p = paragraph(); p.metadata.source.details.officeParagraphTabs.direction = 'rtl'
    assert.equal(documentCodeNativeTabSource(p, 4), undefined); assert.equal(documentCodeNativeDirection(p), 'rtl')
  })

  test('changed RTL font/configuration never produces an LTR export measurement', async () => {
    const p = paragraph('rtl'); p.runs[0].fontSize = 18
    const model = { ...createBlankDocument(), blocks: [{ ...createParagraph(), id: 'code', type: 'code', runs: [], children: [p], code: { ...code, tabSize: 8 } }] }
    const result = await prepareDocumentCodeTabExport(model, { requestId: 'rtl-source', deadline: performance.now() + 5000, maxWorkingBytes: 64 * 1024 * 1024 })
    assert.equal(result.metadata.officeCodeTabMetrics, undefined); assert.deepEqual(result, model)
  })

  test('the actual native container hydration captures resolved start/end and bidi values without old body text', () => {
    const fixture = nativeStructureFixture('code'), p = fixture.groups.at(-1)[0], raw = paragraph('rtl')
    p.metadata.source = raw.metadata.source
    normalizeDocumentStructures(fixture.model)
    assert.equal(p.metadata.officeCodeTabSource.direction, 'rtl'); assert.equal(p.metadata.officeCodeTabSource.stops[1].alignment, 'end')
    assert.equal(JSON.stringify(p.metadata.officeCodeTabSource).includes(p.runs[0].text), false)
  })

  test('unsupported raw stop values stay visible to the layout adapter instead of inheriting Duke left', () => {
    const p = paragraph(); p.metadata.source.details.officeParagraphTabs.stops[0].alignment = 'num'
    captureDocumentCodeTabSource(p, code, 720)
    assert.equal(p.metadata.officeCodeTabSource.stops[0].alignment, 'num'); assert.deepEqual(documentCodeTabGrid(p, 4, 32), { stepPx: 32 })
  })
})

describe('code decimal bars', () => {
  // Deferred decimal/bar layout and rendering contracts; no browser/Office run.
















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
})
