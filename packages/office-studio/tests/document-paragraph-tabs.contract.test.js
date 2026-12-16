import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable, runText } from '../src/features/document/model/document-model.ts'
import { setDocumentTextFields } from '../src/features/document/model/document-text-fields.ts'
import { caretRect, hitTestDocument, layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { documentParagraphTextTabs, measureDocumentImageTextRow, measureDocumentParagraphLines } from '../src/features/document/layout/document-paragraph-layout.ts'
import { documentParagraphTabs } from '../src/features/document/layout/document-paragraph-tabs.ts'
import { positionLine } from '../src/features/document/layout/document-text-layout.ts'
import { sceneFromDocument } from '../src/features/document/rendering/document-scene.ts'
import { DEFAULT_DOCUMENT_TOC_OPTIONS } from '../src/features/document/toc/document-toc.ts'

// Deferred native-source, layout, caret/hit and Canvas contracts; none executed.
const measurer = { measure: text => [...text].length * 8 }
const close = (actual, expected) => assert.ok(Math.abs(actual - expected) < 1e-6, `${actual} must equal ${expected}`)
function fixture(text, stops = [], table = false, typed = true) {
  const model = createBlankDocument(), paragraph = createParagraph(text)
  model.page = { width: 440, height: 360, marginLeft: 40, marginRight: 40, marginTop: 40, marginBottom: 40 }
  model.metadata.source = { defaultTabStopTwips: 720 }
  paragraph.metadata.source = { details: { style: { tabStops: stops },
    ...(typed ? { officeParagraphTabs: { version: 1, direction: 'ltr', directionSpecified: false, stops } } : {}) } }
  if (table) {
    const grid = createTable(1, 1); grid.rows[0].cells[0].blocks = [paragraph]
    model.blocks = [{ ...createParagraph(), type: 'table', runs: [], metadata: { table: grid } }]
  } else model.blocks = [paragraph]
  return { model, paragraph }
}

for (const table of [false, true]) test(`ordinary ${table ? 'cell' : 'body'} tabs follow the native/default grid with UTF-16 caret and hit addresses`, () => {
  for (const [twips, expected] of [[720, 96], [450, 60], [undefined, 72]]) for (const typed of [false, true]) {
    const { model, paragraph } = fixture('😀Alpha\t9', [], table, typed)
    model.metadata.source = twips === undefined ? {} : { defaultTabStopTwips: twips }
    const before = structuredClone(model), layout = layoutDocument(model, measurer)
    const line = layout.lines.find(line => (line.target.cellBlockId ?? line.target.blockId) === paragraph.id), tab = line.glyphs.find(glyph => glyph.text === '\t')
    const origin = line.x + line.paragraphOriginXOffset
    assert.equal(tab.offset, 7); assert.equal(tab.end, 8)
    assert.equal(tab.tab.positionPx, expected); assert.equal(tab.tab.alignment, 'left')
    close(tab.x + tab.width - origin, expected)
    close(caretRect(layout, { ...line.target, offset: 8 }).x, tab.x + tab.width)
    const hit = hitTestDocument(layout, tab.x + tab.width * 3 / 4, line.y + line.height / 2)
    assert.equal(hit.offset, 8); assert.equal(hit.cellBlockId ?? hit.blockId, paragraph.id)
    assert.deepEqual(model, before)
  }
})

test('ordinary tabs consume the existing pixel document default when no native setting is present', () => {
  const { model, paragraph } = fixture('A\tB\tC')
  model.metadata.source = {}; model.metadata.documentStyle = { defaultTabStop: 40 }
  const layout = layoutDocument(model, measurer), line = layout.lines.find(line => line.target.blockId === paragraph.id)
  assert.deepEqual(line.glyphs.filter(glyph => glyph.text === '\t').map(glyph => glyph.tab.positionPx), [40, 80])
})

test('resolved empty native stops suppress stale legacy values and survive a public JSON snapshot', () => {
  const { model, paragraph } = fixture('A\tB', [{ alignment: 'right', positionTwips: 1800, leader: 'dot' }])
  paragraph.metadata.source.details.officeParagraphTabs.stops = []
  const before = structuredClone(model), reopened = JSON.parse(JSON.stringify(model))
  for (const candidate of [model, reopened]) {
    const block = candidate.blocks[0], grid = documentParagraphTabs(block, { defaultStepPx: 48 }).grid
    assert.deepEqual(grid.nativeStops, [])
    const line = layoutDocument(candidate, measurer).lines[0], tab = line.glyphs.find(glyph => glyph.text === '\t')
    assert.equal(tab.tab.positionPx, 48); assert.equal(tab.tab.alignment, 'left'); assert.equal(tab.tab.leader, 'none')
  }
  assert.deepEqual(model, before)
})

test('a final clear masks an inherited unsupported stop while a later declaration can establish it again', () => {
  const { model, paragraph } = fixture('A\tB', [
    { alignment: 'num', positionTwips: 900, leader: 'heavy' }, { alignment: 'clear', positionTwips: 900 },
    { alignment: 'bar', positionTwips: 1800 }, { alignment: 'center', positionTwips: 1800, leader: 'dot' },
    { alignment: 'left', positionTwips: 2700 }, { alignment: 'bar', positionTwips: 2700 },
  ])
  const before = structuredClone(model), tabs = documentParagraphTextTabs(paragraph, { tocDefaultTabStop: 48 })
  assert.deepEqual(tabs.grid.nativeStops, [{ positionPx: 120, alignment: 'center', leader: 'dots' }])
  assert.deepEqual(tabs.grid.barsPx, [180])
  const line = layoutDocument(model, measurer).lines[0], tab = line.glyphs.find(glyph => glyph.text === '\t')
  assert.equal(tab.tab.positionPx, 120); assert.equal(tab.tab.alignment, 'center')
  close(tab.x + tab.width + 4 - line.x, 120)
  assert.deepEqual(model, before)
})

for (const [alignment, text, anchor] of [['left', 'A\tBBBB', 0], ['center', 'A\tBBBB', 16],
  ['right', 'A\tBBBB', 32], ['decimal', 'A\t12.5', 16]]) test(`ordinary ${alignment} native stops position the actual following text`, () => {
  const { model, paragraph } = fixture(text, [{ alignment, positionTwips: 1440, leader: 'underscore' }])
  const before = structuredClone(model), line = layoutDocument(model, measurer).lines[0]
  const tab = line.glyphs.find(glyph => glyph.text === '\t'), origin = line.x + line.paragraphOriginXOffset
  close(tab.x + tab.width + anchor - origin, 96)
  assert.equal(tab.tab.positionPx, 96); assert.equal(tab.tab.alignment, alignment); assert.equal(tab.tab.leader, 'underline')
  assert.deepEqual(model, before); assert.equal(runText(paragraph.runs), text)
})

test('ordinary hanging stops obey the existing compatibility flag without mutating paragraph properties', () => {
  const { model, paragraph } = fixture('\tA')
  paragraph.style.indentStart = 24; paragraph.style.hanging = 12
  const before = structuredClone(model)
  for (const [noTabHangInd, expected] of [[false, 24], [true, 48]]) {
    model.metadata.documentCompatibility = { version: 1, noTabHangInd }
    const tab = layoutDocument(model, measurer).lines[0].glyphs.find(glyph => glyph.text === '\t')
    assert.equal(tab.tab.positionPx, expected)
  }
  assert.deepEqual(paragraph, before.blocks[0])
})

test('an ordinary continuation beside a drawing retains the owning column grid and original UTF-16 offsets', () => {
  const { paragraph } = fixture('😀ABC\tD'), before = structuredClone(paragraph), left = 173
  const bands = [{ x: left + 100, y: 20, width: 260, height: 24 }]
  const row = measureDocumentImageTextRow(paragraph, undefined, 360, bands, measurer,
    { tocDefaultTabStop: 48 }, undefined, 1, 5, 1000, false, left)
  assert.equal(row.complete, true); assert.equal(row.nextOffset, 7)
  const line = positionLine(row.fragments[0].raw, { blockId: paragraph.id }, bands[0].x, 20, 260, row.height, 0, 'left', false)
  const tab = line.glyphs.find(glyph => glyph.offset === 5)
  assert.equal(tab.end, 6); assert.equal(tab.tab.positionPx, 144)
  close(tab.x + tab.width - left, 144)
  assert.deepEqual(paragraph, before)
})

test('ordinary paragraph fragment frames preserve hanging geometry and reject invalid physical coordinates', () => {
  const { paragraph } = fixture('😀ABC\tD')
  paragraph.style.indentStart = 24; paragraph.style.hanging = 12
  const measured = measureDocumentParagraphLines(paragraph, undefined, 284, measurer, { tocDefaultTabStop: 48 },
    undefined, 1, 5, 1000, false, 0, { offsetPx: 100, widthPx: 360 })
  const tab = measured.lines[0].glyphs.find(glyph => glyph.text === '\t')
  assert.equal(tab.offset, 0); assert.equal(tab.tab.positionPx, 144)
  close(tab.width + 124, 144)
  for (const frame of [{ offsetPx: Infinity, widthPx: 360 }, { offsetPx: 100, widthPx: 0 }])
    assert.throws(() => measureDocumentParagraphLines(paragraph, undefined, 284, measurer, { tocDefaultTabStop: 48 },
      undefined, 1, 5, 1000, false, 0, frame), RangeError)
})

test('ordinary centered tabs remeasure wrapped text while retaining every source grapheme once', () => {
  const { paragraph } = fixture('😀\t' + 'B'.repeat(20), [{ alignment: 'center', positionTwips: 1440, leader: 'dot' }])
  const before = structuredClone(paragraph), measured = measureDocumentParagraphLines(paragraph, undefined, 140, measurer, { tocDefaultTabStop: 48 })
  assert.ok(measured.lines.length > 1)
  const glyphs = measured.lines.flatMap(line => line.glyphs)
  assert.equal(glyphs.map(glyph => glyph.text).join(''), runText(paragraph.runs))
  assert.equal(new Set(glyphs.map(glyph => glyph.offset)).size, [...runText(paragraph.runs)].length)
  const line = measured.lines.find(line => line.glyphs.some(glyph => glyph.text === '\t')), index = line.glyphs.findIndex(glyph => glyph.text === '\t')
  const leading = line.glyphs.slice(0, index).reduce((sum, glyph) => sum + glyph.width, 0)
  const following = line.glyphs.slice(index + 1).reduce((sum, glyph) => sum + glyph.width, 0)
  close(leading + line.glyphs[index].width + following / 2, 96)
  assert.deepEqual(paragraph, before)
})

test('Canvas text uses the same ordinary tab position as layout, caret and hit testing', () => {
  const { model, paragraph } = fixture('😀Alpha\t9'), before = structuredClone(model), layout = layoutDocument(model, measurer)
  const line = layout.lines[0], last = line.glyphs.find(glyph => glyph.text === '9')
  const selection = { anchor: { blockId: paragraph.id, offset: 7 }, focus: { blockId: paragraph.id, offset: 8 } }
  const scene = sceneFromDocument(model, layout, { width: layout.width, height: layout.height, scrollLeft: 0, scrollTop: 0, zoom: 100 },
    { selection, focused: true, caretVisible: true, composing: false, images: new Map() })
  const command = scene.commands.find(command => command.kind === 'text' && command.text === '9')
  close(command.x, last.x); close(last.x - line.x - line.paragraphOriginXOffset, 96)
  assert.deepEqual(model, before)
})

test('unsupported active stops remain unresolved and RTL maps the logical start to the right', () => {
  for (const stop of [{ alignment: 'num', positionTwips: 900 }, { alignment: 'left', positionTwips: 900, leader: 'unknown' },
    { alignment: 'left', positionTwips: -0x80000001 }, { alignment: 'left', positionTwips: 0.5 }]) {
    const { paragraph } = fixture('A\tB', [stop]), before = structuredClone(paragraph)
    assert.equal(documentParagraphTabs(paragraph), undefined); assert.deepEqual(paragraph, before)
  }
  const { paragraph } = fixture('A\tB', [{ alignment: 'start', positionTwips: 900 }])
  paragraph.style.direction = 'rtl'
  const { grid } = documentParagraphTabs(paragraph)
  assert.equal(grid.direction, 'rtl')
  assert.deepEqual(grid.nativeStops, [{ positionPx: 60, alignment: 'right', leader: 'none' }])
  assert.equal(documentParagraphTabs(createParagraph('no tab')), undefined)
  assert.throws(() => documentParagraphTabs(createParagraph('A\tB'), { defaultStepPx: 0 }), RangeError)
})

test('TOC page ownership remains ahead of the generic grid and unsupported TOC titles do not bypass its guard', () => {
  const { paragraph } = fixture('A\tB\t9')
  paragraph.metadata.documentToc = { id: 'toc-grid', role: 'entry', native: { fieldId: 'native-toc' },
    options: { ...DEFAULT_DOCUMENT_TOC_OPTIONS, preserveTabs: true } }
  setDocumentTextFields(paragraph, [{ id: 'page', field: 'PAGEREF', startOffset: 4, endOffset: 5, cachedResult: '9' }])
  assert.deepEqual([...documentParagraphTextTabs(paragraph).offsets], [1])
  paragraph.metadata.source.details.officeParagraphTabs.stops = [{ alignment: 'num', positionTwips: 900 }]
  assert.equal(documentParagraphTextTabs(paragraph), undefined)
})

for (const native of [true, false]) test(`heavy leader keeps its tab destination and one source offset, native=${native}`, () => {
  const { model, paragraph } = fixture('A\tB', native ? [{ positionTwips: 900, alignment: 'left', leader: 'heavy' }] : [])
  if (!native) paragraph.metadata.univerBodyParagraphSource = { version: 1, paragraph: { paragraphStyle: {
    tabStops: [{ offset: 60, alignment: 1, leader: 5 }],
  } } }
  const layout = layoutDocument(model, measurer), line = layout.lines.find(value => value.target.blockId === paragraph.id)
  const tab = line.glyphs.find(item => item.text === '\t')
  assert.equal(tab.tab.positionPx, 60)
  assert.equal(tab.tab.leaderText, '••••••')
  assert.equal(tab.end - tab.offset, 1)
  close(caretRect(layout, { ...line.target, offset: 2 }).x, tab.x + tab.width)
  assert.equal(runText(paragraph.runs), 'A\tB')
})
