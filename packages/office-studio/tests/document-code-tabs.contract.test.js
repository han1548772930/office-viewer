// Deferred model/layout/font-preparation contracts. Mock metrics are not browser acceptance.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createRun, createTable } from '../src/features/document/model/document-model.ts'
import { documentCodeTabFont, documentCodeTabTextIdentity, documentCodeTabRunFonts, captureDocumentCodeTabSource, documentCodeNativeTabSource,
  documentCodeTabGrid, documentCodeTabAdvance } from '../src/features/document/code-blocks/document-code-tabs.ts'
import { measureDocumentParagraphLines } from '../src/features/document/layout/document-paragraph-layout.ts'
import { measureDocumentTable } from '../src/features/document/layout/document-table-measurement.ts'
import { prepareDocumentCodeTabExport } from '../src/features/document/services/document-code-tab-export.ts'
import { nativeStructureFixture } from './fixtures/document-native-structures.js'
import { normalizeDocumentStructures } from '../src/parser/documentStructures.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'

const config = { language: 'rust', showLineNumbers: false, tabSize: 4, wrap: false }
const paragraph = (text = 'a\tb\t') => ({ ...createParagraph(text, { fontFamily: 'Courier New', fontSize: 12 }), id: 'code-p' })
const model = (p = paragraph()) => ({ ...createBlankDocument(), blocks: [{ ...createParagraph(), id: 'code', type: 'code', runs: [], children: [p], code: { ...config } }] })
const measure = (text, font) => text.length * Number(font.match(/([\d.]+)px/)[1]) / 2
const measurer = { measure }
function native(p, stops = [{ alignment: 'left', positionTwips: 300 }, { alignment: 'left', positionTwips: 825 }], defaultStop = 450) {
  p.metadata.source = { details: { style: { tabStops: stops }, sourceFormat: { version: 1, propertiesXml: '<w:pPr/>', namespaces: {} } } }
  captureDocumentCodeTabSource(p, config, defaultStop)
  return p
}
function host(overrides = {}) {
  const loads = [], context = { font: '', measureText(text) { return { width: measure(text, this.font) } } }
  return { loads, fonts: { ready: Promise.resolve(), load(font, sample) { loads.push({ font, sample }); return Promise.resolve([]) } },
    createElement: () => ({ getContext: () => context }), ...overrides }
}
const options = (hostDocument = host(), extra = {}) => ({ requestId: 'code-export', deadline: performance.now() + 10_000,
  maxWorkingBytes: 64 * 1024 * 1024, hostDocument, ...extra })

test('mixed run fonts share the first code paragraph grid while retaining text fonts and UTF-16 tabs', () => {
  const p = paragraph(); p.runs = [createRun('a', { fontFamily: 'Courier New', fontSize: 12 }), createRun('\tb\t😀', { fontFamily: 'Arial', fontSize: 24 })]
  const lines = measureDocumentParagraphLines(p, undefined, 500, measurer, undefined, config).lines
  const tabs = lines[0].glyphs.filter(glyph => glyph.text === '\t')
  assert.deepEqual(tabs.map(glyph => [glyph.offset, glyph.end]), [[1, 2], [3, 4]])
  assert.deepEqual(tabs.map(glyph => glyph.width), [24, 16]); assert.match(tabs[0].font, /32px Arial/)
  assert.equal(lines[0].glyphs.slice(0, 4).reduce((sum, glyph) => sum + glyph.width, 0), 64)
})

test('font descriptor includes size, weight, style and vertical scale and never reads the tab run as a grid owner', () => {
  const p = paragraph(); Object.assign(p.runs[0], { bold: true, italic: true, verticalAlign: 'superscript' })
  assert.deepEqual(documentCodeTabFont(p), { family: 'Courier New', sizePt: 12, bold: true, italic: true, verticalAlign: 'superscript' })
  const lines = measureDocumentParagraphLines(p, undefined, 500, measurer, undefined, config).lines
  assert.ok(lines[0].glyphs.find(glyph => glyph.text === '\t').width < 24)
})

test('native left stops use the document default grid only after all custom stops and respect paragraph origins', () => {
  const p = native(paragraph()), grid = documentCodeTabGrid(p, 4, 32)
  assert.equal(documentCodeTabAdvance(grid, 0), 20); assert.equal(documentCodeTabAdvance(grid, 20), 35)
  assert.equal(documentCodeTabAdvance(grid, 55), 5); assert.equal(documentCodeTabAdvance(grid, 60), 30)
  assert.equal(documentCodeTabAdvance(grid, 3, 12), 5)
})

test('font, size, tab configuration and native source edits each invalidate the captured baseline', () => {
  for (const change of [p => { p.runs[0].fontFamily = 'Consolas' }, p => { p.runs[0].fontSize = 24 },
    p => { p.metadata.source.details.style.tabStops[0].positionTwips = 900 }, p => { delete p.metadata.source.details.sourceFormat }]) {
    const p = native(paragraph()); change(p); assert.equal(documentCodeNativeTabSource(p, 4), undefined)
  }
  assert.equal(documentCodeNativeTabSource(native(paragraph()), 8), undefined)
})

test('current native unknown alignments remain in provenance and do not masquerade as a Canvas left grid', () => {
  const p = native(paragraph(), [{ alignment: 'num', leader: 'dot', positionTwips: 900, unknown: 'keep' }])
  assert.equal(documentCodeNativeTabSource(p, 4).stops[0].unknown, 'keep')
  assert.deepEqual(documentCodeTabGrid(p, 4, 32), { stepPx: 32 })
})

test('ordinary paragraphs use their authored stops independently of the code tab size', () => {
  const p = native(paragraph()), plain = measureDocumentParagraphLines(p, undefined, 500, measurer).lines[0]
  const tabs = plain.glyphs.filter(glyph => glyph.text === '\t')
  assert.deepEqual(tabs.map(glyph => glyph.tab.positionPx), [300 / 15, 825 / 15])
  assert.deepEqual(tabs.map(glyph => glyph.width), [12, 27])
})

test('export metrics await fonts, quantize the actual sample, bind text and leave live metadata untouched', async () => {
  const source = model(), before = structuredClone(source), platform = host()
  const result = await prepareDocumentCodeTabExport(source, options(platform)), dto = result.metadata.officeCodeTabMetrics
  assert.deepEqual(source, before); assert.notEqual(result, source); assert.equal(dto.source.kind, 'canvas2d'); assert.equal(dto.source.id, 'code-export')
  assert.equal(dto.entries[0].advancePx, 32); assert.deepEqual(dto.entries[0].font, documentCodeTabFont(source.blocks[0].children[0]))
  assert.deepEqual({ textHash: dto.entries[0].textHash, textLength: dto.entries[0].textLength }, documentCodeTabTextIdentity(source.blocks[0].children[0]))
  assert.deepEqual(dto.entries[0].runFonts, documentCodeTabRunFonts(source.blocks[0].children[0]))
  assert.ok(dto.entries[0].extentPx >= 96); assert.ok(platform.loads.every(load => load.sample.includes(' ')))
})

test('all glyph ranges used by a CSS font are requested before Canvas measurement', async () => {
  const p = paragraph(); p.runs = [createRun('中\t', { fontFamily: 'Subset Font', fontSize: 12 }), createRun('😀Ω', { fontFamily: 'Subset Font', fontSize: 12 })]
  const platform = host(); await prepareDocumentCodeTabExport(model(p), options(platform))
  const sample = platform.loads.find(load => load.font.includes('Subset Font')).sample
  for (const point of [' ', '中', '😀', 'Ω']) assert.ok(sample.includes(point))
})

test('fresh native metrics need no browser and stale transient snapshot DTOs are discarded', async () => {
  const source = model(native(paragraph())); source.metadata.officeCodeTabMetrics = { stale: true }
  const result = await prepareDocumentCodeTabExport(source, options(undefined))
  assert.equal(result.metadata.officeCodeTabMetrics, undefined); assert.deepEqual(source.metadata.officeCodeTabMetrics, { stale: true })
})

test('cancellation releases a real pending font wait without resolving a partial candidate', async () => {
  const controller = new AbortController(), platform = host({ fonts: { ready: Promise.resolve(), load: () => new Promise(() => {}) } })
  const promise = prepareDocumentCodeTabExport(model(), options(platform, { signal: controller.signal }))
  controller.abort(); await assert.rejects(promise, error => error.code === 'CANCELLED')
})

test('font waiting detects a changed owner before it publishes measurements', async () => {
  let resolve, current = true
  const platform = host({ fonts: { ready: Promise.resolve(), load: () => new Promise(done => { resolve = done }) } })
  const promise = prepareDocumentCodeTabExport(model(), options(platform, { isCurrent: () => current }))
  current = false; resolve([]); await assert.rejects(promise, error => error.code === 'EXPORT_STALE_RESULT')
})

test('font loading failure, missing Canvas and expired deadline remain distinct failures', async () => {
  await assert.rejects(prepareDocumentCodeTabExport(model(), options(host({ fonts: { load: () => Promise.reject(new Error('font')), ready: Promise.resolve() } }))), error => error.code === 'EXPORT_FONT_LOAD_FAILED')
  await assert.rejects(prepareDocumentCodeTabExport(model(), options(host({ createElement: () => ({ getContext: () => null }) }))), error => error.code === 'EXPORT_CANVAS_UNAVAILABLE')
  await assert.rejects(prepareDocumentCodeTabExport(model(), options(host(), { deadline: performance.now() - 1 })), error => error.code === 'EXPORT_TIMEOUT')
})

test('long unwrapped code measures beyond 64 stops without a hidden tail fallback', async () => {
  const p = paragraph('\t'.repeat(80)), result = await prepareDocumentCodeTabExport(model(p), options())
  const entry = result.metadata.officeCodeTabMetrics.entries[0]
  assert.ok(entry.extentPx / entry.advancePx > 80)
  await assert.rejects(prepareDocumentCodeTabExport(model(paragraph('\t'.repeat(16_385))), options()), error => error.code === 'WASM_MEMORY_LIMIT')
})

test('only exported stored story owners contribute measurements; nested table code remains covered', async () => {
  const source = model(), nested = model({ ...paragraph(), id: 'nested-p' }).blocks[0]; nested.id = 'nested-code'
  source.blocks.push({ ...createParagraph(), id: 'table', type: 'table', runs: [], metadata: { table: { rows: [{ cells: [{ blocks: [nested], style: {}, rowSpan: 1, colSpan: 1 }] }] } } })
  source.blocks.push({ ...createParagraph(), id: 'later', type: 'sectionBreak', runs: [], sectionBreak: { type: 'nextPage' } })
  source.sectionHeaderFooters = { later: { linkToPrevious: true, storyContent: { header: { blocks: model({ ...paragraph(), id: 'dormant-p' }).blocks } } } }
  const result = await prepareDocumentCodeTabExport(source, options())
  assert.deepEqual(result.metadata.officeCodeTabMetrics.entries.map(entry => entry.paragraphId), ['code-p', 'nested-p'])
})

test('native hydration captures current tab stops/font/default settings without copying author text', () => {
  const fixture = nativeStructureFixture('code'), p = fixture.groups.at(-1)[0]
  native(p); delete p.metadata.officeCodeTabSource
  fixture.model.metadata = { source: { defaultTabStopTwips: 900 } }
  normalizeDocumentStructures(fixture.model)
  const baseline = p.metadata.officeCodeTabSource
  assert.equal(baseline.defaultStopTwips, 900); assert.deepEqual(baseline.font, documentCodeTabFont(p))
  assert.equal(JSON.stringify(baseline).includes(p.runs[0].text), false)
})

test('inherited code grids reach nested table and quote paragraphs through the same measurement and export paths', async () => {
  const p = paragraph(), table = createTable(1, 1)
  table.rows[0].cells[0].blocks = [{ ...createParagraph(), id: 'nested-quote', type: 'quote', runs: [], children: [p] }]
  table.style = { ...table.style, layout: 'auto' }
  const tableBlock = { ...createParagraph(), id: 'nested-table', type: 'table', runs: [], metadata: { table } }
  const source = model(); source.blocks[0].children = [tableBlock]
  const result = await prepareDocumentCodeTabExport(source, options())
  assert.deepEqual(result.metadata.officeCodeTabMetrics.entries.map(entry => entry.paragraphId), ['code-p'])
  const measured = measureDocumentTable(tableBlock, 480, new Map(), measurer, 0, 600, undefined, config)
  const line = measured.lines.find(line => (line.target.cellBlockId ?? line.target.blockId) === p.id)
  assert.deepEqual(line.glyphs.filter(glyph => glyph.text === '\t').map(glyph => glyph.width), [24, 24])
  assert.ok(measured.width >= 64)
})

test('current native baselines are captured below nested structure and table owners', () => {
  const fixture = nativeStructureFixture('code'), p = fixture.groups.at(-1)[0], table = createTable(1, 1)
  native(p); delete p.metadata.officeCodeTabSource
  table.rows[0].cells[0].blocks = [p]
  fixture.groups.at(-1)[0] = { ...createParagraph(), id: 'native-nested-table', type: 'table', runs: [], metadata: { table } }
  normalizeDocumentStructures(fixture.model)
  assert.equal(p.metadata.officeCodeTabSource.version, 1)
  assert.deepEqual(p.metadata.officeCodeTabSource.font, documentCodeTabFont(p))
})

test('the public font-size command shares native-grid invalidation, undo/redo and internal save/reopen', () => {
  const source = model(native(paragraph())), studio = new OfficeStudio({ document: source, currentUserId: 'editor' })
  studio.activateDocument(source.id)
  const api = new FDocument(studio, source.id)
  try {
    const block = () => api.getModel().blocks[0].children[0]
    assert.ok(documentCodeNativeTabSource(block(), 4))
    const previous = studio.editor.history.units[source.id]?.undo.length ?? 0
    assert.equal(api.getParagraphs().find(paragraph => paragraph.getId() === 'code-p').setTextStyle({ fontSize: 18 }), true)
    assert.equal(studio.editor.history.units[source.id].undo.length, previous + 1)
    assert.equal(documentCodeNativeTabSource(block(), 4), undefined)
    api.undo(); assert.ok(documentCodeNativeTabSource(block(), 4)); api.redo(); assert.equal(documentCodeNativeTabSource(block(), 4), undefined)
    const saved = api.saveModel(), reopened = new OfficeStudio({ document: saved, currentUserId: 'editor' })
    try {
      const p = reopened.getDocumentModel(saved.id).blocks[0].children[0]
      assert.equal(p.runs[0].fontSize, 18); assert.equal(documentCodeNativeTabSource(p, 4), undefined)
      assert.equal(reopened.getDocumentModel(saved.id).metadata.officeCodeTabMetrics, undefined)
    } finally { reopened.dispose() }
  } finally { studio.dispose() }
})
