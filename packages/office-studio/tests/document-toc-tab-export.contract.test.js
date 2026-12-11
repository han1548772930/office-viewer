import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable, runText } from '../src/features/document/model/document-model.ts'
import { numberingDefinitionFromParts } from '../src/features/document/model/document-numbering.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { buildDocumentTocBlocks, DEFAULT_DOCUMENT_TOC_OPTIONS } from '../src/features/document/toc/document-toc.ts'
import { documentTextFields } from '../src/features/document/model/document-text-fields.ts'
import { documentTocTabExportEntries, prepareDocumentTocTabExport } from '../src/features/document/services/document-toc-tab-export.ts'

// Deferred layout-to-writer contracts. Native DOCX and browser execution remain separate.
const measurer = { measure: text => [...text].length * 8 }, budget = 16 * 1024 * 1024
function fixture({ table = false, numbered = true } = {}) {
  const model = createBlankDocument(); model.id = 'toc-tab-export'
  model.page = { width: 440, height: 360, marginLeft: 40, marginRight: 40, marginTop: 40, marginBottom: 40 }
  const heading = { ...createParagraph('😀Alpha'), id: 'heading', type: 'heading', level: 1 }
  if (numbered) heading.metadata = { numberingListId: 'export-numbering', numberingDefinition: numberingDefinitionFromParts({ abstractNumId: 7,
    levels: [{ ilvl: 0, start: 3, format: 'decimal', text: '%1.', suffix: 'tab' }] }, { numId: 9, abstractNumId: 7 }) }
  model.blocks = [heading]
  const entry = buildDocumentTocBlocks(model, { ...DEFAULT_DOCUMENT_TOC_OPTIONS }, { heading: 12 }, 'export-toc', [], '', false)[0]
  if (table) {
    const grid = createTable(1, 1); grid.rows[0].cells[0].blocks = [entry]
    model.blocks.unshift({ ...createParagraph(), id: 'table', type: 'table', runs: [], metadata: { table: grid } })
  } else model.blocks.unshift(entry)
  return { model, entry }
}

for (const table of [false, true]) test(`actual ${table ? 'cell' : 'body'} geometry exports independent UTF-16 marker and page stops without changing author data`, () => {
  const { model, entry } = fixture({ table }), before = structuredClone(model), layout = layoutDocument(model, measurer)
  const packet = documentTocTabExportEntries(model, layout, budget), metric = packet[0]
  assert.deepEqual(model, before); assert.equal(packet.length, 1)
  assert.equal(metric.paragraphId, entry.id); assert.equal(metric.tocId, 'export-toc')
  assert.deepEqual(metric.runs, entry.runs); assert.notEqual(metric.runs, entry.runs)
  assert.deepEqual(metric.style, entry.style); assert.notEqual(metric.style, entry.style)
  assert.deepEqual(metric.stops.map(stop => [stop.offset, stop.alignment, stop.leader]), [[2, 'left', 'none'], [10, 'right', 'dots']])
  const row = layout.lines.find(line => (line.target.cellBlockId ?? line.target.blockId) === entry.id)
  const page = documentTextFields(entry).find(field => field.field === 'PAGEREF')
  const digits = row.glyphs.filter(glyph => glyph.offset >= page.startOffset && glyph.end <= page.endOffset)
  const origin = row.x + row.paragraphOriginXOffset
  assert.equal(metric.stops[1].positionPx, digits.at(-1).x + digits.at(-1).width - origin)
  assert.ok(metric.stops[1].positionPx > metric.stops[0].positionPx)
  if (table) assert.equal(row.target.cellBlockId, entry.id)
})

test('Canvas and detached writer packets share replaced page leaders and a cleared marker stop', () => {
  const { model, entry } = fixture()
  entry.metadata.documentToc.numberingTabContext = { resetEntryParagraphFormatting: true, resolvedParagraphFormatting: true }
  entry.metadata.source = { details: { style: { tabStops: [{ alignment: 'left', positionTwips: 1200 },
    { alignment: 'right', positionTwips: 4800, leader: 'dot' }, { alignment: 'clear', positionTwips: 1200 },
    { alignment: 'right', positionTwips: 4800, leader: 'hyphen' }] } } }
  const before = structuredClone(model), layout = layoutDocument(model, measurer)
  const packet = documentTocTabExportEntries(model, layout, budget)[0]
  assert.deepEqual(packet.stops, [{ offset: 2, positionPx: 44, alignment: 'left', leader: 'none' },
    { offset: 10, positionPx: 320, alignment: 'right', leader: 'dashes' }])
  const line = layout.lines.find(row => row.target.blockId === entry.id)
  const marker = line.glyphs.find(glyph => glyph.offset === 2), page = line.glyphs.find(glyph => glyph.offset === 10)
  assert.equal(marker.tab.positionPx, packet.stops[0].positionPx)
  assert.equal(page.tab.leader, packet.stops[1].leader)
  assert.deepEqual(model, before)
})

test('a cleared native page stop exports its actual default grid until a later declaration reestablishes the right destination', () => {
  const { model, entry } = fixture({ numbered: false })
  model.metadata.source = { defaultTabStopTwips: 720 }
  entry.metadata.source = { details: { style: { tabStops: [{ alignment: 'right', positionTwips: 4800, leader: 'dot' },
    { alignment: 'clear', positionTwips: 4800 }] } } }
  const before = structuredClone(model), layout = layoutDocument(model, measurer)
  const field = documentTextFields(entry).find(item => item.field === 'PAGEREF')
  const tab = layout.lines.filter(line => line.target.blockId === entry.id).flatMap(line => line.glyphs)
    .find(glyph => glyph.offset === field.startOffset - 1)
  assert.equal(tab.tab.positionPx, 96); assert.equal(tab.tab.alignment, 'left'); assert.equal(tab.tab.leader, 'none')
  assert.deepEqual(documentTocTabExportEntries(model, layout, budget)[0].stops,
    [{ offset: field.startOffset - 1, positionPx: 96, alignment: 'left', leader: 'none' }])
  assert.deepEqual(model, before)
  entry.metadata.source.details.style.tabStops.push({ alignment: 'right', positionTwips: 4800, leader: 'underscore' })
  const restored = structuredClone(model), packet = documentTocTabExportEntries(model, layoutDocument(model, measurer), budget)[0]
  assert.deepEqual(packet.stops, [{ offset: field.startOffset - 1, positionPx: 320, alignment: 'right', leader: 'underline' }])
  assert.deepEqual(model, restored)
})

test('relative paragraph origins survive page/cell translations and active native list geometry', () => {
  const { model, entry } = fixture({ table: true }), layout = layoutDocument(model, measurer)
  const original = documentTocTabExportEntries(model, layout, budget)
  const translated = { ...layout, lines: layout.lines.map(line => ({ ...line, x: line.x + 173,
    glyphs: line.glyphs.map(glyph => ({ ...glyph, x: glyph.x + 173 })) })) }
  assert.deepEqual(documentTocTabExportEntries(model, translated, budget), original)
  entry.metadata.numberingDefinition = numberingDefinitionFromParts({ abstractNumId: 8,
    levels: [{ ilvl: 0, start: 1, format: 'decimal', text: '%1.', suffix: 'tab', indent: { leftTwips: 1500, hangingTwips: 450 } }] }, { numId: 10 })
  entry.metadata.numberingListId = 'native-cache-numbering'
  const native = layoutDocument(model, measurer), current = documentTocTabExportEntries(model, native, budget)[0]
  const line = native.lines.find(row => row.target.cellBlockId === entry.id)
  const markerTab = line.glyphs.find(glyph => glyph.offset === current.stops[0].offset)
  assert.equal(current.stops[0].positionPx, markerTab.x + markerTab.width - line.x - line.paragraphOriginXOffset)
})

test('incomplete, obsolete or inspection geometry cannot be promoted to a native writer packet', () => {
  const { model, entry } = fixture(), layout = layoutDocument(model, measurer)
  assert.throws(() => documentTocTabExportEntries(model, { ...layout, lines: [] }, budget), error => error.code === 'COMPUTE_TASK_FAILED')
  assert.throws(() => documentTocTabExportEntries(model, { ...layout, inspectionHost: { kind: 'comment' } }, budget), error => error.code === 'COMPUTE_TASK_FAILED')
  assert.throws(() => documentTocTabExportEntries(model, { ...layout, lines: layout.lines.map(line => ({ ...line, paragraphOriginXOffset: undefined })) }, budget),
    error => error.code === 'COMPUTE_TASK_FAILED')
  entry.runs[0].text = entry.runs[0].text.replace('\t', ' ')
  assert.throws(() => documentTocTabExportEntries(model, layout, budget), error => error.code === 'COMPUTE_TASK_FAILED')
})

test('capture enforces bytes and propagates cancellation or revision guards without changing the candidate', () => {
  const { model } = fixture(), before = structuredClone(model), layout = layoutDocument(model, measurer)
  for (const bytes of [0, 16, NaN]) assert.throws(() => documentTocTabExportEntries(model, layout, bytes), error => error.code === 'WASM_MEMORY_LIMIT')
  const stale = Object.assign(new Error('revision changed'), { code: 'EXPORT_STALE_RESULT' })
  assert.throws(() => documentTocTabExportEntries(model, layout, budget, () => { throw stale }), error => error === stale)
  assert.deepEqual(model, before)
})

test('preparation clears obsolete writer-only packets and rejects cancelled, retired or unavailable font owners', async () => {
  const blank = createBlankDocument(), old = { ...blank, officeDocumentTocTabMetrics: { version: 1, source: { kind: 'canvas2d', id: 'old' }, entries: [] } }
  const options = { requestId: 'current', maxWorkingBytes: budget, deadline: performance.now() + 10_000 }
  assert.deepEqual(await prepareDocumentTocTabExport(old, options), blank)
  assert.equal(old.officeDocumentTocTabMetrics.source.id, 'old')
  const { model } = fixture(), controller = new AbortController(); controller.abort()
  await assert.rejects(prepareDocumentTocTabExport(model, { ...options, signal: controller.signal }), error => error.code === 'CANCELLED')
  await assert.rejects(prepareDocumentTocTabExport(model, { ...options, isCurrent: () => false }), error => error.code === 'EXPORT_STALE_RESULT')
  await assert.rejects(prepareDocumentTocTabExport(model, { ...options, deadline: performance.now() - 1 }), error => error.code === 'EXPORT_TIMEOUT')
  await assert.rejects(prepareDocumentTocTabExport(model, options), error => error.code === 'EXPORT_FONT_PLATFORM_UNAVAILABLE')
  assert.ok(runText(model.blocks[0].runs).includes('\t'))
})
