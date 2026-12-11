import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable, runText } from '../src/features/document/model/document-model.ts'
import { setDocumentTextFields } from '../src/features/document/model/document-text-fields.ts'
import { caretRect, hitTestDocument, layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { measureDocumentImageTextRow, measureDocumentParagraphLines } from '../src/features/document/layout/document-paragraph-layout.ts'
import { positionLine, wrapRuns } from '../src/features/document/layout/document-text-layout.ts'
import { documentTocDefaultTabStop } from '../src/features/document/toc/document-toc-layout-context.ts'
import { documentTocTitleTabs } from '../src/features/document/toc/document-toc-title-tabs.ts'
import { DEFAULT_DOCUMENT_TOC_OPTIONS } from '../src/features/document/toc/document-toc.ts'
import { documentTocTabExportEntries } from '../src/features/document/services/document-toc-tab-export.ts'

// Deferred source-to-Canvas-to-native packet contracts; no browser/native execution.
const measurer = { measure: text => [...text].length * 8 }, budget = 16 * 1024 * 1024
const close = (actual, expected) => assert.ok(Math.abs(actual - expected) < 1e-6, `${actual} must equal ${expected}`)

function fixture(text, stops = [], table = false) {
  const model = createBlankDocument()
  model.page = { width: 440, height: 360, marginLeft: 40, marginRight: 40, marginTop: 40, marginBottom: 40 }
  model.metadata.source = { defaultTabStopTwips: 720 }
  const entry = createParagraph(text), pageOffset = text.lastIndexOf('\t')
  entry.metadata.documentToc = { id: 'title-grid', role: 'entry', numberingText: '3.', native: { fieldId: 'native-toc' },
    options: { ...DEFAULT_DOCUMENT_TOC_OPTIONS, preserveTabs: true },
    numberingTabContext: { resetEntryParagraphFormatting: true, resolvedParagraphFormatting: true } }
  entry.metadata.source = { details: { style: { tabStops: stops } } }
  setDocumentTextFields(entry, [{ id: 'page', field: 'PAGEREF', startOffset: pageOffset + 1, endOffset: text.length, cachedResult: '9' }])
  if (table) {
    const grid = createTable(1, 1); grid.rows[0].cells[0].blocks = [entry]
    model.blocks = [{ ...createParagraph(), type: 'table', runs: [], metadata: { table: grid } }]
  } else model.blocks = [entry]
  return { model, entry }
}

test('native default stops retain typed twips and the fixed source layout fallback without parsing XML', () => {
  const model = createBlankDocument()
  assert.equal(documentTocDefaultTabStop(model), 36)
  model.metadata.documentStyle = { defaultTabStop: 40 }
  assert.equal(documentTocDefaultTabStop(model), 40)
  model.metadata.source = { defaultTabStopTwips: 450 }
  assert.equal(documentTocDefaultTabStop(model), 30)
  for (const value of [-1, 0, 0.5, 31681, '720']) {
    model.metadata.source.defaultTabStopTwips = value
    assert.throws(() => documentTocDefaultTabStop(model), RangeError)
  }
})

test('every preserved title tab follows the native default grid while marker and page tabs retain their own destinations', () => {
  const { model, entry } = fixture('3.\tA\tB\tC\t9'), before = structuredClone(model), layout = layoutDocument(model, measurer)
  const line = layout.lines.find(line => line.target.blockId === entry.id), origin = line.x + line.paragraphOriginXOffset
  const tabs = line.glyphs.filter(glyph => glyph.text === '\t')
  assert.deepEqual(tabs.map(glyph => glyph.offset), [2, 4, 6, 8])
  for (const [index, expected] of [[0, 44], [1, 96], [2, 144]]) {
    const tab = tabs[index]
    close(tab.x + tab.width - origin, expected)
    close(caretRect(layout, { blockId: entry.id, offset: tab.end }).x, tab.x + tab.width)
    assert.equal(hitTestDocument(layout, tab.x + tab.width * 3 / 4, line.y + line.height / 2).offset, tab.end)
  }
  assert.deepEqual(documentTocTabExportEntries(model, layout, budget)[0].stops.map(stop => [stop.offset, stop.positionPx, stop.alignment]),
    [[2, 44, 'left'], [4, 96, 'left'], [6, 144, 'left'], [8, 360, 'right']])
  assert.deepEqual(model, before)
})

for (const table of [false, true]) test(`a cleared ${table ? 'cell' : 'body'} page separator keeps its native default grid, caret, hit and writer destination`, () => {
  for (const [twips, expected] of [[720, 96], [450, 60], [undefined, 72]]) for (const typed of [false, true]) {
    const stops = [{ alignment: 'right', positionTwips: 4800, leader: 'dot' }, { alignment: 'clear', positionTwips: 4800 }]
    const { model, entry } = fixture('😀Alpha\t9', stops, table)
    model.metadata.source = twips === undefined ? {} : { defaultTabStopTwips: twips }
    if (typed) {
      delete entry.metadata.documentToc.numberingTabContext
      entry.metadata.source.details.officeParagraphTabs = { version: 1, direction: 'ltr', stops }
    }
    const before = structuredClone(model), tabs = documentTocTitleTabs(entry, documentTocDefaultTabStop(model))
    assert.deepEqual([...tabs.offsets], [7]); assert.deepEqual(tabs.grid.nativeStops, [])
    const layout = layoutDocument(model, measurer)
    const line = layout.lines.find(line => (line.target.cellBlockId ?? line.target.blockId) === entry.id)
    const tab = line.glyphs.find(glyph => glyph.offset === 7), origin = line.x + line.paragraphOriginXOffset
    assert.equal(tab.end, 8); assert.equal(tab.tab.positionPx, expected); assert.equal(tab.tab.alignment, 'left'); assert.equal(tab.tab.leader, 'none')
    close(tab.x + tab.width - origin, expected)
    close(caretRect(layout, { ...line.target, offset: 8 }).x, tab.x + tab.width)
    const hit = hitTestDocument(layout, tab.x + tab.width * 3 / 4, line.y + line.height / 2)
    assert.equal(hit.offset, 8); assert.equal(hit.cellBlockId ?? hit.blockId, entry.id)
    assert.deepEqual(documentTocTabExportEntries(model, layout, budget)[0].stops,
      [{ offset: 7, positionPx: expected, alignment: 'left', leader: 'none' }])
    assert.deepEqual(model, before)
  }
})

test('a later clear or supported declaration hides unsupported old tab fields while unsupported final fields remain unresolved', () => {
  const { model, entry } = fixture('Alpha\t9', [{ alignment: 'unsupported', positionTwips: 1200, leader: 'heavy' },
    { alignment: 'clear', positionTwips: 1200 }])
  const before = structuredClone(model), cleared = documentTocTitleTabs(entry, 48)
  assert.deepEqual([...cleared.offsets], [5]); assert.deepEqual(cleared.grid.nativeStops, [])
  assert.deepEqual(documentTocTabExportEntries(model, layoutDocument(model, measurer), budget)[0].stops,
    [{ offset: 5, positionPx: 48, alignment: 'left', leader: 'none' }])
  assert.deepEqual(model, before)
  entry.metadata.source.details.style.tabStops.push({ alignment: 'left', positionTwips: 1200, leader: 'hyphen' })
  const restored = structuredClone(model)
  assert.deepEqual(documentTocTabExportEntries(model, layoutDocument(model, measurer), budget)[0].stops,
    [{ offset: 5, positionPx: 80, alignment: 'left', leader: 'dashes' }])
  assert.deepEqual(model, restored)
  entry.metadata.source.details.style.tabStops.push({ alignment: 'unsupported', positionTwips: 1200 })
  const unsupported = structuredClone(model)
  assert.equal(documentTocTitleTabs(entry, 48), undefined)
  assert.throws(() => documentTocTabExportEntries(model, layoutDocument(model, measurer), budget), error => error.code === 'COMPUTE_TASK_FAILED')
  assert.deepEqual(model, unsupported)
})

for (const table of [false, true]) test(`native ${table ? 'cell' : 'body'} title tabs retain center and decimal anchors in the writer packet`, () => {
  const { model, entry } = fixture('3.\tA\tBeta\t12.5\t9', [
    { alignment: 'left', positionTwips: 660 }, { alignment: 'center', positionTwips: 1800, leader: 'dot' },
    { alignment: 'decimal', positionTwips: 3600 }, { alignment: 'right', positionTwips: 4800 },
  ], table)
  const before = structuredClone(model), layout = layoutDocument(model, measurer)
  const line = layout.lines.find(line => (line.target.cellBlockId ?? line.target.blockId) === entry.id), origin = line.x + line.paragraphOriginXOffset
  const center = line.glyphs.find(glyph => glyph.offset === 4), decimal = line.glyphs.find(glyph => glyph.offset === 9)
  close(center.x + center.width - origin, 104); close(decimal.x + decimal.width - origin, 224)
  assert.equal(center.tab.leader, 'dots'); assert.equal(center.tab.positionPx, 120); assert.equal(decimal.tab.positionPx, 240)
  const packet = documentTocTabExportEntries(model, layout, budget)
  assert.deepEqual(packet[0].stops.map(stop => [stop.offset, stop.positionPx, stop.alignment]),
    [[2, 44, 'left'], [4, 120, 'center'], [9, 240, 'decimal'], [14, 320, 'right']])
  const translated = { ...layout, lines: layout.lines.map(line => ({ ...line, x: line.x + 173,
    glyphs: line.glyphs.map(glyph => ({ ...glyph, x: glyph.x + 173 })) })) }
  assert.deepEqual(documentTocTabExportEntries(model, translated, budget), packet)
  assert.deepEqual(model, before)
})

test('typed hanging flags override stale entry context and cleared/bar stops retain their actual roles', () => {
  const { entry } = fixture('3.\tA\tB\t9', [{ alignment: 'left', positionTwips: 900, clear: true },
    { alignment: 'bar', positionTwips: 1800 }])
  entry.style.indentStart = 48; entry.style.hanging = 24
  entry.metadata.documentToc.numberingTabContext.noTabHangIndent = true
  assert.deepEqual(documentTocTitleTabs(entry, 48).grid.nativeStops, [])
  assert.deepEqual(documentTocTitleTabs(entry, 48, false).grid.nativeStops, [{ positionPx: 48, alignment: 'left', leader: 'none' }])
  assert.deepEqual(documentTocTitleTabs(entry, 48, false).grid.barsPx, [120])
})

test('unsupported title stops remain authored data and cannot become guessed native writer destinations', () => {
  const { model, entry } = fixture('3.\tA\tB\t9', [{ alignment: 'num', positionTwips: 900 }]), before = structuredClone(model)
  assert.equal(documentTocTitleTabs(entry, 48), undefined)
  assert.throws(() => documentTocTabExportEntries(model, layoutDocument(model, measurer), budget), error => error.code === 'COMPUTE_TASK_FAILED')
  assert.equal(runText(entry.runs), '3.\tA\tB\t9'); assert.deepEqual(model, before)
})

test('a later clear or replacement at one native position removes the earlier advancing or bar stop', () => {
  const { entry } = fixture('3.\tA\tB\t9', [
    { alignment: 'left', positionTwips: 900 }, { alignment: 'clear', positionTwips: 900 },
    { alignment: 'bar', positionTwips: 1800 }, { alignment: 'center', positionTwips: 1800 },
    { alignment: 'left', positionTwips: 2700 }, { alignment: 'bar', positionTwips: 2700 },
    { alignment: 'bar', positionTwips: 3600 }, { positionTwips: 3600, clear: true },
  ])
  const grid = documentTocTitleTabs(entry, 48).grid
  assert.deepEqual(grid.nativeStops, [{ positionPx: 120, alignment: 'center', leader: 'none' }])
  assert.deepEqual(grid.barsPx, [180])
})

test('a fragment after a drawing keeps the column grid and actual page destination through its source continuation', () => {
  const { entry } = fixture('3.\tA\tB\t9'), before = structuredClone(entry), left = 173
  const bands = [{ x: left + 100, y: 20, width: 260, height: 24 }]
  const row = measureDocumentImageTextRow(entry, undefined, 360, bands, measurer,
    { tocDefaultTabStop: 48 }, undefined, 1, 3, 1000, false, left)
  assert.equal(row.complete, true); assert.equal(row.nextOffset, runText(entry.runs).length)
  const raw = row.fragments[0].raw, line = positionLine(raw, { blockId: entry.id }, bands[0].x, 20, 260, row.height, 0, 'left', false)
  const title = line.glyphs.find(glyph => glyph.offset === 4), page = line.glyphs.find(glyph => glyph.offset === 6)
  close(title.x + title.width - left, 144); assert.equal(title.tab.positionPx, 144)
  close(page.x + page.width + 8 - left, 360); assert.equal(page.tab.positionPx, 360)
  assert.deepEqual(entry, before)
})

test('a cleared page separator after a drawing continues the physical column default grid', () => {
  const { entry } = fixture('ABC\t9', [{ alignment: 'right', positionTwips: 4800, leader: 'dot' },
    { alignment: 'clear', positionTwips: 4800 }]), before = structuredClone(entry), left = 173
  const bands = [{ x: left + 100, y: 20, width: 260, height: 24 }]
  const row = measureDocumentImageTextRow(entry, undefined, 360, bands, measurer,
    { tocDefaultTabStop: 48 }, undefined, 1, 3, 1000, false, left)
  assert.equal(row.complete, true); assert.equal(row.nextOffset, 5)
  const line = positionLine(row.fragments[0].raw, { blockId: entry.id }, bands[0].x, 20, 260, row.height, 0, 'left', false)
  const tab = line.glyphs.find(glyph => glyph.offset === 3)
  assert.equal(tab.tab.positionPx, 144); assert.equal(tab.tab.alignment, 'left'); assert.equal(tab.tab.leader, 'none')
  close(tab.x + tab.width - left, 144)
  assert.deepEqual(entry, before)
})

test('direct fragment measurement keeps hanging-indent geometry and validates its physical frame', () => {
  const { entry } = fixture('3.\tA\tB\t9')
  entry.style.indentStart = 24; entry.style.hanging = 12
  const measured = measureDocumentParagraphLines(entry, undefined, 284, measurer, { tocDefaultTabStop: 48 },
    undefined, 1, 3, 1000, false, 0, { offsetPx: 100, widthPx: 360 })
  const title = measured.lines[0].glyphs.find(glyph => glyph.offset === 1)
  close(measured.lines[0].glyphs.slice(0, 2).reduce((sum, glyph) => sum + glyph.width, 0) + 124, 144)
  assert.equal(title.tab.positionPx, 144)
  assert.throws(() => measureDocumentParagraphLines(entry, undefined, 284, measurer, { tocDefaultTabStop: 48 },
    undefined, 1, 3, 1000, false, 0, { offsetPx: Infinity, widthPx: 360 }), RangeError)
})

test('centered tabs recompute their width after physical wrapping and keep every UTF-16 source glyph once', () => {
  const run = createParagraph('😀\t' + 'B'.repeat(20)).runs[0], before = structuredClone(run)
  const lines = wrapRuns([run], 140, measurer, false, 14.67, undefined, undefined, {
    paragraphTabGrid: { stepPx: 48, defaultStepPx: 48, direction: 'ltr',
      nativeStops: [{ positionPx: 96, alignment: 'center', leader: 'dots' }] },
    paragraphTabOffsets: new Set([2]),
  })
  assert.ok(lines.length > 1)
  assert.equal(lines.flatMap(line => line.glyphs).map(glyph => glyph.text).join(''), run.text)
  assert.equal(new Set(lines.flatMap(line => line.glyphs).map(glyph => glyph.offset)).size, [...run.text].length)
  const line = lines.find(line => line.glyphs.some(glyph => glyph.text === '\t'))
  const index = line.glyphs.findIndex(glyph => glyph.text === '\t'), tab = line.glyphs[index]
  const leading = line.glyphs.slice(0, index).reduce((sum, glyph) => sum + glyph.width, 0)
  const following = line.glyphs.slice(index + 1).reduce((sum, glyph) => sum + glyph.width, 0)
  close(leading + tab.width + following / 2, 96)
  assert.equal(tab.tab.positionPx, 96); assert.equal(tab.tab.alignment, 'center')
  assert.deepEqual(run, before)
})

test('RTL title grids stay unresolved and never produce a fabricated native destination', () => {
  const { model, entry } = fixture('3.\tA\tB\t9')
  entry.style.direction = 'rtl'
  assert.equal(documentTocTitleTabs(entry, 48), undefined)
  assert.throws(() => documentTocTabExportEntries(model, layoutDocument(model, measurer), budget),
    error => error.code === 'COMPUTE_TASK_FAILED')
})
