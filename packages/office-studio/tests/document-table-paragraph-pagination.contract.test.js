import assert from 'node:assert/strict'
import { onTestFinished, test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable, tableForBlock, textTargets } from '../src/features/document/model/document-model.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { DocumentSectionFlow } from '../src/features/document/layout/document-section-flow.ts'
import { appendDocumentBlocks } from '../src/features/document/layout/document-block-layout.ts'
import { documentTableSourceContinuation } from '../src/features/document/layout/document-table-reflow.ts'
import { measureDocumentTable } from '../src/features/document/layout/document-table-measurement.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'

// Unrun implementation contracts. Runtime and Office sample acceptance are deferred.
const measurer = { measure: text => [...text].length * 10 }
function paragraph(id, text = id, patch = {}) {
  const block = { ...createParagraph(text), id }
  Object.assign(block.style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 20, spacingRule: 'exact', wordWrap: true,
    keepLines: false, keepNext: false, widowControl: false, pageBreakBefore: false, ...patch })
  return block
}
function tableBlock(blocks, id = 'table', extraCells = []) {
  const table = createTable(1, 1 + extraCells.length)
  table.style = { layout: 'fixed', cellMargin: { top: 0, right: 0, bottom: 0, left: 0 } }
  table.rows[0].allowSplit = true
  for (const [index, cell] of table.rows[0].cells.entries()) {
    cell.id = id + '-cell-' + index; cell.blocks = [blocks, ...extraCells][index]
  }
  return { ...paragraph(id, ''), type: 'table', runs: [], metadata: { table } }
}
function model(blocks, mode = 15) {
  const value = { ...createBlankDocument(), id: 'cell-paragraph-pagination', blocks,
    page: { width: 240, height: 140, marginTop: 20, marginBottom: 20, marginLeft: 20, marginRight: 20 } }
  if (mode !== null) value.metadata.documentCompatibility = { version: 1, mode }
  return value
}
const cellLines = (result, id) => result.lines.filter(line => line.target.cellBlockId === id && !line.repeatedHeader)
const textOf = lines => lines.flatMap(line => line.glyphs).map(glyph => glyph.text).join('')
const addresses = lines => lines.map(line => [line.page, line.column, line.start, line.end])
const sample = keepLines => [paragraph('prefix', 'A', { lineHeight: 60 }), paragraph('kept', 'B'.repeat(60), { keepLines })]
function runUnbalanced(value) {
  const flow = new DocumentSectionFlow(value), result = { width: 0, height: 0, pages: flow.pages, pageContent: [],
    lines: [], cells: [], images: [], dividers: [], columnSeparators: [], pageHeaderFooters: [], headings: [] }
  appendDocumentBlocks(value.blocks, flow, result, measurer, { balanceColumns: false })
  return result
}

test('only modern nonfirst cell paragraphs move whole; absent mode follows 12 and source stays unchanged', () => {
  for (const mode of [null, 12, 14, 15, 16]) {
    const value = model([tableBlock(sample(true))], mode), before = structuredClone(value), result = layoutDocument(value, measurer)
    const lines = cellLines(result, 'kept')
    assert.equal(lines.length, 3)
    assert.deepEqual(lines.map(line => line.page), mode >= 15 ? [1, 1, 1] : [0, 0, 1])
    assert.equal(textOf(lines), 'B'.repeat(60)); assert.deepEqual(value, before)
  }
})

test('first cell paragraph keepLines does not rewind the body table opening in compatibility 15', () => {
  const render = keepLines => layoutDocument(model([paragraph('body', 'A', { lineHeight: 60 }),
    tableBlock([paragraph('first', 'B'.repeat(60), { keepLines })])]), measurer)
  const kept = cellLines(render(true), 'first'), free = cellLines(render(false), 'first')
  assert.deepEqual(addresses(kept), addresses(free)); assert.deepEqual(kept.map(line => line.page), [0, 0, 1])
  assert.equal(textOf(kept), 'B'.repeat(60))
})

test('cell keepNext, widowControl and pageBreakBefore preserve author flags without body backtracking', () => {
  for (const mode of [12, 15]) for (const flag of ['keepNext', 'widowControl', 'pageBreakBefore']) {
    const blocks = [paragraph('prefix', 'A', { lineHeight: 80 }), paragraph('subject', 'B'.repeat(40)), paragraph('tail', 'C')]
    const value = model([tableBlock(blocks)], mode), baseline = layoutDocument(value, measurer)
    blocks[flag === 'keepNext' ? 0 : 1].style[flag] = true
    const before = structuredClone(value), result = layoutDocument(value, measurer)
    assert.deepEqual(result.lines.map(line => [line.target.cellBlockId, ...addresses([line])[0]]),
      baseline.lines.map(line => [line.target.cellBlockId, ...addresses([line])[0]]))
    assert.deepEqual(value, before)
  }
})

test('cell keepLines inherits the document default and respects explicit false and nontraditional pagination', () => {
  for (const explicit of [undefined, false]) {
    const blocks = sample(false); delete blocks[1].style.keepLines
    if (explicit !== undefined) blocks[1].style.keepLines = explicit
    const value = model([tableBlock(blocks)]); value.defaultStyle.paragraph.keepLines = true
    assert.equal(cellLines(layoutDocument(value, measurer), 'kept')[0].page, explicit === false ? 0 : 1)
  }
  const block = tableBlock(sample(true)), result = measureDocumentTable(block, 200, new Map(), measurer, 0, 100,
    { paragraphCompatibilityMode: 15, paragraphKeepLinesDefault: true, paragraphBorderTraditional: false })
  assert.equal(result.indivisible.some(interval => interval.kind === 'paragraph'), false)
})

test('an oversized modern cell paragraph starts fresh then progresses with every UTF16 source position retained', () => {
  const source = '中😀ABCD'.repeat(40), value = model([tableBlock([
    paragraph('prefix', 'A', { lineHeight: 60 }), paragraph('oversized', source, { keepLines: true }),
  ])]), before = structuredClone(value), result = layoutDocument(value, measurer), lines = cellLines(result, 'oversized')
  assert.equal(lines[0].page, 1); assert.ok(new Set(lines.map(line => line.page)).size > 1)
  assert.equal(lines[0].start, 0); assert.equal(lines.at(-1).end, source.length); assert.equal(textOf(lines), source)
  for (let index = 1; index < lines.length; index++) assert.equal(lines[index].start, lines[index - 1].end)
  for (const page of result.pages) assert.ok(result.lines.some(line => line.page === page.index))
  assert.deepEqual(value, before)
})

test('unequal continuation columns remeasure an unstarted kept paragraph and preserve a long source suffix', () => {
  for (const widths of [[80, 200], [200, 80]]) {
    const source = '中😀ABCD'.repeat(30), value = model([tableBlock([
      paragraph('prefix', 'A', { lineHeight: 60 }), paragraph('kept', source, { keepLines: true }),
    ])]); value.page.width = 340
    value.sectionSetup = { columnProperties: [{ width: widths[0], paddingEnd: 20 }, { width: widths[1], paddingEnd: 0 }] }
    const before = structuredClone(value), result = runUnbalanced(value), lines = cellLines(result, 'kept')
    assert.deepEqual([lines[0].page, lines[0].column], [0, 1]); assert.equal(textOf(lines), source)
    assert.equal(lines[0].start, 0); assert.equal(lines.at(-1).end, source.length)
    assert.ok(result.tableFragments.some(fragment => fragment.column === 0 && fragment.width === widths[0]))
    assert.ok(result.tableFragments.some(fragment => fragment.column === 1 && fragment.width === widths[1]))
    assert.deepEqual(value, before)
  }
})

test('source reflow relaxes keepLines only after a real line and preserves remaining opening clearance', () => {
  const blocks = sample(true); blocks[1].style.spaceBefore = 40
  const block = tableBlock(blocks), display = { paragraphCompatibilityMode: 15 }
  const measured = measureDocumentTable(block, 200, new Map(), measurer, 0, 100, display)
  const first = measured.lines.find(line => line.target.cellBlockId === 'kept')
  const beforeLine = documentTableSourceContinuation(block, measured, first.y - 20)
  assert.equal(beforeLine.content.paragraphs.get('kept').lineIndex, 0)
  const unstarted = measureDocumentTable(block, 100, new Map(), measurer, 0, 100, display, undefined, beforeLine)
  assert.equal(unstarted.lines[0].y, 20); assert.ok(unstarted.indivisible.some(interval => interval.kind === 'paragraph'))
  const afterLine = documentTableSourceContinuation(block, measured, first.y + first.height)
  const continued = measureDocumentTable(block, 100, new Map(), measurer, 0, 100, display, undefined, afterLine)
  assert.equal(continued.indivisible.some(interval => interval.kind === 'paragraph'), false)
  assert.equal(textOf(continued.lines), blocks[1].runs[0].text.slice(first.end))
})

test('nested table cells keep their own nonfirst paragraph and stable text targets', () => {
  const inner = tableBlock(sample(true), 'inner'), outer = tableBlock([inner], 'outer')
  const value = model([outer]), before = structuredClone(value), result = layoutDocument(value, measurer), lines = cellLines(result, 'kept')
  assert.ok(lines.every(line => line.page === 1 && line.target.blockId === 'inner'))
  assert.equal(textOf(lines), 'B'.repeat(60))
  assert.ok(result.cells.some(cell => cell.tableId === 'inner' && cell.depth === 1)); assert.deepEqual(value, before)
})

test('parallel cells with staggered lines preserve every paragraph while a modern keep moves to the next page', () => {
  const subject = paragraph('kept', 'B'.repeat(30), { keepLines: true })
  const peer = paragraph('peer', 'C'.repeat(70), { lineHeight: 15 })
  const value = model([tableBlock([paragraph('prefix', 'A', { lineHeight: 60 }), subject], 'table', [[peer]])])
  const before = structuredClone(value), result = layoutDocument(value, measurer)
  assert.ok(cellLines(result, 'kept').every(line => line.page === 1))
  assert.equal(textOf(cellLines(result, 'kept')), subject.runs[0].text)
  assert.equal(textOf(cellLines(result, 'peer')), peer.runs[0].text); assert.deepEqual(value, before)
})

test('a fitting nonsplitting row retains its stronger whole-row placement', () => {
  const block = tableBlock([paragraph('prefix', 'A'), paragraph('kept', 'B'.repeat(40), { keepLines: true })])
  tableForBlock(block).rows[0].allowSplit = false
  const value = model([paragraph('body', 'X', { lineHeight: 60 }), block]), result = layoutDocument(value, measurer)
  assert.ok(result.lines.filter(line => line.target.cellBlockId).every(line => line.page === 1))
  assert.equal(textOf(cellLines(result, 'prefix')), 'A'); assert.equal(textOf(cellLines(result, 'kept')), 'B'.repeat(40))
})

test('conflicting parallel-cell keep openings still publish whole lines without losing a peer suffix', () => {
  const peer = paragraph('peer', 'C'.repeat(20), { lineHeight: 90 })
  const value = model([tableBlock([paragraph('prefix', 'A', { lineHeight: 10 }),
    paragraph('kept', 'B'.repeat(60), { keepLines: true })], 'table', [[peer]])])
  const result = layoutDocument(value, measurer)
  assert.equal(textOf(cellLines(result, 'kept')), 'B'.repeat(60)); assert.equal(textOf(cellLines(result, 'peer')), 'C'.repeat(20))
  for (const page of result.pages) assert.ok(result.lines.some(line => line.page === page.index))
  assert.ok(result.pages.length < 10)
})

test('overlapping oversized peer lines retain complete text when neither can fit a physical page', () => {
  const value = model([tableBlock([paragraph('tall', 'A', { lineHeight: 120 })], 'table',
    [[paragraph('taller', 'B', { lineHeight: 180 })]])]), before = structuredClone(value)
  const result = layoutDocument(value, measurer)
  assert.equal(textOf(cellLines(result, 'tall')), 'A'); assert.equal(textOf(cellLines(result, 'taller')), 'B')
  assert.equal(cellLines(result, 'tall')[0].page, cellLines(result, 'taller')[0].page)
  assert.deepEqual(value, before)
})

test('all four cell flags use the command history and survive public saved reopening with compatibility 15', () => {
  for (const flag of ['keepLines', 'keepNext', 'widowControl', 'pageBreakBefore']) {
    const value = model([tableBlock(sample(false))]), studio = new OfficeStudio({ document: value })
    onTestFinished(() => studio.dispose()); studio.activateDocument(value.id)
    const document = new FDocument(studio, value.id), before = structuredClone(document.getModel().blocks)
    const target = textTargets(document.getModel()).find(target => target.cellBlockId === 'kept')
    const selection = { anchor: { ...target, offset: 0 }, focus: { ...target, offset: 0 } }
    assert.equal(document.executeCommand({ id: 'doc.command.format-paragraph', patch: { [flag]: true } }, selection).changed, true)
    const after = structuredClone(document.getModel().blocks)
    assert.equal(tableForBlock(after[0]).rows[0].cells[0].blocks[1].style[flag], true)
    assert.equal(document.undo(), true); assert.deepEqual(document.getModel().blocks, before)
    assert.equal(document.redo(), true); assert.deepEqual(document.getModel().blocks, after)
    const reopened = new OfficeStudio({ document: document.save() }); onTestFinished(() => reopened.dispose())
    const saved = new FDocument(reopened, value.id).getModel()
    assert.equal(tableForBlock(saved.blocks[0]).rows[0].cells[0].blocks[1].style[flag], true)
    assert.deepEqual(saved.metadata.documentCompatibility, { version: 1, mode: 15 })
  }
})
