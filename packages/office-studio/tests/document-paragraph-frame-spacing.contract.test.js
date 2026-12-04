import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable } from '../src/features/document/model/document-model.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { DocumentSectionFlow } from '../src/features/document/layout/document-section-flow.ts'
import { appendDocumentBlocks } from '../src/features/document/layout/document-block-layout.ts'
import { columnBalanceReplay, sameColumnBalanceCoverage } from '../src/features/document/layout/document-column-balance-coverage.ts'
import { measureDocumentTable } from '../src/features/document/layout/document-table-measurement.ts'

// Unrun implementation drafts. Runtime/Office verification belongs to the unified phase.
const measurer = { measure: text => [...text].length * 10 }
const near = (actual, expected) => assert.ok(Math.abs(actual - expected) < 1e-6, `${actual} != ${expected}`)
function paragraph(id, text = id, patch = {}) {
  const block = { ...createParagraph(text), id }
  Object.assign(block.style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 20, spacingRule: 'exact', wordWrap: true,
    keepNext: false, keepLines: false, widowControl: false, pageBreakBefore: false, ...patch })
  return block
}
const token = (id, type) => ({ ...paragraph(id, ''), type, runs: [] })
const section = (id, type, setup = {}) => ({ ...token(id, 'sectionBreak'), sectionBreak: { type, setup } })
function model(blocks, columns = 1) {
  return { ...createBlankDocument(), id: 'frame-spacing', blocks,
    page: { width: 260, height: 140, marginTop: 20, marginBottom: 20, marginLeft: 20, marginRight: 20 },
    sectionSetup: { columnCount: columns, columnGap: columns > 1 ? 20 : 0 } }
}
function run(value, flowOptions = {}, blockOptions = {}) {
  const flow = new DocumentSectionFlow(value, flowOptions), result = empty(flow)
  appendDocumentBlocks(value.blocks, flow, result, measurer, blockOptions)
  return { flow, result }
}
function empty(flow) {
  return { width: 0, height: 0, pages: flow.pages, pageContent: [], lines: [], cells: [], images: [], dividers: [],
    columnSeparators: [], pageHeaderFooters: [], headings: [] }
}
const first = (result, id) => result.lines.find(line => line.target.blockId === id)
const top = (result, line) => result.pages.find(page => page.index === line.page).sections
  .find(part => part.fragment === line.sectionFragment).columns[line.column].y
const glyphs = lines => lines.flatMap(line => line.glyphs.map(glyph => [glyph.offset, glyph.end, glyph.text]))

test('first document fixed spacing is retained, Auto is zero, and author style is immutable', () => {
  for (const automatic of [false, true]) {
    const value = model([paragraph('first', 'First', { spaceBefore: 24, beforeAutoSpacing: automatic })]), before = structuredClone(value)
    const result = layoutDocument(value, measurer), line = first(result, 'first')
    near(line.y - top(result, line), automatic ? 0 : 24)
    assert.equal(line.paragraphSpaceBefore, automatic ? 0 : 24)
    assert.deepEqual(value, before)
  }
})

test('automatic page overflow suppresses fixed and Auto before spacing even when that spacing caused the move', () => {
  for (const automatic of [false, true]) {
    const value = model([paragraph('prior', 'A', { lineHeight: 80 }), paragraph('next', 'B', { spaceBefore: 35, beforeAutoSpacing: automatic })])
    const before = structuredClone(value), result = layoutDocument(value, measurer), line = first(result, 'next')
    assert.equal(result.pages.length, 2); assert.equal(line.page, 1)
    near(line.y, top(result, line)); assert.equal(line.paragraphSpaceBefore, 0)
    assert.deepEqual(value, before)
  }
})

test('manual page and column tokens preserve spacing and consecutive page tokens preserve blank pages', () => {
  for (const kind of ['pageBreak', 'columnBreak']) {
    const result = layoutDocument(model([paragraph('prior'), token('break', kind), paragraph('next', 'B', { spaceBefore: 24 })], 2), measurer)
    const line = first(result, 'next')
    assert.deepEqual([line.page, line.column], kind === 'pageBreak' ? [1, 0] : [0, 1])
    near(line.y - top(result, line), 24)
  }
  const result = layoutDocument(model([paragraph('prior'), token('break1', 'pageBreak'), token('break2', 'pageBreak'),
    paragraph('next', 'B', { spaceBefore: 24 })]), measurer)
  assert.equal(first(result, 'next').page, 2); assert.equal(result.pages.length, 3)
  near(first(result, 'next').y - top(result, first(result, 'next')), 24)
})

test('modern paragraph pageBreakBefore suppresses spacing after relocation and leaves document-first spacing intact', () => {
  const block = paragraph('next', 'B', { spaceBefore: 24, pageBreakBefore: true })
  const modern = model([paragraph('prior'), block], 2)
  modern.metadata.documentCompatibility = { version: 1, mode: 15 }
  const result = layoutDocument(modern, measurer), line = first(result, 'next')
  assert.deepEqual([line.page, line.column], [1, 0]); near(line.y, top(result, line))
  const initialModel = model([block]); initialModel.metadata.documentCompatibility = { version: 1, mode: 15 }
  const initial = layoutDocument(initialModel, measurer), only = first(initial, 'next')
  assert.equal(only.page, 0); near(only.y - top(initial, only), 24)
})

test('compatibility 12 and 14 retain pageBreakBefore spacing, 15 suppresses it, and absent native provenance defaults to 12', () => {
  for (const compatibility of [undefined, { version: 1 }, { version: 1, mode: 12 }, { version: 1, mode: 14 }, { version: 1, mode: 15 }]) {
    const block = paragraph('next', 'B', { spaceBefore: 24, pageBreakBefore: true }), value = model([paragraph('prior'), block], 2)
    if (compatibility) value.metadata.documentCompatibility = compatibility
    const before = structuredClone(value), result = layoutDocument(value, measurer), line = first(result, 'next')
    assert.equal(line.page, 1); near(line.y - top(result, line), compatibility?.mode === 15 ? 0 : 24)
    assert.deepEqual(value, before)
  }
})

test('legacy compatibility preserves pageBreakBefore spacing through a later reference-page relocation', () => {
  for (const mode of [12, 14, 15]) {
    const value = model([]), flow = new DocumentSectionFlow({ ...value, metadata: { documentCompatibility: { version: 1, mode } } })
    flow.consume(20)
    const start = flow.paragraphFlowStart(); flow.paragraphPageBreakBefore(); flow.advanceToPage(2)
    assert.equal(flow.paragraphSpaceBefore(24, start, true, true), mode <= 14 ? 24 : 0)
    assert.equal(flow.paragraphSpaceBefore(24, start, true, false), 0)
  }
})

test('keepNext moves its opening to a new column and retains successor spacing on the same frame', () => {
  const value = model([paragraph('prior', 'A', { lineHeight: 60 }), paragraph('kept', 'K', { spaceBefore: 25, keepNext: true }),
    paragraph('successor', 'S', { spaceBefore: 10 })], 2)
  const result = layoutDocument(value, measurer), kept = first(result, 'kept'), successor = first(result, 'successor')
  assert.deepEqual([kept.page, kept.column], [0, 1]); near(kept.y, top(result, kept))
  assert.deepEqual([successor.page, successor.column], [kept.page, kept.column])
  near(successor.y - kept.y - kept.height, 10)
})

test('keepLines and widow openings remove moved spacing without losing source offsets', () => {
  for (const rule of ['keepLines', 'widowControl']) {
    const text = 'B'.repeat(30), block = paragraph('kept', text, { spaceBefore: 12, [rule]: true })
    const result = layoutDocument(model([paragraph('prior', 'A', { lineHeight: 80 }), block]), measurer)
    const lines = result.lines.filter(line => line.target.blockId === 'kept')
    assert.equal(lines[0].page, 1); near(lines[0].y, top(result, lines[0]))
    assert.equal(lines[0].start, 0); assert.equal(lines.at(-1).end, text.length)
    assert.equal(lines.flatMap(line => line.glyphs).map(glyph => glyph.text).join(''), text)
  }
})

test('paragraph continuations never repeat the opening spacing', () => {
  const value = model([paragraph('long', 'B'.repeat(240), { spaceBefore: 25 })]), result = layoutDocument(value, measurer)
  const lines = result.lines.filter(line => line.target.blockId === 'long')
  near(lines[0].y - top(result, lines[0]), 25)
  const later = lines.filter((line, index) => index > 0 && lines[index - 1].page !== line.page)
  assert.ok(later.length > 0)
  for (const line of later) { near(line.y, top(result, line)); assert.equal(line.paragraphSpaceBefore, undefined) }
  assert.equal(lines.at(-1).end, 240)
})

test('same-page existing column starts differ from a paragraph pushed through an empty initial frame', () => {
  const value = model([], 2), flow = new DocumentSectionFlow(value)
  flow.consume(80)
  const started = flow.paragraphFlowStart(); flow.ensureRoom(40)
  assert.equal(flow.paragraphSpaceBefore(20, started, true), 0)
  assert.equal(flow.paragraphSpaceBefore(20, flow.paragraphFlowStart(), true), 20)
  flow.nextColumn()
  assert.equal(flow.paragraphSpaceBefore(20, flow.paragraphFlowStart(), true), 0)
  assert.equal(flow.paragraphSpaceBefore(20, flow.paragraphFlowStart(), false), 20)
})

test('later section openings retain spacing on the section starting page and suppress it on later-page relocation', () => {
  const boundary = section('later', 'nextPage', { columnCount: 2, columnGap: 20 })
  const value = model([paragraph('prior'), boundary, paragraph('after', 'B', { spaceBefore: 24 })], 2)
  const result = layoutDocument(value, measurer), line = first(result, 'after')
  near(line.y - top(result, line), 24)
  const flow = new DocumentSectionFlow(value); flow.consume(20); flow.startSection(boundary.id, 'nextPage'); flow.consume(80)
  const start = flow.paragraphFlowStart(); flow.ensureRoom(40)
  assert.equal(flow.paragraphSpaceBefore(24, start, true), 24)
  flow.consume(80); flow.ensureRoom(40)
  assert.equal(flow.paragraphSpaceBefore(24, start, true), 0)
})

test('decorated-container preflight retains the real first-paragraph origin', () => {
  const child = paragraph('child', 'B', { spaceBefore: 30 }), quote = { ...paragraph('quote', ''), type: 'quote', runs: [], children: [child] }
  const result = layoutDocument(model([paragraph('prior', 'A', { lineHeight: 80 }), quote]), measurer), line = first(result, 'child')
  assert.equal(line.page, 1); assert.equal(line.paragraphSpaceBefore, 0)
  assert.ok(result.containers.some(item => item.blockId === quote.id && item.page === line.page))
})

test('auxiliary flows retain their own opening spacing after automatic overflow', () => {
  const value = model([paragraph('prior', 'A', { lineHeight: 80 }), paragraph('next', 'B', { spaceBefore: 24 })])
  const result = run(value, { paragraphSpacingHost: 'auxiliary' }).result, line = first(result, 'next')
  assert.equal(line.page, 1); near(line.y - top(result, line), 24)
  const nontraditional = structuredClone(value); nontraditional.metadata.documentFlavor = 2
  const alternate = layoutDocument(nontraditional, measurer), other = first(alternate, 'next')
  near(other.y - top(alternate, other), 24)
})

test('nested table cells retain physical before spacing independently of the outer body page', () => {
  const inner = createTable(1, 1), cellParagraph = paragraph('inner-p', 'B', { spaceBefore: 24 })
  inner.rows[0].cells[0].blocks = [cellParagraph]
  const innerBlock = { ...paragraph('inner-table', ''), type: 'table', runs: [], metadata: { table: inner } }
  const outer = createTable(1, 1); outer.rows[0].cells[0].blocks = [innerBlock]
  const outerBlock = { ...paragraph('outer-table', ''), type: 'table', runs: [], metadata: { table: outer } }
  const before = structuredClone(outerBlock), spaced = measureDocumentTable(outerBlock, 220, new Map(), measurer)
  assert.deepEqual(outerBlock, before)
  cellParagraph.style.spaceBefore = 0
  const plain = measureDocumentTable(outerBlock, 220, new Map(), measurer)
  const find = result => result.lines.find(line => line.target.cellBlockId === 'inner-p')
  near(find(spaced).y - find(plain).y, 24)
  cellParagraph.style.spaceBefore = 24
  const value = model([token('page', 'pageBreak'), outerBlock]), result = layoutDocument(value, measurer)
  const nestedLine = result.lines.find(line => line.target.cellBlockId === 'inner-p')
  assert.equal(nestedLine.page, 1)
  assert.deepEqual(outerBlock, before)
})

test('column replay keeps a suppressed first paragraph spacing and exact source coverage', () => {
  const value = model([paragraph('prior', 'A', { lineHeight: 80 }), paragraph('next', 'B', { spaceBefore: 24 })])
  const { flow, result } = run(value), belongs = item => item.page === 1
  const replay = columnBalanceReplay(result, value.blocks, belongs)
  assert.ok(replay); assert.equal(replay.continuation.lineIndex, 0); assert.equal(replay.continuation.spaceBefore, 0)
  const trial = flow.columnBalanceTrial(60), candidate = empty(trial)
  appendDocumentBlocks(replay.blocks, trial, candidate, measurer, { continuation: replay.continuation, balanceColumns: false })
  const line = first(candidate, 'next'); near(line.y, trial.column.y)
  assert.equal(line.paragraphSpaceBefore, 0)
  const source = { ...result, lines: result.lines.filter(belongs) }
  assert.ok(sameColumnBalanceCoverage(source, candidate))
  assert.deepEqual(glyphs(candidate.lines), glyphs(source.lines))
})
