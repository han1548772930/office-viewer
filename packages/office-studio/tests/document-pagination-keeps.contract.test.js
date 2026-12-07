import assert from 'node:assert/strict'
import { onTestFinished, test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable } from '../src/features/document/model/document-model.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { DocumentSectionFlow } from '../src/features/document/layout/document-section-flow.ts'
import { appendDocumentBlocks, appendDocumentBlockSteps } from '../src/features/document/layout/document-block-layout.ts'
import { documentToolbarState } from '../src/components/document/document-toolbar-state.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FDocument } from '../src/api/facade.ts'

// Implementation drafts only: no runtime acceptance has been performed.
const measurer = { measure: text => [...text].length * 10 }
function paragraph(id, text = id, style = {}) {
  const block = { ...createParagraph(text), id }
  Object.assign(block.style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 20, spacingRule: 'exact', wordWrap: true,
    keepLines: false, keepNext: false, widowControl: false, pageBreakBefore: false, ...style })
  return block
}
function model(blocks, contentHeight = 100) {
  return { ...createBlankDocument(), id: 'pagination-keeps', blocks,
    page: { width: 260, height: contentHeight + 40, marginTop: 20, marginBottom: 20, marginLeft: 20, marginRight: 20 } }
}
function empty(flow) {
  return { width: 0, height: 0, pages: flow.pages, pageContent: [], lines: [], cells: [], images: [], dividers: [],
    columnSeparators: [], pageHeaderFooters: [], headings: [] }
}
const linesOf = (result, id) => result.lines.filter(line => line.target.blockId === id)
const address = line => [line.page, line.column]
const textOf = lines => lines.flatMap(line => line.glyphs).map(glyph => glyph.text).join('')

test('a fitting keepNext chain longer than 32 paragraphs moves together and yields without dropping its tail', () => {
  const chain = Array.from({ length: 40 }, (_, index) => paragraph('chain-' + index, 'x', { lineHeight: 10, keepNext: index < 39 }))
  const value = model([paragraph('prior', 'A', { lineHeight: 100 }), ...chain], 420), before = structuredClone(value)
  const flow = new DocumentSectionFlow(value), result = empty(flow), progress = []
  for (const step of appendDocumentBlockSteps(value.blocks, flow, result, measurer)) progress.push(step)
  const lines = result.lines.filter(line => line.target.blockId.startsWith('chain-'))
  assert.equal(lines.length, 40); assert.ok(lines.every(line => line.page === 1))
  assert.equal(result.pages.length, 2)
  assert.ok(progress.some(step => step.completed === 33 && step.total === 41))
  assert.deepEqual(value, before)
})

test('an oversized keepNext chain terminates with all text and no permanently reserved empty pages', () => {
  const chain = Array.from({ length: 80 }, (_, index) => paragraph('chain-' + index, 'x', { keepNext: index < 79 }))
  const value = model(chain), before = structuredClone(value), result = layoutDocument(value, measurer)
  assert.equal(result.lines.length, 80); assert.equal(textOf(result.lines), 'x'.repeat(80))
  assert.ok(result.pages.length <= 21)
  for (const page of result.pages) assert.ok(result.lines.some(line => line.page === page.index))
  assert.deepEqual(value, before)
})

function withObstacle(keepLines, kind) {
  const block = paragraph('kept', 'B'.repeat(kind === 'single' ? 40 : 44), { keepLines })
  const value = model([block]), flow = new DocumentSectionFlow(value), result = empty(flow)
  flow.consume(60)
  const x = flow.column.x, y = flow.cursor
  const obstacle = kind === 'single' ? { x, y, width: 140, height: 100, wrappingStyle: 'wrapSquare', wrapSide: 'right' }
    : kind === 'both' ? { x: x + 80, y, width: 60, height: 100, wrappingStyle: 'wrapSquare', wrapSide: 'both' }
      : { x, y: y + 20, width: 220, height: 40, wrappingStyle: 'wrapTopAndBottom', wrapSide: 'both' }
  flow.addImageObstacle(obstacle)
  appendDocumentBlocks(value.blocks, flow, result, measurer)
  return { value, result }
}

test('keepLines uses actual single-band wrapping before publishing the first line', () => {
  const kept = withObstacle(true, 'single'), free = withObstacle(false, 'single')
  assert.ok(linesOf(kept.result, 'kept').every(line => line.page === 1))
  assert.equal(linesOf(free.result, 'kept')[0].page, 0)
  assert.equal(textOf(linesOf(kept.result, 'kept')), 'B'.repeat(40))
  assert.equal(kept.value.blocks[0].style.keepLines, true)
})

test('keepLines counts both wrap fragments as one row and includes later vertical float clearance', () => {
  for (const kind of ['both', 'vertical']) {
    const kept = withObstacle(true, kind), free = withObstacle(false, kind)
    assert.ok(linesOf(kept.result, 'kept').every(line => line.page === 1))
    assert.equal(linesOf(free.result, 'kept')[0].page, 0)
    assert.equal(textOf(linesOf(kept.result, 'kept')), 'B'.repeat(44))
    assert.equal(linesOf(kept.result, 'kept').at(-1).end, 44)
  }
})

test('keepNext successor reservation remeasures a narrower continuation column', () => {
  const first = paragraph('long', Array.from({ length: 11 }, () => 'X').join('\u2028'), { keepNext: true })
  const successor = paragraph('next', 'B'.repeat(32), { keepLines: true }), value = model([first, successor], 140)
  value.page.width = 340
  value.sectionSetup = { columnProperties: [{ width: 200, paddingEnd: 20 }, { width: 80, paddingEnd: 0 }] }
  const before = structuredClone(value), result = layoutDocument(value, measurer)
  const tail = linesOf(result, 'long').at(-1), next = linesOf(result, 'next')[0]
  assert.deepEqual(address(tail), address(next)); assert.equal(tail.page, 1)
  assert.equal(linesOf(result, 'long').length, 11); assert.equal(textOf(linesOf(result, 'next')), 'B'.repeat(32))
  assert.deepEqual(value, before)
})

function tableBlock(id, lines, allowSplit) {
  const table = createTable(1, 1)
  table.rows[0].cells[0].blocks = [paragraph(id + '-cell', Array.from({ length: lines }, () => 'Cell').join('\u2028'))]
  table.rows[0].allowSplit = allowSplit
  return { ...paragraph(id, ''), type: 'table', runs: [], metadata: { table } }
}

test('a kept paragraph follows its next table opening across a page boundary', () => {
  for (const allowSplit of [true, false]) {
    const heading = paragraph('heading', 'Heading', { keepNext: true }), table = tableBlock('table', 2, allowSplit)
    const value = model([paragraph('prior', 'A', { lineHeight: 60 }), heading, table]), before = structuredClone(value)
    const result = layoutDocument(value, measurer), firstCell = result.lines.find(line => line.target.cellBlockId === 'table-cell')
    assert.equal(linesOf(result, 'heading')[0].page, 1)
    assert.deepEqual(address(linesOf(result, 'heading')[0]), address(firstCell))
    assert.deepEqual(value, before)
  }
})

test('a long kept predecessor reserves the first table fragment and allows an oversized row to continue', () => {
  const preceding = paragraph('long', Array.from({ length: 12 }, () => 'X').join('\u2028'), { keepNext: true })
  const value = model([preceding, tableBlock('table', 8, false)]), result = layoutDocument(value, measurer)
  const firstCell = result.lines.find(line => line.target.cellBlockId === 'table-cell')
  assert.deepEqual(address(linesOf(result, 'long').at(-1)), address(firstCell))
  const cells = result.lines.filter(line => line.target.cellBlockId === 'table-cell')
  assert.equal(cells.length, 8); assert.ok(new Set(cells.map(line => line.page)).size > 1)
})

test('explicit break and pageBreakBefore override keepNext for a chain and a following table', () => {
  const heading = paragraph('heading', 'H', { keepNext: true }), next = paragraph('next', 'N', { pageBreakBefore: true })
  const first = layoutDocument(model([heading, next]), measurer)
  assert.equal(linesOf(first, 'heading')[0].page, 0); assert.equal(linesOf(first, 'next')[0].page, 1)
  const page = { ...paragraph('break', ''), type: 'pageBreak', runs: [] }
  const second = layoutDocument(model([heading, page, tableBlock('table', 2, false)]), measurer)
  assert.equal(linesOf(second, 'heading')[0].page, 0)
  assert.equal(second.lines.find(line => line.target.cellBlockId === 'table-cell').page, 1)
})

test('all four public pagination switches share mixed state, isolated undo/redo, and saved reopening', () => {
  const keys = ['keepNext', 'keepLines', 'widowControl', 'pageBreakBefore']
  for (const key of keys) {
    const first = paragraph('a'), last = paragraph('b', 'b', { [key]: true }), value = model([first, last])
    const range = { anchor: { blockId: first.id, offset: 0 }, focus: { blockId: last.id, offset: 1 } }
    assert.ok(documentToolbarState(value, range).mixedParagraph.includes(key))
    const studio = new OfficeStudio({ document: value }); onTestFinished(() => studio.dispose())
    studio.activateDocument(value.id); const document = new FDocument(studio, value.id), before = document.getModel().blocks
    assert.equal(document.executeCommand({ id: 'doc.command.format-paragraph', patch: { [key]: true } }, range).changed, true)
    const after = document.getModel().blocks
    assert.ok(after.every(block => block.style[key] === true))
    for (const other of keys.filter(field => field !== key)) assert.deepEqual(after.map(block => block.style[other]), before.map(block => block.style[other]))
    assert.equal(document.undo(), true); assert.deepEqual(document.getModel().blocks, before)
    assert.equal(document.redo(), true); assert.deepEqual(document.getModel().blocks, after)
    const reopened = new OfficeStudio({ document: document.save() }); onTestFinished(() => reopened.dispose())
    const current = new FDocument(reopened, value.id)
    assert.deepEqual(current.getBody().paragraphs, document.getBody().paragraphs)
    assert.equal(current.getBody().dataStream, document.getBody().dataStream)
    assert.deepEqual(current.getModel().blocks.map(block => block.id), after.map(block => block.id))
    after.forEach((block, index) => {
      for (const [key, value] of Object.entries(block.style)) assert.deepEqual(current.getModel().blocks[index].style[key], value)
    })
  }
})
