import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createRun, runText } from '../src/features/document/model/document-model.ts'
import { setDocumentImageAtom } from '../src/features/document/images/document-image-atom.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { DocumentSectionFlow } from '../src/features/document/layout/document-section-flow.ts'
import { appendDocumentBlocks } from '../src/features/document/layout/document-block-layout.ts'
import { documentParagraphFloatingPlacement, documentParagraphFloatingObstacles } from '../src/features/document/layout/document-paragraph-floating.ts'
import { measureDocumentParagraphFlowSteps } from '../src/features/document/layout/document-paragraph-flow-measurement.ts'
import { measureDocumentImageTextRowSteps, paragraphGeometry } from '../src/features/document/layout/document-paragraph-layout.ts'
import { completeDocumentLayout } from '../src/features/document/layout/document-layout-types.ts'

// Deferred implementation drafts. No runtime, browser, or Office acceptance is implied.
const measurer = { measure: text => [...text].length * 10 }
function paragraph(id, text = id, patch = {}) {
  const block = { ...createParagraph(text), id }
  Object.assign(block.style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 20, spacingRule: 'exact', wordWrap: true,
    keepLines: false, keepNext: false, widowControl: false, pageBreakBefore: false, ...patch })
  return block
}
function model(blocks) {
  const value = { ...createBlankDocument(), id: 'obstacle-pagination', blocks,
    page: { width: 260, height: 140, marginTop: 20, marginBottom: 20, marginLeft: 20, marginRight: 20 } }
  value.metadata.documentCompatibility = { version: 1, mode: 15 }
  return value
}
function float(block, id, patch = {}) {
  const atom = createRun('')
  setDocumentImageAtom(atom, id, { src: 'data:image/png;base64,AA==', alt: id, width: 140, height: 80,
    wrappingStyle: 'wrapSquare', wrapSide: 'right', positionH: { relativeFrom: 1, posOffset: 0 },
    positionV: { relativeFrom: 1, posOffset: 0 }, ...patch })
  block.runs.unshift(atom); return block
}
function withObstacle(block, height = 100, prefix = 0) {
  const value = model([block]), flow = new DocumentSectionFlow(value), result = empty(flow)
  if (prefix) flow.consume(prefix)
  flow.addImageObstacle({ x: flow.column.x + 80, y: flow.column.y, width: 60, height, wrappingStyle: 'wrapSquare', wrapSide: 'both' })
  appendDocumentBlocks(value.blocks, flow, result, measurer, { balanceColumns: false })
  return { value, result }
}
function empty(flow) {
  return { width: 0, height: 0, pages: flow.pages, pageContent: [], lines: [], cells: [], images: [], dividers: [],
    columnSeparators: [], pageHeaderFooters: [], headings: [] }
}
const linesOf = (result, id) => result.lines.filter(line => line.target.blockId === id)
const rowsOf = (result, id, page) => [...new Set(linesOf(result, id).filter(line => page === undefined || line.page === page)
  .map(line => line.rowKey ?? `${line.page}:${line.column}:${line.start}`))]
const textOf = lines => lines.flatMap(line => line.glyphs).filter(glyph => !glyph.imageAtom).map(glyph => glyph.text).join('')
const address = line => [line.page, line.column]

test('long paragraphs fill five actual multi-band rows instead of reserving the following row at every step', () => {
  const block = paragraph('long', 'B'.repeat(144), { widowControl: true }), before = structuredClone(block)
  const { result } = withObstacle(block)
  assert.equal(rowsOf(result, 'long', 0).length, 5)
  assert.equal(textOf(linesOf(result, 'long')), 'B'.repeat(144)); assert.deepEqual(block, before)
})

test('a multi-range preceding row follows the fixed SDK tail-widow exception without duplicating fragments', () => {
  const block = paragraph('tail', 'B'.repeat(96), { widowControl: true }), { result } = withObstacle(block)
  assert.equal(rowsOf(result, 'tail', 0).length, 5); assert.equal(rowsOf(result, 'tail', 1).length, 1)
  assert.equal(linesOf(result, 'tail').filter(line => line.page === 0).length, 10)
  assert.equal(textOf(linesOf(result, 'tail')), block.runs[0].text)
  assert.equal(linesOf(result, 'tail').at(-1).end, block.runs[0].text.length)
})

test('multi-band to single-band transitions retain two final rows without moving all three single-band rows', () => {
  const block = paragraph('tail', 'B'.repeat(100), { widowControl: true }), { result } = withObstacle(block, 60)
  assert.equal(rowsOf(result, 'tail', 0).length, 4); assert.equal(rowsOf(result, 'tail', 1).length, 2)
  assert.equal(textOf(linesOf(result, 'tail')), 'B'.repeat(100))
})

test('a wrapped opening counts both ranges as one row and relocates the two-row opening together', () => {
  const block = float(paragraph('opening', 'B'.repeat(20), { widowControl: true }), 'own',
    { width: 60, height: 60, wrapSide: 'both', positionH: { relativeFrom: 1, posOffset: 80 } })
  const value = model([paragraph('prefix', 'A', { lineHeight: 80 }), block]), before = structuredClone(value), result = layoutDocument(value, measurer)
  assert.ok(linesOf(result, 'opening').every(line => line.page === 1)); assert.equal(rowsOf(result, 'opening', 1).length, 2)
  assert.equal(result.images.filter(image => image.blockId === 'own').length, 1)
  assert.equal(result.images.find(image => image.blockId === 'own').page, 1); assert.deepEqual(value, before)
})

test('successor-owned wrapping contributes its real keepLines or widow opening before the predecessor commits', () => {
  for (const rule of ['keepLines', 'widowControl']) {
    const next = float(paragraph('next', 'B'.repeat(20), { [rule]: true }), 'own')
    const value = model([paragraph('prefix', 'A', { lineHeight: 60 }), paragraph('heading', 'H', { keepNext: true }), next])
    const before = structuredClone(value), result = layoutDocument(value, measurer)
    assert.equal(linesOf(result, 'heading')[0].page, 1)
    assert.deepEqual(address(linesOf(result, 'heading')[0]), address(linesOf(result, 'next')[0]))
    assert.equal(textOf(linesOf(result, 'next')), 'B'.repeat(20)); assert.equal(result.images.filter(image => image.blockId === 'own').length, 1)
    assert.deepEqual(value, before)
  }
})

test('a successor top-bottom float reserves vertical clearance through the common anchor geometry', () => {
  const next = float(paragraph('next', 'B'), 'own', { width: 220, height: 40, wrappingStyle: 'wrapTopAndBottom' })
  const value = model([paragraph('prefix', 'A', { lineHeight: 60 }), paragraph('heading', 'H', { keepNext: true }), next])
  const result = layoutDocument(value, measurer), heading = linesOf(result, 'heading')[0], following = linesOf(result, 'next')[0]
  assert.equal(heading.page, 1); assert.deepEqual(address(heading), address(following))
  assert.ok(following.y >= result.images.find(image => image.blockId === 'own').y + 40)
})

test('a middle keep-chain member carries its float into later member measurement', () => {
  const middle = float(paragraph('middle', 'M', { keepNext: true }), 'middle-float', { height: 100 })
  const value = model([paragraph('prefix', 'A', { lineHeight: 40 }), paragraph('first', 'F', { keepNext: true }),
    middle, paragraph('last', 'B'.repeat(20), { keepLines: true })]), before = structuredClone(value)
  const result = layoutDocument(value, measurer)
  for (const id of ['first', 'middle', 'last']) assert.ok(linesOf(result, id).every(line => line.page === 1))
  assert.equal(result.images.filter(image => image.blockId === 'middle-float').length, 1)
  assert.equal(textOf(linesOf(result, 'last')), 'B'.repeat(20)); assert.deepEqual(value, before)
})

test('a chain made oversized only by an earlier-page obstacle is remeasured in the next frame', () => {
  const value = model([paragraph('first', 'F', { keepNext: true }), paragraph('last', 'B'.repeat(40), { keepLines: true })])
  const flow = new DocumentSectionFlow(value), result = empty(flow); flow.consume(20)
  flow.addImageObstacle({ x: flow.column.x, y: flow.cursor, width: 190, height: 400, wrappingStyle: 'wrapSquare', wrapSide: 'right' })
  appendDocumentBlocks(value.blocks, flow, result, measurer)
  assert.ok(result.lines.every(line => line.page === 1)); assert.equal(textOf(linesOf(result, 'last')), 'B'.repeat(40))
})

test('the last fragment of a long predecessor reserves its successor float at the candidate ending coordinate', () => {
  const previous = paragraph('long', Array.from({ length: 9 }, () => 'X').join('\u2028'), { keepNext: true })
  const next = float(paragraph('next', 'B'), 'own', { width: 220, height: 40, wrappingStyle: 'wrapTopAndBottom' })
  const value = model([previous, next]), before = structuredClone(value), result = layoutDocument(value, measurer)
  const last = linesOf(result, 'long').at(-1), following = linesOf(result, 'next')[0]
  assert.equal(last.page, 2); assert.deepEqual(address(last), address(following))
  assert.equal(linesOf(result, 'long').length, 9); assert.equal(textOf(linesOf(result, 'next')), 'B')
  assert.equal(result.images.filter(image => image.blockId === 'own').length, 1); assert.deepEqual(value, before)
})

test('pageBreakBefore remains a keep-chain boundary even when the successor owns a float', () => {
  const next = float(paragraph('next', 'B'.repeat(20), { keepLines: true, pageBreakBefore: true }), 'own')
  const value = model([paragraph('heading', 'H', { keepNext: true }), next]), result = layoutDocument(value, measurer)
  assert.equal(linesOf(result, 'heading')[0].page, 0); assert.equal(linesOf(result, 'next')[0].page, 1)
  assert.equal(result.images.filter(image => image.blockId === 'own').length, 1)
})

test('a long predecessor remeasures its floated successor after narrow and wide column transitions', () => {
  for (const widths of [[200, 80], [80, 200]]) {
    const previous = paragraph('long', Array.from({ length: 9 }, () => 'X').join('\u2028'), { keepNext: true })
    const next = float(paragraph('next', 'B'), 'own', { width: 60, height: 40, wrappingStyle: 'wrapTopAndBottom' })
    const value = model([previous, next]); value.page.width = 340
    value.sectionSetup = { columnProperties: [{ width: widths[0], paddingEnd: 20 }, { width: widths[1], paddingEnd: 0 }] }
    const flow = new DocumentSectionFlow(value), result = empty(flow)
    appendDocumentBlocks(value.blocks, flow, result, measurer, { balanceColumns: false })
    const last = linesOf(result, 'long').at(-1), following = linesOf(result, 'next')[0]
    assert.deepEqual(address(last), [1, 0]); assert.deepEqual(address(last), address(following))
    assert.equal(linesOf(result, 'long').length, 9); assert.equal(textOf(linesOf(result, 'next')), 'B')
    assert.equal(result.images.filter(image => image.blockId === 'own').length, 1)
  }
})

test('paragraph flow probing does not publish anchors, alter the cursor, or consume UTF16 source', () => {
  const block = float(paragraph('probe', '中😀ABCD'.repeat(20)), 'own',
    { width: 60, height: 80, wrapSide: 'both', positionH: { relativeFrom: 1, posOffset: 80 } })
  const value = model([block]), before = structuredClone(value), flow = new DocumentSectionFlow(value), cursor = flow.cursor
  const placement = documentParagraphFloatingPlacement(block, flow.page, flow.column, flow.location, flow.cursor, flow.fullPageContentHeight)
  const obstacles = documentParagraphFloatingObstacles(placement)
  const actual = completeDocumentLayout(measureDocumentParagraphFlowSteps({ block, flow, measurer,
    geometry: paragraphGeometry(block, undefined, flow.column.width, measurer), openingHeight: 0, spaceBefore: 0,
    maximumHeight: 40, overflowRows: 2, measureRow: measureDocumentImageTextRowSteps,
    wrapBands: (y, height, start, end) => flow.imageWrapBandsAt(y, height, start, end, obstacles) }))
  assert.equal(flow.cursor, cursor); assert.equal(flow.hasWrapObstacles, false); assert.equal(flow.pages.length, 1)
  assert.equal(actual.rows[0].startOffset, 0); assert.ok(actual.rows.length <= 4); assert.equal(actual.complete, false)
  for (let index = 1; index < actual.rows.length; index++) assert.equal(actual.rows[index].startOffset, actual.rows[index - 1].nextOffset)
  assert.ok(actual.rows.at(-1).nextOffset < runText(block.runs).length); assert.deepEqual(value, before)
})
