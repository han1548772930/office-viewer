// Deferred source-row continuation and unequal-column table contracts. No execution.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable, tableForBlock, runText } from '../src/features/document/model/document-model.ts'
import { DocumentSectionFlow } from '../src/features/document/layout/document-section-flow.ts'
import { appendDocumentBlocks } from '../src/features/document/layout/document-block-layout.ts'
import { layoutDocument, caretRect, hitTestDocument } from '../src/features/document/layout/document-layout.ts'
import { documentTableFragmentRows, hitTestDocumentTable } from '../src/features/document/layout/document-table-interaction.ts'
import { columnBalanceReplay } from '../src/features/document/layout/document-column-balance-coverage.ts'
import { documentTableReflowRows, documentTableSourceContinuation } from '../src/features/document/layout/document-table-reflow.ts'
import { measureDocumentTable } from '../src/features/document/layout/document-table-measurement.ts'

const measurer = { measure: text => [...text].length * 8 }
function paragraph(id, text = '') {
  const p = { ...createParagraph(text, { fontSize: 12 }), id }
  Object.assign(p.style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 20, spacingRule: 'exact', wordWrap: true, widowControl: false })
  return p
}
function tableBlock(count = 10, id = 'table') {
  const table = createTable(count, 1)
  table.style = { layout: 'fixed', cellMargin: { top: 4, right: 4, bottom: 4, left: 4 } }
  table.rows.forEach((row, index) => {
    row.id = `${id}-row-${index}`; row.allowSplit = false
    row.cells[0].id = `${id}-cell-${index}`; row.cells[0].blocks = [paragraph(`${id}-p-${index}`, 'ABCDEFGHIJKL')]
  })
  return { ...paragraph(id), type: 'table', runs: [], metadata: { table } }
}
function fixture(block = tableBlock(), widths = [80, 200], continuous = false) {
  const model = createBlankDocument(); model.id = 'table-column-reflow'
  model.page = { width: 360, height: 160, marginTop: 30, marginBottom: 30, marginLeft: 30, marginRight: 30 }
  model.sectionSetup = { columnProperties: [{ width: widths[0], paddingEnd: 20 }, { width: widths[1], paddingEnd: 0 }] }
  model.blocks = [block]
  if (continuous) model.blocks.push({ ...paragraph('next'), type: 'sectionBreak', runs: [], sectionBreak: { type: 'continuous', setup: { columnCount: 1, columnGap: 0 } } }, paragraph('after', 'After'))
  return model
}
function run(model, balance = true, flowOptions = {}, options = {}) {
  const flow = new DocumentSectionFlow(model, flowOptions), result = { width: 0, height: 0, pages: flow.pages, pageContent: [],
    lines: [], cells: [], images: [], dividers: [], columnSeparators: [], pageHeaderFooters: [], headings: [] }
  appendDocumentBlocks(model.blocks, flow, result, measurer, { ...options, balanceColumns: balance })
  return result
}
const text = (result, id) => result.lines.filter(line => line.target.cellBlockId === id && !line.repeatedHeader).flatMap(line => line.glyphs).map(glyph => glyph.text).join('')
function assertSource(result, block) {
  for (const row of tableForBlock(block).rows) for (const cell of row.cells) for (const p of cell.blocks.filter(block => block.type === 'paragraph')) {
    assert.equal(text(result, p.id), runText(p.runs))
  }
}

test.each([[80, 200], [200, 80]])('complete source rows remeasure in both directions through %s and %s columns', (first, second) => {
  const block = tableBlock(), model = fixture(block, [first, second]), before = structuredClone(model), result = run(model)
  assert.ok(result.tableFragments.some(fragment => fragment.column === 0 && fragment.width === first))
  assert.ok(result.tableFragments.some(fragment => fragment.column === 1 && fragment.width === second))
  for (const fragment of result.tableFragments) {
    const column = result.pages[fragment.page].sections.find(section => section.fragment === fragment.sectionFragment).columns[fragment.column]
    assert.equal(fragment.width, column.width)
    for (const row of documentTableFragmentRows(fragment)) {
      const lines = result.lines.filter(line => line.page === fragment.page && line.column === fragment.column && line.target.cellBlockId === `table-p-${row.row}`)
      assert.equal(lines.length, column.width === 80 ? 2 : 1)
    }
  }
  assertSource(result, block); assert.deepEqual(model, before)
})

test('explicit table grid widths retain their authored size across unequal flow columns', () => {
  const block = tableBlock(), table = tableForBlock(block); table.columnWidths = [120]
  const result = run(fixture(block))
  assert.ok(result.tableFragments.some(fragment => fragment.column === 1))
  assert.ok(result.tableFragments.every(fragment => fragment.width === 120 && fragment.columnWidths[0] === 120))
  assertSource(result, block)
})

test.each([['exact', 28], ['atLeast', 60]])('remeasured rows retain their authored %s height %s', (heightRule, height) => {
  const block = tableBlock(), table = tableForBlock(block)
  table.rows[2].heightRule = heightRule; table.rows[2].height = height
  const model = fixture(block), before = structuredClone(model), result = run(model), cell = result.cells.find(cell => cell.cellId === 'table-cell-2')
  const metric = result.tableFragments.flatMap(fragment => fragment.rows).find(row => row.row === 2)
  assert.equal(cell.column, 1); assert.equal(cell.width, 200); assert.equal(cell.height, height + (metric.resizeInset ?? 0))
  assertSource(result, block); assert.deepEqual(model, before)
})

test('repeated headers use each current grid and never publish a fragment without progressing body content', () => {
  const block = tableBlock(), table = tableForBlock(block); table.headerRowCount = 1; table.rows[0].cells[0].blocks[0].runs[0].text = 'H'
  const result = run(fixture(block)), repeated = result.tableFragments.filter(fragment => fragment.repeatedHeader)
  assert.ok(repeated.some(fragment => fragment.width === 200)); assert.ok(repeated.some(fragment => fragment.width === 80))
  for (const header of repeated) assert.ok(result.tableFragments.some(fragment => !fragment.repeatedHeader && fragment.page === header.page
    && fragment.column === header.column && fragment.y >= header.y + header.height - 1e-6))
  assertSource(result, block)
})

test('an unstarted nested table and its cell targets use the remeasured outer-row width', () => {
  const block = tableBlock(4), table = tableForBlock(block), nested = tableBlock(1, 'inner')
  table.rows[2].cells[0].blocks = [nested]
  const model = fixture(block), before = structuredClone(model), result = run(model), fragment = result.tableFragments.find(fragment => fragment.tableId === 'inner')
  assert.equal(fragment.column, 1); assert.equal(fragment.width, 192)
  assert.equal(result.cells.find(cell => cell.tableId === 'inner').depth, 1)
  assert.equal(text(result, 'inner-p-0'), 'ABCDEFGHIJKL')
  const line = result.lines.find(line => line.target.cellBlockId === 'inner-p-0'), hit = hitTestDocumentTable(result, line.x + 1, line.y + 1)
  assert.equal(hit.fragment.tableId, 'inner'); assert.deepEqual(model, before)
})

test('a split row remeasures every unplaced source suffix at the current column width', () => {
  const block = tableBlock(2), table = tableForBlock(block); table.rows[0].allowSplit = true; table.rows[0].cells[0].blocks[0].runs[0].text = 'A'.repeat(60)
  const result = run(fixture(block)), tail = result.cells.find(cell => cell.cellId === 'table-cell-1')
  assert.equal(tail.column, 1); assert.equal(tail.width, 200)
  assert.ok(result.tableFragments.filter(fragment => fragment.column === 1).every(fragment => fragment.width === 200))
  assert.ok(result.tableFragments.some(fragment => fragment.column === 1 && fragment.width === 200))
  assertSource(result, block)
})

test('crossing merged owners remeasure without losing their compact stored cells or identities', () => {
  const block = tableBlock(3), table = tableForBlock(block), owner = table.rows[0].cells[0]
  owner.rowSpan = 2; owner.blocks[0].runs[0].text = 'A'.repeat(60); table.rows[0].allowSplit = true; table.rows[1].allowSplit = true; table.rows[1].cells = []
  assert.deepEqual(documentTableReflowRows(block), [0, 2, 3])
  const model = fixture(block), before = structuredClone(model), result = run(model), tail = result.cells.find(cell => cell.cellId === 'table-cell-2')
  assert.equal(tail.column, 1); assert.equal(tail.width, 200); assertSource(result, block)
  assert.ok(result.cells.filter(cell => cell.cellId === owner.id).every(cell => cell.row === 0 && cell.rowSpan === 2))
  assert.deepEqual(model, before)
})

test('a source-row continuation skips earlier author spacing and retains original cell addresses', () => {
  const block = tableBlock(4), table = tableForBlock(block); block.style.spaceBefore = 30; table.style.offsetY = 12
  const model = fixture(block), result = run(model, false, {}, { tableContinuation: { row: 2, rowId: table.rows[2].id } })
  assert.equal(result.tableFragments[0].y, result.pages[0].content.y)
  assert.equal(result.lines.some(line => line.target.row < 2), false)
  assert.equal(text(result, 'table-p-2'), 'ABCDEFGHIJKL'); assert.equal(text(result, 'table-p-3'), 'ABCDEFGHIJKL')
  assert.equal(result.cells[0].target.blockId, 'table'); assert.equal(result.cells[0].row, 2)
})

test.each([{ row: 2, rowId: 'stale' }, { row: -1, rowId: 'table-row-0' }, { row: 99, rowId: 'missing' }])('stale or invalid source cursor %j fails without changing the source model', continuation => {
  const model = fixture(), before = structuredClone(model)
  assert.throws(() => run(model, false, {}, { tableContinuation: continuation }), RangeError)
  assert.deepEqual(model, before)
})

test('a table begun on earlier physical pages can balance its final complete-row source suffix', () => {
  // Five rows fill the first pair of columns. Two more fit in the narrow column and can be split between both columns.
  const block = tableBlock(7), model = fixture(block, [80, 200], true), before = run(model, false), result = run(model), lastPage = before.tableFragments.filter(table => table.tableId === block.id).at(-1).page
  assert.ok(lastPage > 0); assert.ok(result.pages[lastPage].sections[0].usedHeight < before.pages[lastPage].sections[0].usedHeight)
  assert.deepEqual(result.lines.filter(line => line.page < lastPage), before.lines.filter(line => line.page < lastPage))
  assert.deepEqual(result.cells.filter(cell => cell.page < lastPage), before.cells.filter(cell => cell.page < lastPage))
  assert.deepEqual(result.tableFragments.filter(table => table.page < lastPage), before.tableFragments.filter(table => table.page < lastPage))
  const section = result.pages[lastPage].sections[0]
  assert.equal(result.pages[lastPage].sections[1].y, section.y + section.usedHeight)
  assertSource(result, block)
})

test('an already split final source row supplies exact source cursors for final-page balancing', () => {
  const block = tableBlock(1), table = tableForBlock(block); table.rows[0].allowSplit = true; table.rows[0].cells[0].blocks[0].runs[0].text = 'A'.repeat(180)
  const model = fixture(block, [80, 200], true), before = run(model, false), result = run(model)
  assertSource(result, block); assert.ok(result.tableFragments.every(fragment => fragment.width === (fragment.column === 0 ? 80 : 200)))
  const last = before.pages[before.tableFragments.filter(table => table.tableId === block.id).at(-1).page], section = last.sections[0]
  const replay = columnBalanceReplay(before, [block], item => item.page === last.index && item.sectionFragment === section.fragment && item.sectionId === section.sectionId)
  assert.ok(replay?.tableContinuation?.content)
  assert.ok(replay.tableContinuation.content.paragraphs.has('table-p-0'))
})

test('a retained reference-page floor remains effective after complete rows remeasure', () => {
  const block = tableBlock(), table = tableForBlock(block), runId = table.rows[2].cells[0].blocks[0].runs[0].id
  const model = fixture(block), result = run(model, false, { referencePageFloors: new Map([[runId, 1]]) }, { textDisplay: {
    references: new Map([[runId, { noteKind: 'footnote', noteId: 'n', label: '1' }]]) } })
  assert.ok(result.lines.filter(line => line.target.cellBlockId === 'table-p-2').every(line => line.page >= 1))
  assert.equal(text(result, 'table-p-3'), 'ABCDEFGHIJKL')
})

test('reflowed cell text keeps source UTF-16 caret and hit addresses without a parallel model', () => {
  const block = tableBlock(), p = tableForBlock(block).rows[2].cells[0].blocks[0]; p.runs[0].text = '中😀文ABC'
  const model = fixture(block), before = structuredClone(model), result = layoutDocument(model, measurer)
  for (const line of result.lines.filter(line => line.target.cellBlockId === p.id)) for (const glyph of line.glyphs) {
    const point = { ...line.target, offset: glyph.offset, pageAffinity: line.page }, caret = caretRect(result, point)
    assert.ok(caret); assert.equal(hitTestDocument(result, caret.x + 0.1, caret.y + caret.height / 2).cellBlockId, p.id)
    assert.ok(![2].includes(glyph.offset))
  }
  assert.equal(text(result, p.id), '中😀文ABC'); assert.deepEqual(model, before)
})

test('a partially consumed row rewraps each cell from its own original Unicode offset', () => {
  const block = tableBlock(1), table = tableForBlock(block)
  table.rows[0].allowSplit = true
  const p = table.rows[0].cells[0].blocks[0]; p.runs[0].text = '中😀文ABCD'.repeat(15)
  const before = structuredClone(block), old = measureDocumentTable(block, 80, new Map(), measurer)
  const offset = old.lines[4].y + old.lines[4].height
  const cursor = documentTableSourceContinuation(block, old, offset)
  const first = old.lines.find(line => line.y + line.height > offset + 1e-6)
  assert.equal(cursor.content.paragraphs.get(p.id).offset, first.start)
  const next = measureDocumentTable(block, 200, new Map(), measurer, 0, 100, undefined, undefined, cursor)
  const source = next.lines.flatMap(line => line.glyphs).map(glyph => glyph.text).join('')
  assert.equal(source, p.runs[0].text.slice(first.start))
  assert.ok(next.lines.length < old.lines.filter(line => line.y >= offset - 1e-6).length)
  assert.ok(next.cells[0].continuedBefore)
  assert.deepEqual(block, before)
})

test('source continuation skips completed sibling paragraphs and retains later paragraph spacing', () => {
  const block = tableBlock(1), table = tableForBlock(block), cell = table.rows[0].cells[0]
  table.rows[0].allowSplit = true
  cell.blocks = [paragraph('completed', 'A'), paragraph('remaining', 'B'.repeat(40))]
  cell.blocks[1].style.spaceBefore = 9
  const old = measureDocumentTable(block, 80, new Map(), measurer), cut = old.lines[0].y + old.lines[0].height
  const cursor = documentTableSourceContinuation(block, old, cut)
  assert.ok(cursor.content.complete.has('completed'))
  const next = measureDocumentTable(block, 200, new Map(), measurer, 0, 100, undefined, undefined, cursor)
  assert.equal(next.lines.some(line => line.target.cellBlockId === 'completed'), false)
  assert.equal(next.lines.filter(line => line.target.cellBlockId === 'remaining').flatMap(line => line.glyphs).map(glyph => glyph.text).join(''), 'B'.repeat(40))
  assert.equal(next.lines[0].y, 9)
})

test.each([[80, 200], [200, 80]])('split merged-cell suffixes follow current %s/%s geometry and preserve source text', (first, second) => {
  const block = tableBlock(3), table = tableForBlock(block), owner = table.rows[0].cells[0]
  owner.rowSpan = 2; owner.blocks[0].runs[0].text = 'Merge 中😀 '.repeat(25)
  table.rows[0].allowSplit = true; table.rows[1].allowSplit = true; table.rows[1].cells = []
  const before = structuredClone(block), result = run(fixture(block, [first, second]))
  assert.ok(result.tableFragments.filter(fragment => fragment.depth === 0).every(fragment => fragment.width === (fragment.column === 0 ? first : second)))
  assertSource(result, block); assert.deepEqual(block, before)
  assert.ok(result.cells.filter(cell => cell.cellId === owner.id).every(cell => cell.row === 0 && cell.rowSpan === 2))
})
