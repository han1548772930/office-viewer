import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable, runText, tableForBlock } from '../src/features/document/model/document-model.ts'
import { layoutDocument, caretRect, hitTestDocument } from '../src/features/document/layout/document-layout.ts'
import { measureDocumentTable, insertDocumentTablePageGap } from '../src/features/document/layout/document-table-measurement.ts'
import { documentTableAxisSelection, documentTableFloatingAnchor, documentTableFloatingPopupAnchor, documentTableFloatingPosition, documentTableFragmentOwnsLastRow, documentTableFragmentRows, documentTableHeaderCanReorder,
  documentTableHeaderContextSelection, documentTableHeaderDragStarted, documentTableHeaderHit, documentTableSelectionAtHit, hitTestDocumentTable } from '../src/features/document/layout/document-table-interaction.ts'
import { documentTableAnchorOffsets } from '../src/features/document/layout/document-floating-table.ts'

// DOC-06 layout drafts. No execution, device evidence or performance claim accompanies this file.
const measurer = { measure: text => Array.from(text).length * 8 }
const copy = value => structuredClone(value)
const paragraph = (id, text) => {
  const block = { ...createParagraph(text, { fontSize: 12 }), id }
  Object.assign(block.style, { spaceBefore: 0, spaceAfter: 0, lineHeight: 20, spacingRule: 'exact', wordWrap: true })
  return block
}
function tableBlock(id, rows, columns) {
  const table = createTable(rows, columns)
  table.style = { layout: 'fixed', cellMargin: { top: 4, right: 4, bottom: 4, left: 4 } }
  table.columnWidths = Array.from({ length: columns }, () => 100)
  table.rows.forEach((row, r) => {
    row.id = `${id}-row-${r}`
    row.cells.forEach((cell, c) => { cell.id = `${id}-cell-${r}-${c}`; cell.blocks = [paragraph(`${id}-p-${r}-${c}`, `Row${r}Col${c}`)] })
  })
  return { ...paragraph(id, ''), type: 'table', runs: [], metadata: { table } }
}
function documentWith(blocks, page = {}) {
  return { ...createBlankDocument(), id: 'table-layout', blocks,
    page: { width: 300, height: 160, marginLeft: 20, marginRight: 20, marginTop: 20, marginBottom: 20, ...page } }
}
const rendered = lines => lines.flatMap(line => line.glyphs.map(glyph => glyph.text)).join('')

test('table floating placement uses a clipped selection, physical affinity and measured popup size', () => {
  const fragment = { tableId: 'table', page: 1, x: 20, y: 50, width: 120, height: 90, columnWidths: [60, 60],
    rows: [{ row: 0, id: 'r0', y: 50, height: 30 }, { row: 1, id: 'r1', y: 80, height: 30 }, { row: 2, id: 'r2', y: 110, height: 30 }] }
  const viewport = { x: 40, y: 65, width: 80, height: 100 }
  const view = { tableId: 'table', pageAffinity: 1, kind: 'range', range: { startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 } }
  const anchor = documentTableFloatingAnchor([fragment], view, viewport)
  assert.deepEqual(anchor, { x: 80, y: 80, width: 40, height: 30 })
  assert.deepEqual(documentTableFloatingPopupAnchor(anchor), { x: 80, y: 52, width: 40, height: 46 })
  assert.deepEqual(documentTableFloatingAnchor([fragment], { ...view, kind: 'column' }, viewport), { x: 80, y: 50, width: 40, height: 0 })
  assert.equal(documentTableFloatingAnchor([fragment], { ...view, pageAffinity: 2 }, viewport), undefined)
  assert.equal(documentTableFloatingAnchor([fragment], view, { ...viewport, x: 141 }), undefined)
  assert.equal(documentTableFloatingAnchor([fragment], undefined, viewport), undefined)
  assert.deepEqual(documentTableFloatingPosition(anchor, { width: 72, height: 40 }, { width: 180, height: 150 }), { left: 64, top: 12 })
  assert.deepEqual(documentTableFloatingPosition({ ...anchor, x: 170, y: 40 }, { width: 72, height: 40 }, { width: 180, height: 100 }), { left: 100, top: 8 })
})

test('table header hit testing keeps the logical row and physical fragment when the pointer stays outside the cell area', () => {
  const block = tableBlock('table', 12, 2), table = tableForBlock(block)
  table.rows.forEach(row => { row.height = 32; row.heightRule = 'exact'; row.allowSplit = false })
  table.headerRowCount = 1
  const layout = layoutDocument(documentWith([block]), measurer)
  const fragments = layout.tableFragments.filter(fragment => fragment.tableId === 'table')
  const terminal = fragments.find(fragment => !fragment.continuedAfter && !fragment.repeatedHeader && fragment.rows.some(row => row.row === 11))
  assert.ok(terminal && terminal.page > 0)
  const row = documentTableFragmentRows(terminal).find(item => item.row === 11)
  const gutter = documentTableHeaderHit(fragments, 'row', terminal.x - 12, (row.visibleTop + row.visibleBottom) / 2)
  assert.equal(gutter.fragment, terminal); assert.equal(gutter.index, 11)
  const column = documentTableHeaderHit(fragments, 'column', terminal.x + terminal.columnWidths[0] + 1, terminal.y - 5)
  assert.equal(column.index, 1)
  assert.equal(documentTableFragmentOwnsLastRow(terminal, row, 12), true)
  assert.equal(documentTableFragmentOwnsLastRow({ ...terminal, continuedAfter: true }, row, 12), false)
  assert.equal(documentTableFragmentOwnsLastRow({ ...terminal, repeatedHeader: true }, row, 12), false)
  assert.equal(documentTableFragmentOwnsLastRow(terminal, { ...row, ownsBottom: false }, 12), false)
  const first = fragments.find(fragment => fragment.page === 0 && !fragment.repeatedHeader)
  assert.ok(documentTableFragmentRows(first).every(item => !documentTableFragmentOwnsLastRow(first, item, 12)))
})

test('only an already selected single header can start reordering at four document units', () => {
  const block = tableBlock('table', 3, 3), doc = documentWith([block])
  const initial = { anchor: { blockId: 'table', offset: 0 }, focus: { blockId: 'table', offset: 0 } }
  const row = documentTableAxisSelection(doc, 'table', 'row', 0, 0, initial)
  assert.equal(documentTableHeaderCanReorder(row.tableSelection, 'table', 'row', 0), true)
  assert.equal(documentTableHeaderCanReorder(row.tableSelection, 'other', 'row', 0), false)
  assert.equal(documentTableHeaderCanReorder(row.tableSelection, 'table', 'column', 0), false)
  const extended = documentTableAxisSelection(doc, 'table', 'row', 2, 1, row, true)
  assert.deepEqual(extended.tableSelection.range, { startRow: 0, endRow: 2, startColumn: 0, endColumn: 2 })
  assert.equal(extended.tableSelection.pageAffinity, 1)
  assert.equal(documentTableHeaderCanReorder(extended.tableSelection, 'table', 'row', 0), false)
  const column = documentTableAxisSelection(doc, 'table', 'column', 1, 0, initial)
  assert.equal(documentTableHeaderCanReorder(column.tableSelection, 'table', 'column', 1), true)
  assert.equal(documentTableHeaderDragStarted({ x: 3, y: 4 }, { x: 3, y: 7.99 }), false)
  assert.equal(documentTableHeaderDragStarted({ x: 3, y: 4 }, { x: 3, y: 8 }), true)
})

test('right-clicking a selected table header preserves its range and replacing it uses the clicked fragment', () => {
  const doc = documentWith([tableBlock('table', 4, 3), tableBlock('other', 4, 3)])
  const point = { blockId: 'table', offset: 0 }, initial = { anchor: point, focus: point }
  const first = documentTableAxisSelection(doc, 'table', 'row', 0, 0, initial)
  const rows = documentTableAxisSelection(doc, 'table', 'row', 1, 0, first, true)
  assert.equal(documentTableHeaderContextSelection(doc, 'table', 'row', 1, 1, rows), rows)
  const next = documentTableHeaderContextSelection(doc, 'table', 'row', 2, 1, rows)
  assert.deepEqual(next.tableSelection, { tableId: 'table', kind: 'row', pageAffinity: 1,
    range: { startRow: 2, endRow: 2, startColumn: 0, endColumn: 2 } })
  const column = documentTableHeaderContextSelection(doc, 'other', 'column', 1, 2, rows)
  assert.deepEqual(column.tableSelection, { tableId: 'other', kind: 'column', pageAffinity: 2,
    range: { startRow: 0, endRow: 3, startColumn: 1, endColumn: 1 } })
  const all = documentTableAxisSelection(doc, 'table', 'table', undefined, 0, initial)
  assert.equal(documentTableHeaderContextSelection(doc, 'table', 'column', 2, 2, all), all)
})

test('fixed column widths, table alignment and cell margins affect one shared layout geometry', () => {
  const block = tableBlock('table', 1, 2), table = tableForBlock(block)
  table.columnWidths = [70, 130]; table.style.width = 200; table.style.align = 'right'
  const model = documentWith([block]), original = copy(model), layout = layoutDocument(model, measurer)
  const first = layout.tableFragments.find(fragment => fragment.tableId === 'table')
  assert.deepEqual(first.columnWidths, [70, 130])
  assert.equal(first.width, 200)
  assert.equal(first.x + first.width, layout.pages[0].content.x + layout.pages[0].content.width)
  assert.equal(layout.cells[0].width, 70)
  assert.equal(layout.lines[0].x, first.x + 4)
  assert.deepEqual(model, original)
})

test('floating tables use physical anchors and wrap subsequent text outside their margins', () => {
  const block = tableBlock('table', 1, 1), table = tableForBlock(block)
  table.style.positioning = { horizontal: { anchor: 'margin', align: 'right' }, vertical: { anchor: 'page', offset: 20 },
    distances: { top: 0, right: 0, bottom: 0, left: 12 }, allowOverlap: false }
  const text = paragraph('after', 'Wrapped text')
  const document = documentWith([block, text]), original = copy(document), layout = layoutDocument(document, measurer)
  const first = layout.tableFragments.find(fragment => fragment.tableId === 'table')
  const page = layout.pages[0], line = layout.lines.find(line => line.target.blockId === 'after')
  assert.equal(first.x + first.width, page.content.x + page.content.width)
  assert.equal(first.y, page.y + 20)
  assert.equal(line.y, first.y)
  assert.ok(line.x + line.width <= first.x - 12)
  const cell = hitTestDocumentTable(layout, first.x + 5, first.y + 5)
  assert.equal(cell.fragment.tableId, 'table')
  assert.deepEqual(document, original)
})

test('floating table anchor offsets preserve the opening position and text anchors follow earlier edits', () => {
  const block = tableBlock('table', 1, 1), table = tableForBlock(block)
  const before = paragraph('before', 'Prefix')
  const document = documentWith([before, block], { height: 400 })
  table.style.positioning = { horizontal: { anchor: 'page', align: 'right' }, vertical: { anchor: 'page', offset: 180 },
    distances: { top: 0, right: 0, bottom: 0, left: 0 }, allowOverlap: true }
  const pageAnchored = layoutDocument(document, measurer)
  const offsets = documentTableAnchorOffsets(pageAnchored, block.id)
  assert.deepEqual(offsets.page, { x: 200, y: 180 })
  assert.deepEqual(offsets.margin, { x: 180, y: 160 })
  assert.deepEqual(offsets.text, { x: 180, y: 140 })

  table.style.positioning.vertical = { anchor: 'text', offset: offsets.text.y }
  const textAnchored = layoutDocument(document, measurer)
  assert.equal(textAnchored.tableFragments[0].y, pageAnchored.tableFragments[0].y)
  before.runs[0].text = 'Prefix before the table '.repeat(5)
  const edited = layoutDocument(document, measurer)
  const newLines = edited.lines.filter(line => line.target.blockId === before.id).length
  assert.ok(newLines > 1)
  assert.equal(edited.tableFragments[0].page, 0)
  assert.equal(edited.tableFragments[0].y, textAnchored.tableFragments[0].y + (newLines - 1) * 20)
  table.style.positioning.vertical = { anchor: 'page', offset: offsets.page.y }
  assert.equal(layoutDocument(document, measurer).tableFragments[0].y, pageAnchored.tableFragments[0].y)
})

test('nonoverlapping tables advance past the first table while continuing rows keep their anchors', () => {
  const first = tableBlock('first', 1, 1), later = tableBlock('later', 8, 1)
  const positioning = { horizontal: { anchor: 'page', offset: 35 }, vertical: { anchor: 'margin', align: 'top' },
    distances: { top: 1, right: 3, bottom: 2, left: 4 }, allowOverlap: false }
  tableForBlock(first).style.positioning = positioning
  const table = tableForBlock(later); table.style.positioning = copy(positioning); table.headerRowCount = 1
  table.rows.forEach(row => { row.height = 28; row.heightRule = 'exact'; row.allowSplit = false })
  const layout = layoutDocument(documentWith([first, later]), measurer)
  const initial = layout.tableFragments.find(fragment => fragment.tableId === 'first')
  const fragments = layout.tableFragments.filter(fragment => fragment.tableId === 'later')
  assert.equal(fragments[0].page, initial.page)
  assert.ok(fragments[0].y >= initial.y + initial.height + 3)
  assert.ok(fragments.some(fragment => fragment.page > 0 && fragment.repeatedHeader))
  assert.ok(fragments.every(fragment => fragment.x === layout.pages[fragment.page].x + 35))
  assert.equal(rendered(layout.lines.filter(line => line.target.blockId === 'later' && !line.repeatedHeader)),
    table.rows.map(row => runText(row.cells[0].blocks[0].runs)).join(''))
})

test('cross-page floats reflow earlier text and allow later text beside unfinished table fragments', () => {
  const block = tableBlock('table', 12, 1), table = tableForBlock(block)
  table.style.positioning = { horizontal: { anchor: 'margin', align: 'right' }, vertical: { anchor: 'page', offset: 20 },
    distances: { top: 0, right: 0, bottom: 0, left: 10 }, allowOverlap: true }
  table.headerRowCount = 1
  table.rows.forEach(row => { row.height = 28; row.heightRule = 'exact'; row.allowSplit = false })
  const before = paragraph('before-float', 'Earlier prose stays in reading order')
  const after = paragraph('after-float', 'text alongside the rows '.repeat(9))
  const final = paragraph('new-section', 'Next section')
  const boundary = { ...paragraph('new-section-boundary', ''), type: 'sectionBreak', runs: [],
    sectionBreak: { type: 'nextPage', setup: { marginLeft: 55 } } }
  const model = documentWith([before, block, after, boundary, final]), original = copy(model)
  const layout = layoutDocument(model, measurer)
  const fragments = layout.tableFragments.filter(fragment => fragment.tableId === 'table')
  const previous = layout.lines.filter(line => line.target.blockId === before.id)
  const following = layout.lines.filter(line => line.target.blockId === after.id)
  assert.equal(previous[0].page, 0)
  assert.ok(previous.some(line => line.y < fragments[0].y + fragments[0].height
    && line.x + line.width <= fragments[0].x - 10))
  assert.equal(following[0].page, 0)
  assert.ok(following.some(line => line.page > 0 && fragments.some(fragment => fragment.page === line.page
    && line.y < fragment.y + fragment.height && line.x + line.width <= fragment.x - 10)))
  const lastTablePage = Math.max(...fragments.map(fragment => fragment.page))
  const finalLine = layout.lines.find(line => line.target.blockId === final.id)
  assert.ok(finalLine.page > lastTablePage)
  assert.equal(finalLine.x, layout.pages[finalLine.page].x + 55)
  assert.equal(rendered(previous), runText(before.runs))
  assert.equal(rendered(following), runText(after.runs))
  assert.equal(layout.diagnostics?.some(item => item.code === 'DOCUMENT_FLOATING_TABLE_WRAP_NOT_CONVERGED') ?? false, false)
  assert.deepEqual(model, original)
})

test('exact rows retain physical height and clip overflow while preserving all source text', () => {
  const block = tableBlock('table', 1, 1), table = tableForBlock(block), paragraph = table.rows[0].cells[0].blocks[0]
  paragraph.runs[0].text = 'LONG'.repeat(25)
  table.rows[0].height = 28; table.rows[0].heightRule = 'exact'
  const original = copy(block), measured = measureDocumentTable(block, 260, new Map(), measurer)
  assert.equal(measured.height, 28)
  assert.equal(measured.cells[0].height, 28)
  assert.ok(measured.lines.length > 1)
  assert.equal(rendered(measured.lines), runText(paragraph.runs))
  assert.equal(measured.lines.every(line => line.clip.y + line.clip.height <= 28), true)
  const layout = layoutDocument(documentWith([block]), measurer)
  assert.ok(layout.lines.length < measured.lines.length)
  assert.equal(layout.lines.every(line => line.clip.y + line.clip.height <= layout.cells[0].y + layout.cells[0].height), true)
  assert.deepEqual(block, original)
})

test('a spanning cell grows adjustable rows and keeps exact rows at their declared size', () => {
  const block = tableBlock('table', 3, 1), table = tableForBlock(block), owner = table.rows[0].cells[0]
  owner.rowSpan = 3; owner.blocks[0].runs[0].text = 'Many words '.repeat(10)
  table.rows[1].cells = []; table.rows[2].cells = []
  table.rows[0].height = 25; table.rows[0].heightRule = 'exact'
  table.rows[1].heightRule = 'auto'; table.rows[2].heightRule = 'atLeast'
  const measured = measureDocumentTable(block, 260, new Map(), measurer)
  assert.equal(measured.rowHeights[0], 25)
  assert.ok(measured.rowHeights[1] > 34); assert.ok(measured.rowHeights[2] > 34)
  assert.equal(measured.cells[0].height, measured.rowHeights.reduce((sum, height) => sum + height, 0))
})

test('nested tables retain their own text targets and take priority in table hit testing', () => {
  const outer = tableBlock('outer', 1, 1), inner = tableBlock('inner', 2, 2)
  tableForBlock(outer).columnWidths = [230]; tableForBlock(inner).columnWidths = [90, 90]
  tableForBlock(outer).rows[0].cells[0].blocks = [paragraph('outer-before', 'Before'), inner, paragraph('outer-after', 'After')]
  const model = documentWith([outer], { height: 300 }), original = copy(model), layout = layoutDocument(model, measurer)
  const nestedCell = layout.cells.find(cell => cell.tableId === 'inner' && cell.row === 0 && cell.columnIndex === 0)
  assert.equal(nestedCell.depth, 1)
  const hit = hitTestDocumentTable(layout, nestedCell.x + nestedCell.width / 2, nestedCell.y + nestedCell.height / 2)
  assert.equal(hit.fragment.tableId, 'inner')
  const selected = documentTableSelectionAtHit(model, hit, { anchor: { blockId: 'outer', row: 0, col: 0, cellBlockId: 'outer-before', offset: 0 }, focus: { blockId: 'outer', row: 0, col: 0, cellBlockId: 'outer-before', offset: 0 } })
  assert.equal(selected.tableSelection.tableId, 'inner')
  const line = layout.lines.find(line => line.target.cellBlockId === 'inner-p-0-0')
  assert.equal(line.target.blockId, 'inner')
  const caret = caretRect(layout, { ...line.target, offset: line.start })
  assert.equal(hitTestDocument(layout, caret.x + 1, caret.y + 1).cellBlockId, 'inner-p-0-0')
  assert.deepEqual(model, original)
})

test('repeated headers use the same model IDs on later pages and do not duplicate source content', () => {
  const block = tableBlock('table', 12, 2), table = tableForBlock(block)
  table.headerRowCount = 1
  table.rows.forEach(row => { row.height = 34; row.heightRule = 'exact'; row.allowSplit = false })
  const model = documentWith([block]), original = copy(model), layout = layoutDocument(model, measurer)
  assert.ok(layout.pages.length >= 3)
  const repeated = layout.tableFragments.filter(fragment => fragment.repeatedHeader)
  assert.ok(repeated.length >= 2)
  assert.equal(repeated.every(fragment => fragment.sourceStart === 0), true)
  assert.equal(layout.cells.filter(cell => cell.repeatedHeader).every(cell => cell.row === 0 && ['table-cell-0-0', 'table-cell-0-1'].includes(cell.cellId)), true)
  const originalText = table.rows.flatMap(row => row.cells).map(cell => runText(cell.blocks[0].runs)).join('')
  assert.equal(rendered(layout.lines.filter(line => !line.repeatedHeader)), originalText)
  const repeatedLine = layout.lines.find(line => line.repeatedHeader && line.page > 0)
  const point = { ...repeatedLine.target, offset: repeatedLine.start, pageAffinity: repeatedLine.page }
  const caret = caretRect(layout, point)
  assert.ok(caret.y >= layout.pages[repeatedLine.page].y)
  assert.deepEqual(model, original)
})

test('the measured repeated-header closure includes a rowSpan without rewriting imported header flags', () => {
  const block = tableBlock('table', 4, 2), table = tableForBlock(block), owner = table.rows[0].cells[0]
  owner.rowSpan = 2; table.rows[1].cells.splice(0, 1); table.headerRowCount = 1
  const original = copy(block), measured = measureDocumentTable(block, 260, new Map(), measurer)
  assert.equal(measured.headerRowCount, 2)
  assert.equal(measured.headerHeight, measured.rowStarts[2])
  assert.equal(table.headerRowCount, 1)
  assert.deepEqual(block, original)
})

test('a tall splitting row places whole visible lines on pages and keeps all text addressable', () => {
  const block = tableBlock('table', 1, 1), table = tableForBlock(block)
  table.rows[0].allowSplit = true
  table.rows[0].cells[0].blocks[0].runs[0].text = 'ABCDEFGH'.repeat(30)
  const model = documentWith([block]), layout = layoutDocument(model, measurer)
  assert.ok(layout.pages.length > 1)
  assert.equal(rendered(layout.lines), runText(table.rows[0].cells[0].blocks[0].runs))
  assert.equal(layout.lines.every(line => line.clip.y <= line.y && line.clip.y + line.clip.height >= line.y + line.height - 1e-6), true)
  const fragments = layout.tableFragments.filter(fragment => !fragment.repeatedHeader)
  assert.equal(fragments[0].continuedAfter, true)
  assert.equal(fragments.at(-1).continuedBefore, true)
  assert.equal(fragments.every(fragment => documentTableFragmentRows(fragment).every(row => row.contentHeight > 0)), true)
})

test('pagination gaps change derived row geometry while resize retains the measured content height', () => {
  const block = tableBlock('table', 1, 1), table = tableForBlock(block)
  table.rows[0].cells[0].blocks[0].runs[0].text = 'LONG'.repeat(20)
  const original = copy(block), measured = measureDocumentTable(block, 260, new Map(), measurer), row = measured.tables[0].rows[0]
  const height = row.contentHeight, oldHeight = measured.height, cut = measured.lines[1].y
  insertDocumentTablePageGap(measured, cut, 12)
  assert.equal(measured.height, oldHeight + 12)
  assert.equal(row.contentHeight, height)
  assert.equal(measured.tables[0].rows[0].height, height + 12)
  assert.deepEqual(block, original)
})
