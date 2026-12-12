import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable, runText, tableForBlock } from '../src/features/document/model/document-model.ts'
import { layoutDocument, caretRect, hitTestDocument } from '../src/features/document/layout/document-layout.ts'
import { measureDocumentTable, insertDocumentTablePageGap } from '../src/features/document/layout/document-table-measurement.ts'
import { documentTableAxisSelection, documentTableFloatingAnchor, documentTableFloatingPopupAnchor, documentTableFloatingPosition, documentTableFragmentOwnsLastRow, documentTableFragmentRows, documentTableHeaderCanReorder,
  documentTableHeaderContextSelection, documentTableHeaderDragStarted, documentTableHeaderHit, documentTableSelectionAtHit, documentTableSelectionFocusCell, hitTestDocumentTable } from '../src/features/document/layout/document-table-interaction.ts'
import { documentTableCornerAt, documentTableCornerSelection, documentTableSelectionFrame, documentTableInertiaStep,
  documentTablePan, documentTableTapAction } from '../src/features/document/layout/document-table-touch.ts'
import { documentTableDisplayFragments, documentTableTouchKey, documentTableTouchSelection,
  documentTableTouchSlice } from '../src/features/document/layout/document-table-touch-slice.ts'
import { documentTableTouchCaret } from '../src/features/document/layout/document-table-touch-caret.ts'
import { createDocumentTableTouchController } from '../src/components/document/document-table-touch-controller.ts'
import { sceneFromDocument } from '../src/features/document/rendering/document-scene.ts'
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


test('touch table selection clips the frame without inventing handles and measures corner hits in screen pixels', () => {
  const fragment = { tableId: 'table', page: 0, x: 10, y: 20, width: 100, height: 60, columnWidths: [50, 50],
    rows: [{ row: 0, y: 20, height: 30 }, { row: 1, y: 50, height: 30 }] }
  const viewport = { x: 0, y: 0, width: 300, height: 150 }
  const view = { tableId: 'table', kind: 'table', pageAffinity: 0, range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 } }
  const clipped = { ...viewport, x: 20 }
  assert.deepEqual(documentTableSelectionFrame(fragment, view, clipped), { bounds: { x: 20, y: 20, width: 90, height: 60 },
    handles: [{ x: 110, y: 80, corner: 'end' }] })
  assert.equal(documentTableCornerAt([fragment], view, clipped, { x: 20, y: 20 }, 1), undefined)
  assert.equal(documentTableCornerAt([fragment], view, viewport, { x: 21, y: 20 }, 2), 'start')
  assert.equal(documentTableCornerAt([fragment], view, viewport, { x: 21.01, y: 20 }, 2), undefined)
  assert.equal(documentTableCornerAt([fragment], view, viewport, { x: 60, y: 50 }, 0.05), 'start')
  assert.equal(documentTableCornerAt([fragment], view, viewport, { x: 110, y: 80 }, 0), undefined)
  assert.deepEqual(documentTableSelectionFrame(fragment, { ...view, pageAffinity: 1 }, viewport).handles, [])
  const single = { ...view, kind: 'range', range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } }
  assert.equal(documentTableSelectionFrame(fragment, single, viewport), undefined)
  assert.equal(documentTableSelectionFrame(fragment, { ...single, kind: 'cell' }, viewport).handles.length, 2)
})

test('structural selection draws one themed perimeter per visible fragment and constant-size focused handles, never in print', () => {
  const model = documentWith([tableBlock('table', 2, 2)]), layout = layoutDocument(model, measurer)
  const point = { blockId: 'table', row: 0, col: 0, cellBlockId: 'table-p-0-0', offset: 0 }
  const selection = documentTableAxisSelection(model, 'table', 'table', undefined, 0, { anchor: point, focus: point })
  const options = { selection, focused: false, caretVisible: false, composing: false, images: new Map(), tocPrimaryColor: '#336699' }
  for (const zoom of [5, 100, 200]) {
    const viewport = { width: 900, height: 600, zoom, scrollTop: 0, scrollLeft: 0 }
    const draw = patch => sceneFromDocument(model, layout, viewport, { ...options, ...patch }).commands
    const overlay = cmd => cmd.kind === 'rect' && cmd.stroke === '#336699' && cmd.fill === 'rgba(51, 102, 153, 0.07)'
    const circle = cmd => cmd.kind === 'polygon' && cmd.fill === '#336699'
    const ink = draw({ mobileFocusedTableId: 'table' })
    assert.equal(ink.filter(overlay).length, 1)
    assert.equal(ink.find(overlay).strokeWidth, 1)
    assert.equal(ink.filter(circle).length, 2)
    for (const command of ink.filter(circle)) {
      const xs = command.points.map(p => p.x)
      assert.ok(Math.abs(Math.max(...xs) - Math.min(...xs) - 10) < 1e-6)
    }
    assert.equal(draw({}).some(circle), false)
    assert.equal(draw({ printing: true, mobileFocusedTableId: 'table' }).some(cmd => circle(cmd) || overlay(cmd)), false)
  }
})

test('table corner dragging crosses its fixed endpoint, expands merged owners and refuses a different logical table', () => {
  const block = tableBlock('table', 3, 3), table = tableForBlock(block)
  table.rows[2].cells[1].colSpan = 2
  table.rows[2].cells.pop()
  const model = documentWith([block], { width: 430, height: 400 }), layout = layoutDocument(model, measurer)
  const hit = (row, column) => {
    const cell = layout.cells.find(item => item.row === row && item.columnIndex === column)
    return hitTestDocumentTable(layout, cell.x + 1, cell.y + 1)
  }
  const initial = documentTableSelectionAtHit(model, hit(1, 1))
  assert.deepEqual(documentTableCornerSelection(model, initial, 'start', hit(2, 1)).tableSelection.range,
    { startRow: 1, endRow: 2, startColumn: 1, endColumn: 2 })
  assert.deepEqual(documentTableCornerSelection(model, initial, 'end', hit(0, 0)).tableSelection.range,
    { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 })
  assert.equal(documentTableCornerSelection(model, initial, 'end', { ...hit(0, 0), fragment: { tableId: 'another' } }), undefined)
})

test('touch movement separates taps and pans, and modern table inertia stays vertical', () => {
  const tap = { tableId: 'table', cellId: 'a', time: 100 }
  assert.equal(documentTableTapAction(undefined, tap, tap), 'table')
  assert.equal(documentTableTapAction('table', tap, { ...tap, cellId: 'b' }), 'cell')
  assert.equal(documentTableTapAction('table', tap, { ...tap, time: 550 }), 'edit')
  assert.equal(documentTableTapAction('table', tap, { ...tap, time: 551 }), 'cell')
  const pan = documentTablePan({ x: 0, y: 50 }, 0, false)
  assert.equal(pan.move({ x: 0, y: 39 }, 10), undefined)
  assert.equal(pan.moved, false)
  assert.deepEqual(pan.move({ x: 0, y: 38 }, 16), { x: 0, y: 12 })
  assert.deepEqual(pan.move({ x: 90, y: 10 }, 32), { x: 0, y: 28 })
  const velocity = pan.velocity(35), step = documentTableInertiaStep(velocity, 16)
  assert.equal(velocity.x, 0)
  assert.ok(step.y > 0 && step.next.y < velocity.y)
  assert.equal(documentTableInertiaStep(velocity, 3000).next, undefined)
  const horizontal = documentTablePan({ x: 200, y: 20 }, 0, true)
  horizontal.move({ x: 10, y: 20 }, 1)
  assert.deepEqual(horizontal.velocity(2), { x: 12, y: 0 })
})

test('the touch controller cancels stale capture and rechecks edit rights before publishing any selection', () => {
  let model = documentWith([tableBlock('table', 2, 2)]), focus, readOnly = false, captured
  const layout = layoutDocument(model, measurer), cell = layout.cells[0], point = { x: cell.x + 3, y: cell.y + 3 }
  const hit = hitTestDocumentTable(layout, point.x, point.y), actions = []
  const element = { setPointerCapture: id => { captured = id }, hasPointerCapture: id => captured === id,
    releasePointerCapture: () => { captured = undefined }, scrollLeft: 0, scrollTop: 0 }
  const controller = createDocumentTableTouchController({ element: () => element, enabled: () => true, model: () => model,
    layout: () => layout, viewport: () => ({ width: 300, height: 300, zoom: 100 }), origin: () => ({ x: 0, y: 0 }),
    permission: () => ({ documentId: model.id, userId: 'local', readOnly }), selection: () => actions.at(-1)?.selection ?? {},
    publish: (selection, editing) => actions.push({ selection, editing }), setFocusedTable: id => { focus = id },
    focusedTable: () => focus, syncScroll() {} })
  const event = { pointerType: 'touch', pointerId: 1, clientX: point.x, clientY: point.y, preventDefault() {} }
  const down = () => controller.begin(event, point, hit)
  const capture = element.setPointerCapture
  element.setPointerCapture = () => { throw new Error('Pointer no longer active') }
  assert.equal(down(), true)
  assert.equal(controller.pending, false)
  assert.equal(actions.length, 0)
  element.setPointerCapture = capture
  const up = (type = 'pointerup') => controller.end({ ...event, type })
  assert.equal(down(), true)
  controller.move({ ...event, clientY: point.y - 16 }, () => point)
  assert.equal(element.scrollTop, 16)
  up('pointercancel')
  assert.equal(captured, undefined)
  down(); up('lostpointercapture')
  down(); readOnly = true; up()
  assert.equal(down(), false)
  readOnly = false
  down(); model = copy(model); up()
  assert.equal(actions.length, 0)
  down(); up()
  assert.equal(actions[0].selection.tableSelection.kind, 'table')
  controller.selectionChanged()
  down(); up()
  assert.equal(actions[1].selection.tableSelection.kind, 'cell')
  down(); up()
  assert.equal(actions[2].editing, true)
  assert.equal(actions[2].selection.tableSelection, undefined)
  assert.equal(actions[2].selection.focus.cellBlockId, 'table-p-0-0')
  assert.equal(focus, undefined)
})

test('a table corner outside the page cannot be grabbed through the page margin', () => {
  const fragment = { tableId: 'wide', page: 0, x: 70, y: 40, width: 100, height: 30, columnWidths: [100],
    rows: [{ row: 0, y: 40, height: 30 }] }
  const viewport = { x: 0, y: 0, width: 300, height: 180 }
  const view = { tableId: 'wide', kind: 'cell', range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } }
  const page = { ...viewport, width: 160 }
  assert.equal(documentTableCornerAt([fragment], view, viewport, { x: 70, y: 40 }, 1, [page]), 'start')
  assert.equal(documentTableCornerAt([fragment], view, viewport, { x: 170, y: 70 }, 1, [page]), undefined)
  assert.equal(documentTableCornerAt([fragment], view, viewport, { x: 160, y: 70 }, 1, [page]), undefined)
  assert.equal(documentTableCornerAt([fragment], view, viewport, { x: 170, y: 70 }, 1, [viewport]), 'end')
})

function touchPages(headerRowCount = 1) {
  const block = tableBlock('table', 12, 2), table = tableForBlock(block)
  table.rows.forEach(row => { row.height = 32; row.heightRule = 'exact'; row.allowSplit = false })
  table.headerRowCount = headerRowCount
  const model = documentWith([block]), layout = layoutDocument(model, measurer)
  const fragments = layout.tableFragments.filter(item => item.tableId === 'table')
  const bodies = fragments.filter(item => !item.repeatedHeader)
  const select = fragment => documentTableTouchSelection(model, fragments, documentTableTouchKey(fragment), {})
  return { model, layout, fragments, bodies, select }
}

test('touch uses original first and last skeleton row indices and one perimeter across the repeat seam', () => {
  const { model, layout, fragments, bodies, select } = touchPages()
  const header = fragments.find(item => item.repeatedHeader), body = bodies.find(item => item.page === header.page)
  const key = documentTableTouchKey(header), before = copy(fragments)
  const selection = select(header), view = selection.tableSelection
  const first = documentTableFragmentRows(body)[0], last = documentTableFragmentRows(body).at(-1)
  assert.ok(first.row > 1)
  assert.deepEqual(select(body), selection)
  assert.equal(select(bodies[0]).tableSelection.kind, 'range')
  assert.equal(select(bodies.at(-1)).tableSelection.kind, 'table')
  assert.deepEqual(view, { tableId: 'table', kind: 'range', pageAffinity: header.page,
    range: { startRow: 0, endRow: last.row, startColumn: 0, endColumn: 1 } })
  const projected = documentTableDisplayFragments(fragments, key, view)
  assert.equal(projected.length, 1)
  assert.deepEqual(projected[0].rows.map(item => item.row), [0, ...documentTableFragmentRows(body).map(item => item.row)])
  const window = { x: 0, y: 0, width: layout.width, height: layout.height }
  const frame = documentTableSelectionFrame(projected[0], view, window)
  assert.equal(frame.bounds.y, header.y)
  assert.equal(frame.bounds.height, header.height + body.height)
  assert.deepEqual(frame.handles.map(item => item.corner), ['start', 'end'])
  assert.deepEqual(documentTableFloatingAnchor(projected, view, window), frame.bounds)
  assert.deepEqual(documentTableDisplayFragments(fragments, key, { ...view, range: { ...view.range, startRow: 1 } }), [])
  const commands = sceneFromDocument(model, layout, { width: 900, height: layout.height + 200, zoom: 100, scrollLeft: 0, scrollTop: 0 },
    { selection, focused: false, caretVisible: false, composing: false, images: new Map(), tocPrimaryColor: '#336699',
      mobileFocusedTableId: 'table', mobileTableSliceKey: key }).commands
  assert.equal(commands.filter(item => item.kind === 'rect' && item.fill === 'rgba(51, 102, 153, 0.07)').length, 1)
  assert.equal(commands.filter(item => item.kind === 'polygon' && item.fill === '#336699').length, 2)
  assert.deepEqual(fragments, before)
})

test('continuation without repeated headers only selects its own rows and corner drag stays in the original column', () => {
  const { model, layout, bodies, select } = touchPages(0), active = bodies[1], key = documentTableTouchKey(active)
  const rows = documentTableFragmentRows(active), selection = select(active)
  assert.ok(rows[0].row > 0)
  assert.deepEqual(selection.tableSelection.range, { startRow: rows[0].row, endRow: rows.at(-1).row, startColumn: 0, endColumn: 1 })
  assert.equal(select(bodies.at(-1)).tableSelection.kind, 'range')
  const hit = hitTestDocumentTable(layout, active.x + 5, active.y + 5)
  const another = { ...active, column: active.column + 1, x: active.x + active.width }
  assert.equal(documentTableCornerSelection(model, selection, 'end', { ...hit, fragment: another }, key), undefined)
  assert.equal(documentTableCornerSelection(model, selection, 'end', { ...hit, fragment: bodies[0] }, key), undefined)
  assert.equal(documentTableCornerSelection(model, selection, 'end', hit, key).tableSelection.kind, 'cell')
  const second = { ...hit.cell, column: another.column, x: another.x }
  const cellSelection = documentTableSelectionAtHit(model, hit, selection)
  assert.equal(documentTableSelectionFocusCell({ ...layout, cells: [second, hit.cell] }, cellSelection, undefined, active), hit.cell)
  assert.equal(documentTableTouchSlice([active, another], documentTableTouchKey(another)).x, another.x)
})

test('split rows use the visible strip height and a one-cell continuation is a cell', () => {
  const model = documentWith([tableBlock('table', 3, 1)])
  const strip = { tableId: 'table', page: 1, depth: 0, x: 10, y: 30, width: 100, height: 26, columnWidths: [100],
    rows: [{ id: 'table-row-1', row: 1, y: 10, height: 80 }], continuedBefore: true, continuedAfter: true }
  const key = documentTableTouchKey(strip), active = documentTableTouchSlice([strip], key)
  const view = documentTableTouchSelection(model, [strip], key, {}).tableSelection
  assert.equal(view.kind, 'cell')
  const frame = documentTableSelectionFrame(active, view, { x: 0, y: 0, width: 300, height: 200 })
  assert.deepEqual(frame.handles, [{ corner: 'start', x: 10, y: 30 }, { corner: 'end', x: 110, y: 56 }])
})

test('mobile corner normalization expands merged owners before promoting a complete table', () => {
  const block = tableBlock('table', 2, 2), table = tableForBlock(block)
  table.rows[1].cells[0].colSpan = 2
  table.rows[1].cells.pop()
  const model = documentWith([block]), layout = layoutDocument(model, measurer)
  const [first, , merged] = layout.cells
  const hit = cell => hitTestDocumentTable(layout, cell.x + 1, cell.y + 1)
  const initial = documentTableSelectionAtHit(model, hit(first))
  const result = documentTableCornerSelection(model, initial, 'end', hit(merged))
  assert.equal(result.tableSelection.kind, 'table')
  assert.equal(documentTableSelectionAtHit(model, hit(merged)).tableSelection.kind, 'cell')
})

test('a physical header replica owns structural taps but never redirects a text caret to the original', () => {
  const { model, layout, fragments, select } = touchPages()
  const header = fragments.find(item => item.repeatedHeader)
  const point = { x: header.x + 40, y: header.y + 12 }
  const hit = hitTestDocumentTable(layout, point.x, point.y)
  const selection = documentTableSelectionAtHit(model, hit, select(header))
  assert.equal(selection.tableSelection.kind, 'cell')
  assert.equal(selection.focus.pageAffinity, header.page)
  assert.equal(selection.focus.cellBlockId, 'table-p-0-0')
  assert.equal(documentTableTouchCaret(layout, hit, point), undefined)
  const original = layout.cells.find(cell => !cell.repeatedHeader && cell.cellId === hit.cell.cellId)
  const here = { x: original.x + 40, y: original.y + 12 }
  assert.equal(documentTableTouchCaret(layout, hitTestDocumentTable(layout, here.x, here.y), here).pageAffinity, original.page)
  const tap = { tableId: 'table', row: 0, column: 0, cellId: original.cellId, time: 10 }
  assert.equal(documentTableTapAction('table', tap, { ...tap, cellId: 'replica', time: 460 }), 'edit')
  assert.equal(documentTableTapAction('table', tap, { ...tap, row: 1, time: 11 }), 'cell')
})

test('blank padding keeps the original empty paragraph and cannot fall through to a neighboring owner', () => {
  const block = tableBlock('table', 1, 2), table = tableForBlock(block)
  table.rows[0].cells[0].blocks = [paragraph('empty', '')]
  table.rows[0].height = 90
  table.rows[0].heightRule = 'exact'
  const model = documentWith([block]), before = copy(model), layout = layoutDocument(model, measurer)
  const cell = layout.cells[0], point = { x: cell.x + cell.width - 1, y: cell.y + cell.height - 1 }
  const hit = hitTestDocumentTable(layout, point.x, point.y)
  const caret = documentTableTouchCaret(layout, hit, point)
  assert.equal(caret.cellBlockId, 'empty')
  assert.equal(caret.offset, 0)
  assert.ok(caretRect(layout, caret))
  const blank = layout.lines.find(line => line.tableCellId === cell.cellId)
  const peers = layout.lines.filter(line => line !== blank)
  const withLines = lines => ({ ...layout, lines, pageContent: [{ ...layout.pageContent[0], lines }] })
  assert.equal(documentTableTouchCaret(withLines([{ ...blank, width: 0, glyphs: [] }, ...peers]), hit, point).offset, 0)
  assert.equal(documentTableTouchCaret(withLines(peers), hit, point), undefined)
  assert.equal(documentTableTouchCaret(withLines([{ ...blank, column: 10 }, ...peers]), hit, point), undefined)
  assert.equal(documentTableTouchCaret(withLines([{ ...blank, clip: { ...blank.clip, width: 0 } }, ...peers]), hit, point), undefined)
  assert.equal(documentTableTouchCaret(layout, hit, { ...point, x: cell.x + cell.width }), undefined)
  assert.deepEqual(model, before)
})

test('touch capture keeps a repeated header structural and switches to addressable continuation text on the next cell pair', () => {
  const { model, layout, fragments } = touchPages(), before = copy(model)
  const header = fragments.find(item => item.repeatedHeader), key = documentTableTouchKey(header)
  const body = fragments.find(item => !item.repeatedHeader && item.page === header.page)
  const actions = []
  let focus, activeKey
  const element = { setPointerCapture() {}, hasPointerCapture: () => false }
  const controller = createDocumentTableTouchController({ element: () => element, enabled: () => true, model: () => model,
    layout: () => layout, viewport: () => ({ width: 400, height: 400, zoom: 100 }), origin: () => ({ x: 0, y: -header.y + 20 }),
    permission: () => ({ documentId: model.id, userId: 'local' }), selection: () => actions.at(-1)?.selection ?? {},
    publish: (selection, editing) => actions.push({ selection, editing }), focusedTable: () => focus,
    setFocusedTable(id, slice) { focus = id; activeKey = slice }, syncScroll() {} })
  const tap = fragment => {
    const point = { x: fragment.x + 50, y: fragment.y + 12 }
    const event = { pointerType: 'touch', pointerId: 1, clientX: point.x, clientY: point.y - header.y + 20, preventDefault() {} }
    assert.equal(controller.begin(event, point, hitTestDocumentTable(layout, point.x, point.y)), true)
    controller.end({ ...event, type: 'pointerup' })
    controller.selectionChanged()
    return actions.at(-1)
  }
  assert.equal(tap(header).selection.tableSelection.kind, 'range')
  assert.equal(activeKey, key)
  assert.equal(tap(header).selection.tableSelection.kind, 'cell')
  assert.equal(tap(header).editing, false)
  assert.equal(actions.at(-1).selection.tableSelection.pageAffinity, header.page)
  assert.equal(activeKey, key)
  const row = documentTableFragmentRows(body)[0].row
  assert.equal(tap(body).selection.tableSelection.range.startRow, row)
  const edit = tap(body)
  assert.equal(edit.editing, true)
  assert.equal(edit.selection.focus.cellBlockId, `table-p-${row}-0`)
  assert.equal(edit.selection.focus.pageAffinity, body.page)
  assert.equal(activeKey, undefined)
  assert.deepEqual(model, before)
})

test('same-line blank space wins over a much closer glyph on a different line in the same owner', () => {
  const block = tableBlock('table', 1, 1), table = tableForBlock(block)
  table.columnWidths = [180]
  table.rows[0].cells[0].blocks = [paragraph('short', 'a'), paragraph('long', 'abcdefghijklmnop')]
  const layout = layoutDocument(documentWith([block]), measurer), [short, long] = layout.lines
  const point = { x: long.glyphs.at(-1).x, y: short.y + short.height - 1 }
  const hit = hitTestDocumentTable(layout, point.x, point.y)
  assert.equal(documentTableTouchCaret(layout, hit, point).cellBlockId, 'short')
  assert.equal(documentTableTouchCaret(layout, hit, point).offset, 1)
  assert.equal(documentTableTouchCaret(layout, hit, { ...point, y: long.y + 1 }).cellBlockId, 'long')
})
