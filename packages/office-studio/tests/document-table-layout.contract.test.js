import { documentTableSourceContinuation as captureMarkContinuation } from '../src/features/document/layout/document-table-reflow.ts'
import { documentTableSpacedFrames, appendDocumentTableFrame } from '../src/features/document/rendering/document-table-scene.ts'
import { documentTableCommandState as axisCommandState, documentTableSelection as readAxisSelection, executeDocumentTableCommand as runAxisCommand } from '../src/features/document/commands/table-commands.ts'
import { documentTableSelectedTextTargets as axisTextTargets, createDocumentTableViewSelection as makeAxisView } from '../src/features/document/model/document-table-selection.ts'
import { documentTableContextContains as axisContextContains } from '../src/features/document/layout/document-table-interaction.ts'
import { documentTableDesktopSelectionSlices, documentTableControlSlices as desktopControlSlices } from '../src/features/document/layout/document-table-controls.ts'
import { documentTableColumnOffsets, documentTableColumnScroll, reconcileDocumentTableOffsets, documentTableCaretOffsets } from '../src/features/document/layout/document-table-viewport.ts'
import assert from 'node:assert/strict'
import { DocumentSectionFlow } from '../src/features/document/layout/document-section-flow.ts'
import { layoutDocumentTableSteps } from '../src/features/document/layout/document-table-layout.ts'
import { completeDocumentLayout } from '../src/features/document/layout/document-layout-types.ts'
import { createDocumentFlowResult } from '../src/features/document/layout/document-note-layout-common.ts'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable, runText, tableForBlock } from '../src/features/document/model/document-model.ts'
import { layoutDocument, caretRect, hitTestDocument, hitTestDocumentLine, documentStoryCaretRect, hitTestDocumentStory, documentPhysicalLineNavigation, documentVisualHorizontalNavigation } from '../src/features/document/layout/document-layout.ts'
import { documentTablePaginationContent, measureDocumentTable, insertDocumentTablePageGap, topAlignDocumentTableRow } from '../src/features/document/layout/document-table-measurement.ts'
import { alignCellDrawings } from '../src/features/document/layout/document-cell-pages.ts'
import { documentTableKeyboardDestination, documentTableAxisSelection, documentTableFloatingAnchor, documentTableFloatingPopupAnchor, documentTableFloatingPosition, documentTableFragmentOwnsLastRow, documentTableFragmentRows, documentTableHeaderCanReorder,
  documentTableHeaderContextSelection, documentTableHeaderDragStarted, documentTableHeaderHit, documentTableSelectionAtHit, documentTableSelectionFocusCell, hitTestDocumentTable } from '../src/features/document/layout/document-table-interaction.ts'
import { documentTableCornerAt, documentTableCornerSelection, documentTableSelectionFrame, documentTableInertiaStep,
  documentTablePan, documentTableTapAction } from '../src/features/document/layout/document-table-touch.ts'
import { hitTestDocumentTableTouch, documentTableTouchWindowAt, documentTableTouchDoubleClick } from '../src/features/document/layout/document-table-touch-hit.ts'
import { documentTableSliceSelection, documentTableRebindTouch, documentTableTouchKeys, documentTableDisplayFragments, documentTableTouchKey, documentTableTouchSelection,
  documentTableTouchSlice } from '../src/features/document/layout/document-table-touch-slice.ts'
import { documentTableTouchCaret } from '../src/features/document/layout/document-table-touch-caret.ts'
import { prepareDocumentTableMutation } from '../src/features/document/commands/table-mutations.ts'
import { documentTableColumnTarget, documentTableViewports, documentTableCaretScroll, documentTableScrollbar, documentTableWheelOffset, documentTableDragOffset, documentTableRangeScroll,
  documentTableScrollbarOffset, projectDocumentTableViewports } from '../src/features/document/layout/document-table-viewport.ts'
import { createDocumentTableScrollController } from '../src/components/document/document-table-scroll-controller.ts'
import { documentTablePanelScroll, documentTablePanelSpace, documentTablePanelViewport } from '../src/features/document/layout/document-table-panel.ts'
import { createDocumentTableTouchController } from '../src/components/document/document-table-touch-controller.ts'
import { sceneFromDocument } from '../src/features/document/rendering/document-scene.ts'
import { documentTableAnchorOffsets } from '../src/features/document/layout/document-floating-table.ts'
import { documentListMarkerBounds, hitDocumentListMarker } from '../src/features/document/layout/document-list-marker-hit.ts'
import { translateDocumentLine } from '../src/features/document/layout/document-block-measurement.ts'
import { appendVerticalTableContent, logicalTableLine, verticalTableDrawingMatrix, verticalTableLine, verticalTablePictureMarker } from '../src/features/document/layout/document-table-vertical.ts'
import { documentImageContainsPoint } from '../src/features/document/layout/document-image-layout.ts'
import { documentCodeCaretScrollOffset, documentCodeScrollRegions, projectDocumentCodeScroll } from '../src/features/document/layout/document-code-scroll.ts'
import { documentCalloutIconHitRect, documentCalloutIconRect } from '../src/features/document/layout/document-callout-icon.ts'
import { appendDocumentContainerDecoration } from '../src/features/document/rendering/document-container-scene.ts'
import { DOCUMENT_MODERN_PAGE_MARGIN } from '../src/features/document/services/document-settings.ts'

// DOC-06 uses fixed glyph advances to isolate layout from installed fonts.
const measurer = { measure: text => Array.from(text).length * 8 }
const copy = value => structuredClone(value)

function withPaginationFlavor(model, traditional) {
  model.metadata = { ...model.metadata, documentFlavor: traditional ? 1 : 2 }
  // Both flavors need the same 260 x 120 text area for these pagination comparisons.
  if (!traditional) Object.assign(model.page, {
    width: 260 + 2 * DOCUMENT_MODERN_PAGE_MARGIN, height: 120 + 2 * DOCUMENT_MODERN_PAGE_MARGIN,
  })
}

function inactiveScene(layout) {
  const point = { ...layout.lines[0].target, offset: 0 }
  return { selection: { anchor: point, focus: point }, focused: false, caretVisible: false, composing: false, images: new Map() }
}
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
  assert.deepEqual(documentTableFloatingPopupAnchor(anchor), { x: 80, y: 52, width: 40, height: 66 })
  assert.deepEqual(documentTableFloatingAnchor([fragment], { ...view, kind: 'column' }, viewport), { x: 80, y: 50, width: 40, height: 90 })
  assert.equal(documentTableFloatingAnchor([fragment], { ...view, pageAffinity: 2 }, viewport), undefined)
  assert.equal(documentTableFloatingAnchor([fragment], view, { ...viewport, x: 141 }), undefined)
  assert.equal(documentTableFloatingAnchor([fragment], undefined, viewport), undefined)
  assert.deepEqual(documentTableFloatingPosition(anchor, { width: 72, height: 40 }, { width: 180, height: 150 }), { left: 64, top: 12 })
  assert.deepEqual(documentTableFloatingPosition({ ...anchor, x: 170, y: 40 }, { width: 72, height: 40 }, { width: 180, height: 100 }), { left: 100, top: 52 })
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

test('a spanning cell grows only the final adjustable row and keeps exact rows at their declared size', () => {
  const block = tableBlock('table', 3, 1), table = tableForBlock(block), owner = table.rows[0].cells[0]
  owner.rowSpan = 3; owner.blocks[0].runs[0].text = 'Many words '.repeat(10)
  table.rows[1].cells = []; table.rows[2].cells = []
  table.rows[0].height = 25; table.rows[0].heightRule = 'exact'
  table.rows[1].heightRule = 'auto'; table.rows[2].heightRule = 'atLeast'
  const measured = measureDocumentTable(block, 260, new Map(), measurer)
  assert.equal(measured.rowHeights[0], 25)
  assert.equal(measured.rowHeights[1], 34)
  assert.ok(measured.rowHeights[2] > 34)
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

test('nested tables retain a physical grid between independently rotated cell paragraphs', () => {
  for (const direction of ['btLr', 'tbLrV', 'tbRlV']) {
    const outer = tableBlock('outer', 1, 1), inner = tableBlock('inner', 2, 2)
    tableForBlock(outer).columnWidths = [230]
    tableForBlock(inner).columnWidths = [90, 90]
    const cell = tableForBlock(outer).rows[0].cells[0]
    cell.style = { textDirection: direction }
    cell.blocks = [paragraph('outer-before', 'Before'), inner, paragraph('outer-after', 'After')]
    const model = documentWith([outer], { height: 400 }), original = copy(model)
    const layout = layoutDocument(model, measurer)
    const nested = layout.cells.find(item => item.tableId === 'inner' && item.row === 0 && item.columnIndex === 0)
    const hit = hitTestDocumentTable(layout, nested.x + nested.width / 2, nested.y + nested.height / 2)
    assert.equal(hit.fragment.tableId, 'inner')
    const byId = id => layout.lines.find(line => line.target.cellBlockId === id)
    const before = byId('outer-before'), after = byId('outer-after')
    assert.ok(before.verticalBaseline != null && after.verticalBaseline != null)
    assert.equal(byId('inner-p-0-0').verticalBaseline, undefined)
    assert.ok(before.y + before.height <= nested.y && nested.y + nested.height <= after.y)
    const caret = caretRect(layout, { ...after.target, offset: 2 })
    const point = hitTestDocument(layout, caret.x + 1, caret.y + 0.5)
    assert.equal(point.cellBlockId, 'outer-after')
    assert.equal(point.offset, 2)
    assert.deepEqual(model, original)
  }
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

test('a crossing rowSpan does not extend imported repeat flags to unrelated body cells', () => {
  const block = tableBlock('table', 4, 2), table = tableForBlock(block), owner = table.rows[0].cells[0]
  owner.rowSpan = 2; table.rows[1].cells.splice(0, 1); table.headerRowCount = 1
  const original = copy(block), measured = measureDocumentTable(block, 260, new Map(), measurer)
  assert.equal(measured.headerRowCount, 1)
  assert.equal(measured.headerHeight, measured.rowStarts[1])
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
  assert.equal(documentTableCornerAt([fragment], view, clipped, { x: 20, y: 20 }, 1), 'start')
  assert.equal(documentTableCornerAt([fragment], view, clipped, { x: 20, y: 20 }, 2.21), undefined)
  assert.equal(documentTableCornerAt([fragment], view, clipped, { x: 19, y: 20 }, 1), undefined)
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
    const guide = { x1: 10, y1: 40, x2: 100, y2: 40 }
    const hover = draw({ tableGesture: { resize: 'hover', available: true, guide } })
    assert.equal(hover.filter(overlay).length, 1)
    assert.ok(hover.some(cmd => cmd.kind === 'line' && cmd.color === 'rgba(51, 102, 153, 0.5)' && cmd.width === 2 * zoom / 100))
    const pressed = draw({ tableGesture: { available: true } })
    assert.equal(pressed.some(overlay), false)
    const active = draw({ tableGesture: { resize: 'active', available: true, guide } })
    assert.equal(active.some(overlay), false)
    assert.ok(active.some(cmd => cmd.kind === 'line' && cmd.color === 'rgba(51, 102, 153, 0.9)' && cmd.width === 2 * zoom / 100))
    const move = draw({ tableGesture: { available: true, tableMove: true, guide } })
    assert.equal(move.filter(cmd => cmd.kind === 'polygon' && cmd.fill === 'rgba(51, 102, 153, 0.9)').length, 2)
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
    unresolved: () => actions.push({ selection: {}, editing: false, unresolved: true }),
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
  assert.equal(actions.at(-1).selection.tableSelection.pageAffinity, header.page)
  assert.equal(tap(header).unresolved, true)
  assert.equal(activeKey, undefined)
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


test('mobile boundaries resolve the preceding row and column, including the continued header seam', () => {
  const { layout, fragments } = touchPages()
  const head = fragments.find(item => item.repeatedHeader), y = head.y + head.height
  const at = (x, y) => hitTestDocumentTableTouch(layout, { x, y })
  const edge = head.x + head.columnWidths[0]
  assert.equal(at(edge, y).cell.cellId, 'table-cell-0-0')
  assert.equal(at(edge + 0.1, y).cell.cellId, 'table-cell-0-1')
  assert.equal(at(head.x + head.width, y).cell.cellId, 'table-cell-0-1')
  assert.equal(at(head.x + head.width + 0.1, y), undefined)
  assert.equal(at(edge, y + 0.1).cell.repeatedHeader, false)
  assert.equal(hitTestDocumentTable(layout, edge, y).cell.columnIndex, 1)
})

test('a merged owner continues onto a later page without inventing either missing selection corner', () => {
  const block = tableBlock('table', 9, 2), table = tableForBlock(block)
  table.rows.forEach(row => { row.height = 36; row.heightRule = 'exact'; row.allowSplit = false })
  table.rows[1].cells[0].rowSpan = 6
  for (const row of table.rows.slice(2, 7)) row.cells.shift()
  const model = documentWith([block]), layout = layoutDocument(model, measurer)
  const part = layout.cells.find(item => item.cellId === 'table-cell-1-0' && item.continuedBefore)
  const hit = hitTestDocumentTableTouch(layout, { x: part.x + 10, y: part.y + 12 })
  assert.equal(hit.cell.cellId, 'table-cell-1-0')
  assert.equal(hit.cell.row, 1)
  const view = documentTableSelectionAtHit(model, hit).tableSelection
  assert.deepEqual(view.range, { startRow: 1, endRow: 6, startColumn: 0, endColumn: 0 })
  assert.equal(view.pageAffinity, part.page)
  assert.deepEqual(documentTableDisplayFragments(layout.tableFragments, documentTableTouchKey(hit.fragment), view), [])
})

test('touch follows the first skeleton, retains the active drag owner and excludes clipped and parity-blank pages', () => {
  const layout = layoutDocument(documentWith([tableBlock('table', 1, 1)]), measurer)
  const original = layout.cells[0], below = layout.tableFragments[0], point = { x: original.x + 8, y: original.y + 8 }
  const upper = { ...original, tableId: 'second', cellId: 'second-cell' }
  const layer = { ...below, tableId: 'second' }
  const stack = { ...layout, cells: [original, upper], pageContent: [], tableFragments: [layer, below] }
  assert.equal(hitTestDocumentTableTouch(stack, point).cell.cellId, 'second-cell')
  assert.equal(hitTestDocumentTableTouch(stack, point, documentTableTouchKey(below)).cell.cellId, original.cellId)
  upper.clip = { ...upper, width: 1 }
  assert.equal(hitTestDocumentTableTouch(stack, point).cell.cellId, original.cellId)
  assert.equal(hitTestDocumentTableTouch({ ...stack, pages: [{ ...layout.pages[0], isParityBlank: true }] }, point), undefined)
})

test('mobile non-strict lookup skips header replicas and only uses addressable surrounding text on that page', () => {
  const { layout, fragments } = touchPages(), header = fragments.find(item => item.repeatedHeader)
  const point = { x: header.x + 35, y: header.y + 12 }, hit = hitTestDocumentTableTouch(layout, point)
  const source = layout.lines.find(line => line.page === header.page && line.repeatedHeader)
  const surrounding = { ...source, target: { blockId: 'body' }, tableCellId: undefined, repeatedHeader: false,
    y: header.y + 70, clip: undefined }
  const withText = line => ({ ...layout, pageContent: [], lines: [...layout.lines, line] })
  assert.equal(documentTableTouchCaret(withText(surrounding), hit, point, true).blockId, 'body')
  assert.equal(documentTableTouchCaret(withText({ ...surrounding, page: 0 }), hit, point, true), undefined)
  assert.equal(documentTableTouchCaret(withText({ ...surrounding, embedded: true }), hit, point, true), undefined)
  assert.equal(documentTableTouchCaret(withText({ ...surrounding, host: { kind: 'note', noteKind: 'footnote', noteId: 'n' } }), hit, point, true), undefined)
  assert.equal(documentTableTouchCaret(withText({ ...surrounding, tableCellId: 'other-cell' }), hit, point, true), undefined)
})

test('a moved physical slice follows its source ordinal before pointer fallback and first-slice fallback', () => {
  const { fragments, bodies } = touchPages(), previous = bodies[1]
  const ordinal = documentTableTouchKeys(fragments, 'table').indexOf(documentTableTouchKey(previous))
  assert.equal(ordinal, 1)
  const moved = fragments.map(strip => ({ ...strip, page: strip.page + 1, column: 2, x: strip.x + 20 }))
  const point = { x: moved[0].x + 4, y: moved[0].y + 4 }
  const next = documentTableRebindTouch(moved, 'table', ordinal, point)
  assert.equal(next.page, previous.page + 1)
  assert.equal(next.column, 2)
  assert.equal(documentTableRebindTouch(moved, 'table', 999, { x: next.x, y: next.y + 3 }).page, next.page)
  assert.equal(documentTableRebindTouch(moved, 'table', 999).page, moved[0].page)
  assert.equal(documentTableRebindTouch(moved, 'deleted', 0), undefined)
})

function touchFixture(model, initialLayout, regions = [], permission = () => ({ documentId: model.id, userId: 'local' })) {
  let layout = initialLayout, selection = {}, focus, key, captured
  const log = [], element = { setPointerCapture(id) { captured = id }, hasPointerCapture: id => id === captured,
    releasePointerCapture() { captured = undefined }, scrollTop: 0, scrollLeft: 0 }
  const controller = createDocumentTableTouchController({ element: () => element, enabled: () => true,
    model: () => model, layout: () => layout, selection: () => selection, origin: () => ({ x: 0, y: 0 }),
    viewport: () => ({ width: 560, height: layout.height + 100, zoom: 100 }), permission,
    windowAt: point => documentTableTouchWindowAt(layout, point, regions),
    focusedTable: () => focus, setFocusedTable(id, slice) { focus = id; key = slice }, syncScroll() {},
    unresolved(previous) { assert.equal(previous, selection); selection = {}; log.push({ unresolved: true }) },
    publish(value, editing) { selection = value; log.push({ value, editing }) } })
  const event = point => ({ pointerType: 'touch', pointerId: 7, isPrimary: true, clientX: point.x, clientY: point.y, preventDefault() {} })
  const down = point => controller.begin(event(point), point, hitTestDocumentTableTouch(layout, point))
  const up = point => controller.end({ ...event(point), type: 'pointerup' })
  return { controller, down, up, log, event, get key() { return key }, get captured() { return captured },
    move: point => controller.move(event(point), () => point),
    tap(point) { down(point); up(point); controller.selectionChanged(); return selection },
    replace(next, current) { model = next; selection = current; controller.selectionChanged() },
    reflow(value) { layout = value; controller.layoutChanged() } }
}

test('a corner can move from a repeated row to this slice body, with no cross-page escape or tap on release', () => {
  const { model, layout, fragments } = touchPages(), head = fragments.find(item => item.repeatedHeader)
  const fixture = touchFixture(model, layout), spot = { x: head.x + 45, y: head.y + 12 }
  fixture.tap(spot); fixture.tap(spot)
  const end = { x: head.x + head.columnWidths[0], y: head.y + head.height }
  assert.equal(fixture.down(end), true)
  const next = { x: end.x + 30, y: end.y + 15 }
  fixture.move(next)
  const view = fixture.log.at(-1).value.tableSelection
  assert.equal(view.range.startRow, 0)
  assert.equal(view.range.endRow, hitTestDocumentTableTouch(layout, next).cell.row)
  assert.equal(view.range.endColumn, 1)
  fixture.move({ x: fragments[0].x + 40, y: fragments[0].y + 20 })
  fixture.up(next)
  assert.equal(fixture.log.length, 3)
  assert.equal(fixture.captured, undefined)
})

test('a second pointer, reflow and source deletion retire stale capture without editing the previous cell', () => {
  const { model, layout, fragments } = touchPages(), head = fragments.find(item => item.repeatedHeader)
  const fixture = touchFixture(model, layout), point = { x: head.x + 44, y: head.y + 12 }
  fixture.tap(point); fixture.down(point)
  fixture.controller.begin({ ...fixture.event(point), pointerId: 8, isPrimary: false }, point)
  assert.equal(fixture.captured, undefined)
  assert.equal(fixture.up(point), false)
  fixture.down(point)
  const next = { ...layout, tableFragments: fragments.map(fragment => ({ ...fragment, page: fragment.page + 1 })) }
  fixture.reflow(next)
  assert.equal(fixture.up(point), false)
  const rebound = fixture.log.at(-1).value
  assert.equal(rebound.tableSelection.pageAffinity, head.page + 1)
  assert.equal(rebound.focus.pageAffinity, head.page + 1)
  assert.equal(rebound.anchor.pageAffinity, head.page + 1)
  assert.equal(fixture.key, documentTableTouchKey({ ...head, page: head.page + 1 }))
  assert.equal(fixture.log.some(action => action.editing), false)
  fixture.reflow({ ...layout, tableFragments: [] })
  assert.equal(fixture.key, undefined)
})


test('drawer caps to the visual workbench, excludes the keyboard and ignores a different editor portal', () => {
  const host = { x: 30, y: 90, width: 500, height: 700 }
  const space = documentTablePanelSpace(host, 110, 610)
  assert.deepEqual(space, { top: 110, bottom: 610, maxHeight: 300 })
  const panel = { x: 0, y: 310, width: 540, height: 300 }
  assert.deepEqual(documentTablePanelViewport(host, space, panel), { top: 20, height: 200 })
  assert.deepEqual(documentTablePanelViewport(host, space, { ...panel, x: 530 }), { top: 20, height: 500 })
  assert.deepEqual(documentTablePanelViewport(host, space, { ...panel, y: 650 }), { top: 20, height: 500 })
})

test('table drawer uses CSS scroll offsets, retaining the leading corner for oversize and tiny viewports', () => {
  const view = { width: 440, height: 240 }, rect = { x: 38, y: 160, width: 240, height: 90 }
  assert.deepEqual(documentTablePanelScroll(rect, view), { x: 0, y: 26 })
  assert.deepEqual(documentTablePanelScroll({ ...rect, width: 900, height: 860 }, view), { x: 22, y: 144 })
  assert.deepEqual(documentTablePanelScroll({ ...rect, x: -27, y: -20 }, view), { x: -43, y: -36 })
  assert.deepEqual(documentTablePanelScroll({ ...rect, x: 0, y: 20 }, { width: 32, height: 40 }), { x: -8, y: 10 })
})

test('inserting above an active cell keeps the surviving owner and reattaches page affinity after layout only', () => {
  const model = documentWith([tableBlock('table', 2, 2)], { height: 600 }), layout = layoutDocument(model, measurer)
  const fixture = touchFixture(model, layout), cell = layout.cells[0], point = { x: cell.x + 42, y: cell.y + 12 }
  fixture.tap(point)
  const selected = fixture.tap(point), key = fixture.key
  const result = prepareDocumentTableMutation(model, selected, { id: 'doc.command.table-insert-row', position: 'before', row: 0 },
    { blockId: 'table', range: selected.tableSelection.range }, { documentId: model.id, userId: 'local' })
  assert.equal(result.selection.tableSelection.range.startRow, 1)
  assert.equal(result.selection.tableSelection.pageAffinity, undefined)
  fixture.replace(result.model, result.selection)
  assert.equal(fixture.key, key)
  assert.equal(fixture.log.length, 2)
  fixture.reflow(layoutDocument(result.model, measurer))
  assert.equal(fixture.log.length, 3)
  const restored = fixture.log.at(-1).value
  assert.equal(restored.tableSelection.pageAffinity, 0)
  assert.equal(restored.tableSelection.range.startRow, 1)
  fixture.replace(result.model, { ...restored, tableSelection: { ...restored.tableSelection, range: selected.tableSelection.range } })
  assert.equal(fixture.key, undefined)
})


function wideTableFixture() {
  const block = tableBlock('table', 12, 5), table = tableForBlock(block)
  table.headerRowCount = 1
  for (const row of table.rows) { row.height = 32; row.heightRule = 'exact'; row.allowSplit = false }
  const model = documentWith([block, paragraph('ordinary', 'body')]), layout = layoutDocument(model, measurer)
  const viewport = { width: 300, height: 600, scrollLeft: 0, scrollTop: 0, zoom: 100 }
  const regions = documentTableViewports(layout, viewport, true, new Map([['table', 200]]))
  return { model, layout, viewport, regions, projected: projectDocumentTableViewports(layout, regions) }
}

test('wide table view shares horizontal pixels with repeated headers, page indexes, touch and blank caret', () => {
  const { layout, projected, regions } = wideTableFixture()
  const header = projected.tableFragments.find(fragment => fragment.repeatedHeader)
  const region = [...regions.values()].find(entry => entry.key === documentTableTouchKey(header))
  const body = projected.tableFragments.find(fragment => !fragment.repeatedHeader && fragment.page === header.page)
  assert.equal(header.x, body.x)
  assert.equal(region.height, header.height + body.height)
  assert.equal(region.scrollLeft, 200)
  for (const strip of [header, body]) {
    const point = { x: region.x + 60, y: strip.y + 10 }, hit = hitTestDocumentTableTouch(projected, point)
    assert.equal(hit.cell.columnIndex, 2)
    assert.equal(hit.fragment.repeatedHeader, strip.repeatedHeader)
    assert.equal(hit.cell, projected.pageContent[strip.page].cells.find(cell => cell.cellId === hit.cell.cellId))
    assert.equal(hitTestDocumentTable(projected, region.x - 1, point.y), undefined)
    assert.equal(hitTestDocumentTableTouch(projected, { ...point, x: region.x + region.width + 1 }), undefined)
    const line = projected.lines.find(item => item.tableCellId === hit.cell.cellId && item.page === strip.page)
    const original = layout.lines.find(item => item.tableCellId === hit.cell.cellId && item.page === strip.page)
    assert.equal(line.glyphs[0].x, original.glyphs[0].x - 200)
    assert.equal(line, projected.pageContent[strip.page].lines.find(item => item.tableCellId === hit.cell.cellId))
    const caret = documentTableTouchCaret(projected, hit, point)
    if (strip.repeatedHeader) assert.equal(caret, undefined)
    else assert.equal(caret.cellBlockId, line.target.cellBlockId)
  }
  assert.equal(layout.lines.at(-1), projected.lines.at(-1))
  assert.equal(layout.tableFragments[0].x, projected.tableFragments[0].x + 200)
  assert.equal(projectDocumentTableViewports(layout, new Map()), layout)
})

test('wide table scrollbar keeps CSS sizing, wheel ownership and range reveal independent of document zoom', () => {
  const { regions, layout, viewport } = wideTableFixture(), region = [...regions.values()][0]
  const wheel = { deltaX: 50, deltaY: 90, shiftKey: false, ctrlKey: false, metaKey: false }
  assert.equal(documentTableWheelOffset(region, wheel, 2), undefined)
  assert.equal(documentTableWheelOffset(region, { ...wheel, shiftKey: true }, 2), 225)
  assert.equal(documentTableWheelOffset(region, { ...wheel, shiftKey: true, deltaX: 0 }, 2), region.maxScroll)
  assert.equal(documentTableWheelOffset(region, { ...wheel, shiftKey: true, metaKey: true }, 2), undefined)
  assert.equal(documentTableWheelOffset({ ...region, scrollLeft: 0 }, { ...wheel, deltaX: -100 }, 1), undefined)
  const bar = documentTableScrollbar(region, 2, true)
  assert.equal(bar.track.height, 5)
  assert.equal(bar.thumb.height, 4)
  assert.equal(documentTableScrollbarOffset(region, 0, bar.travel, bar.travel), region.maxScroll)
  assert.equal(documentTableRangeScroll(region, 0, 100), 0)
  assert.equal(documentTableRangeScroll(region, 400, 500), 240)
  assert.equal(documentTableDragOffset(region, { x: region.x + 8, y: region.y }, 2), 194)
  assert.equal(documentTableDragOffset(region, { x: region.x + region.width, y: region.y }, 1), 224)
  assert.equal(documentTableDragOffset(region, { x: region.x, y: region.y - 1 }, 1), undefined)
  const modern = [...documentTableViewports(layout, { ...viewport, zoom: 200 }, false, new Map()).values()][0]
  assert.equal(modern.width, 130)
  assert.equal(modern.x, 10)
})

test('table scrollbar captures one pointer, maps thumb travel, jumps by a window and releases on cancellation', () => {
  const { regions } = wideTableFixture(), region = { ...[...regions.values()][0], scrollLeft: 0 }
  let captured, writes = 0
  const element = { setPointerCapture(id) { captured = id }, hasPointerCapture: id => captured === id,
    releasePointerCapture() { captured = undefined } }
  const controller = createDocumentTableScrollController({ enabled: () => true, element: () => element, scale: () => 1,
    origin: () => ({ x: 0, y: 0 }), activeKey: () => region.key, regions: () => [region], point: e => e,
    offset(id, value) { assert.equal(id, 'table'); region.scrollLeft = value; writes++ }, draw() {} })
  const bar = documentTableScrollbar(region, 1, false)
  const event = { pointerId: 1, button: 0, x: bar.thumb.x + 5, y: bar.thumb.y + 2, preventDefault() {} }
  assert.equal(controller.down(event), true)
  assert.equal(captured, 1)
  assert.equal(controller.command().width, 8)
  controller.move({ ...event, pointerId: 2, x: event.x + 20 })
  assert.equal(writes, 0)
  controller.move({ ...event, x: event.x + bar.travel / 2 })
  assert.ok(Math.abs(region.scrollLeft - region.maxScroll / 2) < 1e-6)
  controller.end({ ...event, type: 'pointercancel' })
  assert.equal(captured, undefined)
  assert.equal(controller.command().width, 6)
  controller.down({ ...event, x: bar.track.x + bar.track.width - 1 })
  assert.equal(region.scrollLeft, region.maxScroll)
  assert.equal(controller.dragging, false)
})


test('text focus in a clipped column uses the source caret without moving a repeated header or ordinary text', () => {
  const { layout, projected, regions } = wideTableFixture()
  const original = layout.lines.find(item => item.tableCellId === 'table-cell-0-0' && !item.repeatedHeader)
  const replica = layout.lines.find(item => item.tableCellId === 'table-cell-0-0' && item.repeatedHeader)
  const focus = { ...original.target, offset: 0, pageAffinity: original.page }
  assert.equal(caretRect(projected, focus), undefined)
  const delta = documentTableCaretScroll(layout, regions, focus)
  assert.equal(delta.tableId, 'table')
  assert.ok(delta.value >= 0 && delta.value < 200)
  assert.equal(documentTableCaretScroll(layout, regions, { ...focus, pageAffinity: replica.page }), undefined)
  assert.equal(documentTableCaretScroll(layout, regions, { blockId: 'ordinary', offset: 0 }), undefined)
})

test('column reveal uses measured columns, honors leading inset and prunes offsets only after the final slice disappears', () => {
  const window = { tableId: 'wide', scrollLeft: 20, leading: 20, width: 100, maxScroll: 250 }
  const widths = [60, 70, 200]
  assert.equal(documentTableColumnScroll(window, widths, 1, 1), 50)
  assert.equal(documentTableColumnScroll(window, widths, 2, 2), 250)
  assert.equal(documentTableColumnScroll(window, widths, 2, 2, true), undefined)
  assert.equal(documentTableColumnScroll(window, widths, 1, 3), undefined)
  const offsets = new Map([['wide', 220], ['gone', 15]])
  const next = reconcileDocumentTableOffsets(offsets, [{ ...window, maxScroll: 140 }, { ...window, maxScroll: 180 }])
  assert.deepEqual([...next], [['wide', 180]])
  assert.equal(reconcileDocumentTableOffsets(next, [window]), next)
  assert.equal(reconcileDocumentTableOffsets(next, []).size, 0)
})

test('manual cursor failure on a replica clears structure and consumes the tap before the next cell', () => {
  const { model, layout, fragments } = touchPages(), head = fragments.find(item => item.repeatedHeader)
  const pageContent = layout.pageContent.map(content => ({ ...content, lines: content.lines.filter(line => line.tableCellId) }))
  const fixture = touchFixture(model, { ...layout, pageContent }), spot = { x: head.x + 45, y: head.y + 12 }
  assert.equal(fixture.tap(spot).tableSelection.kind, 'range')
  assert.equal(fixture.tap(spot).tableSelection.kind, 'cell')
  assert.equal(fixture.tap(spot).tableSelection, undefined)
  assert.deepEqual(fixture.log.at(-1), { unresolved: true })
  assert.equal(fixture.key, undefined)
  assert.equal(fixture.captured, undefined)
  const body = { x: spot.x, y: head.y + head.height + 12 }
  assert.equal(fixture.tap(body).tableSelection.kind, 'cell')
  assert.equal(fixture.tap(body).tableSelection, undefined)
  assert.equal(fixture.log.at(-1).editing, true)
})

test('mobile viewport inset selects the continuation once and supplies no phantom cell on later taps', () => {
  const { model, layout, viewport } = wideTableFixture()
  const windows = documentTableViewports(layout, { ...viewport, zoom: 200 }, false, new Map())
  const projected = projectDocumentTableViewports(layout, windows)
  const head = projected.tableFragments.find(fragment => fragment.repeatedHeader)
  const regions = [...windows.values()], region = regions.find(entry => entry.key === documentTableTouchKey(head))
  assert.ok(region.leading > 0)
  const point = { x: region.x + region.leading / 2, y: head.y + 10 }
  assert.equal(hitTestDocumentTableTouch(projected, point), undefined)
  assert.equal(documentTableTouchWindowAt(projected, point, regions), region)
  const synthetic = { sourceCapabilities: { firesTouchEvents: true } }
  assert.equal(documentTableTouchDoubleClick(synthetic, projected, point, regions), true)
  assert.equal(documentTableTouchDoubleClick({ pointerType: 'touch' }, projected, point, regions), true)
  assert.equal(documentTableTouchDoubleClick({ pointerType: 'mouse' }, projected, point, regions), false)
  assert.equal(documentTableTouchDoubleClick(synthetic, projected, point, []), false)
  const fixture = touchFixture(model, projected, regions)
  assert.equal(fixture.tap(point).tableSelection.pageAffinity, head.page)
  fixture.tap(point); fixture.tap(point)
  assert.equal(fixture.log.length, 1)
  assert.equal(fixture.key, region.key)
  assert.equal(fixture.tap({ ...point, x: head.x + 35 }).tableSelection.kind, 'cell')
  assert.equal(fixture.captured, undefined)
})

function nestedWindows() {
  const outer = tableBlock('outer', 1, 2), inner = tableBlock('inner', 1, 4)
  tableForBlock(outer).columnWidths = [280, 200]
  tableForBlock(outer).rows[0].cells[1].blocks = [inner]
  const model = documentWith([outer]), layout = layoutDocument(model, measurer)
  const viewport = { width: 300, height: 600, scrollLeft: 0, scrollTop: 0, zoom: 100 }
  const windows = offsets => documentTableViewports(layout, viewport, true, new Map(offsets))
  return { model, layout, windows }
}

test('a nested table keeps offscreen glyphs while parent and child scroll independently', () => {
  const { layout, windows } = nestedWindows(), original = layout.lines.find(line => line.target.cellBlockId === 'inner-p-0-3')
  assert.ok(original)
  const regions = windows([['outer', 220], ['inner', 208]]), child = [...regions.values()].find(region => region.tableId === 'inner')
  assert.equal(child.width, 192); assert.equal(child.scrollLeft, 208)
  const projected = projectDocumentTableViewports(layout, regions)
  const line = projected.lines.find(entry => entry.target.cellBlockId === original.target.cellBlockId)
  assert.equal(line.x, original.x - 428)
  assert.equal(line, projected.pageContent[line.page].lines.find(entry => entry.target.cellBlockId === original.target.cellBlockId))
  const point = { x: line.x + 4, y: line.y + line.height / 2 }
  assert.equal(hitTestDocumentTableTouch(projected, point).fragment.tableId, 'outer')
  assert.equal(hitTestDocumentTableTouch(projected, point, child.key).cell.columnIndex, 3)
  assert.equal(hitTestDocument(projected, point.x, point.y).cellBlockId, original.target.cellBlockId)
  const sibling = layout.cells.find(cell => cell.cellId === 'outer-cell-0-0')
  assert.equal(projected.cells.find(cell => cell.cellId === sibling.cellId).x, sibling.x - 220)
  assert.equal(layout.lines.find(line => line.target.cellBlockId === 'inner-p-0-3').x, original.x)
})

test('an initially hidden nested caret reveals the inner window and its ancestor in one pass', () => {
  const { layout, windows } = nestedWindows(), line = layout.lines.find(item => item.target.cellBlockId === 'inner-p-0-3')
  const focus = { ...line.target, offset: 1, pageAffinity: line.page }
  const before = windows([]), child = [...before.values()].find(region => region.tableId === 'inner')
  assert.equal(child.visible.width, 0); assert.equal(documentTableScrollbar(child, 1, false), undefined)
  const changes = documentTableCaretOffsets(layout, before, focus)
  assert.deepEqual(changes.map(change => change.tableId), ['inner', 'outer'])
  const after = windows(changes.map(change => [change.tableId, change.value]))
  const projected = projectDocumentTableViewports(layout, after), caret = caretRect(projected, focus)
  assert.ok(caret?.width > 0)
  assert.ok(caret.x + caret.width <= layout.pages[0].content.x + layout.pages[0].content.width + 1e-6)
  assert.deepEqual(documentTableCaretOffsets(layout, after, focus), [])
})


test('modern projected cells beyond the sheet of paper own their visible glyphs, taps and selection frame', () => {
  const { model, layout, viewport } = wideTableFixture()
  const canvas = { ...viewport, pageAlign: 'start', pagePaddingX: 0, width: 450 }
  const windows = documentTableViewports(layout, canvas, false, new Map())
  const view = projectDocumentTableViewports(layout, windows), first = view.tableFragments[0]
  const region = [...windows.values()].find(item => item.key === documentTableTouchKey(first))
  const point = { x: first.x + 330, y: first.y + 12 }
  assert.ok(point.x > layout.pages[0].x + layout.pages[0].width)
  assert.equal(hitTestDocumentTableTouch(layout, point), undefined)
  const hit = hitTestDocumentTableTouch(view, point)
  assert.equal(hit.cell.columnIndex, 3)
  assert.equal(documentTableTouchCaret(view, hit, point, true).cellBlockId, 'table-p-0-3')
  assert.equal(hitTestDocumentTableTouch(view, { ...point, x: region.x + region.width + 1 }), undefined)
  assert.equal(documentTableTouchWindowAt(view, { ...point, y: layout.pages[0].y - 1 }, windows.values()), undefined)
  const fixture = touchFixture(model, view, [...windows.values()])
  fixture.tap(point)
  const selection = fixture.tap(point)
  assert.equal(selection.tableSelection.range.startColumn, 3)
  const { commands } = sceneFromDocument(model, view, canvas, { selection, focused: false, caretVisible: false,
    composing: false, images: new Map(), tocPrimaryColor: '#336699', mobileFocusedTableId: 'table', mobileTableSliceKey: region.key })
  assert.ok(commands.some(cmd => cmd.kind === 'rect' && cmd.fill === 'rgba(51, 102, 153, 0.07)' && cmd.x > 300))
})

test('a modern leading inset extending past paper captures a table only, with no cell or neighboring page', () => {
  const { layout, viewport, model } = wideTableFixture()
  const windows = documentTableViewports(layout, { ...viewport, width: 600 }, false, new Map())
  const view = projectDocumentTableViewports(layout, windows), header = view.tableFragments.find(item => item.repeatedHeader)
  const regions = [...windows.values()], region = regions.find(item => item.key === documentTableTouchKey(header))
  const point = { x: region.x + 1, y: header.y + 8 }
  assert.ok(point.x < view.pages[header.page].x)
  assert.equal(hitTestDocumentTableTouch(view, point), undefined)
  assert.equal(documentTableTouchWindowAt(view, point, regions), region)
  const fixture = touchFixture(model, view, regions)
  assert.equal(fixture.tap(point).tableSelection.pageAffinity, header.page)
  fixture.tap(point)
  assert.equal(fixture.log.length, 1)
})


test('traditional table threshold counts the actual left offset and distinguishes a declared width from the grid', () => {
  const viewport = { width: 300, height: 600, zoom: 100, scrollLeft: 0, scrollTop: 0 }
  function regions(width, indent, declared, traditional = true) {
    const block = tableBlock('offset', 1, 2), table = tableForBlock(block)
    table.columnWidths = [width / 2, width / 2]
    table.style.indent = indent
    if (declared) table.style.width = width
    const layout = layoutDocument(documentWith([block]), measurer)
    return [...documentTableViewports(layout, viewport, traditional, new Map([['offset', 100]])).values()]
  }
  assert.equal(regions(260, 0, false).length, 0)
  assert.equal(regions(260, 12, false)[0].maxScroll, 12)
  assert.equal(regions(260, 12, false, false).length, 0)
  assert.equal(regions(275, 0, false)[0].scrollLeft, 15)
  assert.equal(regions(275, 0, true).length, 0)
  assert.equal(regions(300, 0, true)[0].width, 280)
  assert.equal(regions(300, 0, true)[0].scrollLeft, 20)
  assert.equal(regions(300, 0, true, false)[0].width, 260)
})

test('a cell uses remaining width after the nested indent even when the unindented table would fit', () => {
  const outer = tableBlock('outer', 1, 1), inner = tableBlock('nested', 1, 2)
  tableForBlock(outer).columnWidths = [208]
  tableForBlock(outer).rows[0].cells[0].blocks = [inner]
  tableForBlock(inner).style.indent = 15
  const layout = layoutDocument(documentWith([outer]), measurer)
  const viewport = { width: 600, height: 400, zoom: 100, scrollLeft: 0, scrollTop: 0 }
  for (const traditional of [true, false]) {
    const windows = documentTableViewports(layout, viewport, traditional, new Map())
    const [nested] = windows.values()
    assert.equal(nested.tableId, 'nested')
    assert.equal(nested.width, 185)
    assert.equal(nested.maxScroll, 15)
  }
})


test('scrollbar is reachable on the first move or press without selection and cancels on denied view', () => {
  const { regions } = wideTableFixture(), region = { ...[...regions.values()][0], scrollLeft: 0 }
  const bar = documentTableScrollbar(region, 1, false), writes = []
  let allowed = true, captured, stopped = 0
  const element = { setPointerCapture(id) { captured = id }, hasPointerCapture: id => id === captured,
    releasePointerCapture() { captured = undefined } }
  const controller = createDocumentTableScrollController({ enabled: () => true, element: () => element, scale: () => 1,
    origin: () => ({ x: 0, y: 0 }), activeKey: () => undefined, regions: () => [region], point: event => event,
    allowed: id => allowed && id === region.tableId, offset: (id, value) => writes.push([id, value]), draw() {} })
  const event = { x: bar.thumb.x + 8, y: bar.thumb.y + 2, pointerId: 7, button: 0, preventDefault() {}, stopPropagation() { stopped++ } }
  assert.equal(controller.command(), undefined)
  assert.equal(controller.move({ ...event, y: bar.track.y - 2 }), false)
  assert.equal(controller.command().width, 6)
  assert.equal(controller.move(event), true)
  assert.equal(controller.command().width, 8)
  controller.control(region.key)
  assert.equal(controller.command().width, 6)
  controller.control('missing-slice')
  assert.equal(controller.command(), undefined)
  controller.control(region.key)
  allowed = false
  assert.equal(controller.command(), undefined)
  allowed = true
  controller.leave()
  assert.equal(controller.command(), undefined)
  assert.equal(controller.down(event), true)
  assert.equal(captured, 7)
  assert.equal(stopped, 2)
  allowed = false
  controller.move({ ...event, x: event.x + 24 })
  assert.equal(captured, undefined)
  assert.equal(controller.dragging, false)
  assert.equal(controller.down(event), false)
  assert.equal(controller.wheel({ ...event, y: region.y + 5, deltaX: 24, deltaY: 0 }), false)
  assert.deepEqual(writes, [])
})


test('a nested last-column request exposes the visible interval through both windows in one publication', () => {
  const { layout, windows } = nestedWindows()
  const fragment = layout.tableFragments.find(item => item.tableId === 'inner')
  const before = windows([]), changes = documentTableColumnOffsets(fragment, before, 3, 3)
  assert.deepEqual(changes.map(change => change.tableId), ['inner', 'outer'])
  const after = windows(changes.map(change => [change.tableId, change.value]))
  const projected = projectDocumentTableViewports(layout, after)
  const last = projected.cells.find(cell => cell.tableId === 'inner' && cell.columnIndex === 3)
  assert.equal(last.clip.width, 100)
  assert.equal(hitTestDocumentTableTouch(projected, { x: last.x + 90, y: last.y + 10 }, documentTableTouchKey(fragment)).cell.cellId, last.cellId)
  assert.deepEqual(documentTableColumnOffsets(fragment, after, 3, 3), [])
  assert.equal(documentTableColumnOffsets(fragment, after, 0, 3, true), undefined)
  assert.equal(documentTableColumnOffsets(fragment, after, 3, 4), undefined)
  const back = documentTableColumnOffsets(fragment, after, 0, 0)
  assert.equal(back[0].value, 0)
  assert.equal([...before.values()].every(region => region.scrollLeft === 0), true)
})


test('drag edge follows a partially exposed inner table and stops on either limit or vertical exit', () => {
  const { windows } = nestedWindows(), regions = windows([['outer', 130], ['inner', 80]])
  const child = [...regions.values()].find(item => item.tableId === 'inner'), bounds = child.visible
  assert.ok(bounds.width < child.width && bounds.width > 64)
  const point = { x: bounds.x + bounds.width, y: bounds.y + bounds.height / 2 }
  assert.equal(documentTableDragOffset(child, point, 1), 104)
  assert.equal(documentTableDragOffset(child, { ...point, x: bounds.x }, 1), 56)
  assert.equal(documentTableDragOffset(child, { ...point, y: bounds.y - 1 }, 1), undefined)
  assert.equal(documentTableDragOffset({ ...child, scrollLeft: child.maxScroll }, point, 1), undefined)
  assert.equal(documentTableDragOffset({ ...child, scrollLeft: 0 }, { ...point, x: bounds.x }, 1), undefined)
  assert.equal(documentTableDragOffset({ ...child, visible: { ...bounds, width: 0 } }, point, 1), undefined)
})


test('overlapping same-depth tables use desktop last and mobile first skeleton order, retaining the drag owner', () => {
  const first = tableBlock('back', 1, 1), second = tableBlock('front', 1, 1)
  for (const [block, width] of [[first, 75], [second, 175]]) {
    const table = tableForBlock(block)
    table.columnWidths = [width]
    table.style.positioning = { horizontal: { anchor: 'page', offset: 40 }, vertical: { anchor: 'page', offset: 30 },
      distances: { left: 0, top: 0, right: 0, bottom: 0 }, allowOverlap: true }
  }
  const layout = layoutDocument(documentWith([first, second]), measurer)
  const point = { x: layout.pages[0].x + 50, y: layout.pages[0].y + 40 }
  assert.equal(hitTestDocumentTable(layout, point.x, point.y).fragment.tableId, 'front')
  assert.equal(hitTestDocumentTable(layout, point.x, point.y, 'back').fragment.tableId, 'back')
  assert.equal(hitTestDocumentTableTouch(layout, point).fragment.tableId, 'back')
  const front = layout.tableFragments.find(item => item.tableId === 'front')
  assert.equal(hitTestDocumentTableTouch(layout, point, documentTableTouchKey(front)).fragment.tableId, 'front')
  const reversed = { ...layout, tableFragments: [...layout.tableFragments].reverse() }
  assert.equal(hitTestDocumentTable(reversed, point.x, point.y).fragment.tableId, 'back')
  assert.equal(hitTestDocumentTableTouch(reversed, point).fragment.tableId, 'front')
})

test('mobile viewport insets own overlapping content in physical order, including non-scrolling neighbors', () => {
  const { model, layout, viewport } = wideTableFixture()
  const regions = documentTableViewports(layout, { ...viewport, pageAlign: 'start', pagePaddingX: 10, width: 450 }, false, new Map())
  const view = projectDocumentTableViewports(layout, regions), head = view.tableFragments[0]
  const region = [...regions.values()].find(item => item.key === documentTableTouchKey(head))
  assert.ok(region.leading > 0)
  const point = { x: region.x + region.leading / 2, y: head.y + 10 }
  const other = { ...head, tableId: 'under', x: point.x - 5, width: 40, columnWidths: [40], clip: undefined }
  const cell = { ...view.cells[0], tableId: 'under', cellId: 'under-cell', x: other.x, y: head.y, height: head.height,
    width: 40, clip: undefined, row: head.rows[0].row, columnIndex: 0 }
  const overlap = { ...view, tableFragments: [head, other, ...view.tableFragments.slice(1)], cells: [...view.cells, cell],
    pageContent: view.pageContent.map((page, index) => index === head.page ? { ...page, cells: [...page.cells, cell] } : page) }
  const windows = [...regions.values()]
  assert.equal(hitTestDocumentTableTouch(overlap, point)?.fragment.tableId, 'under')
  assert.equal(documentTableTouchWindowAt(overlap, point, windows), region)
  const fixture = touchFixture(model, overlap, windows)
  assert.equal(fixture.tap(point).tableSelection.tableId, head.tableId)
  fixture.tap(point)
  assert.equal(fixture.log.length, 1)
  assert.equal(documentTableTouchWindowAt({ ...overlap, tableFragments: [other, head] }, point, windows), undefined)
})

test('a narrow inner table reveals columns through its ancestor without acquiring a scrollbar', () => {
  const outer = tableBlock('owner', 1, 2), child = tableBlock('narrow', 1, 2)
  tableForBlock(outer).columnWidths = [330, 200]
  tableForBlock(child).columnWidths = [55, 55]
  tableForBlock(outer).rows[0].cells[1].blocks = [child]
  const layout = layoutDocument(documentWith([outer]), measurer)
  const viewport = { width: 300, height: 600, scrollLeft: 0, scrollTop: 0, zoom: 100 }
  const regions = documentTableViewports(layout, viewport, true, new Map())
  assert.equal([...regions.values()].some(item => item.tableId === 'narrow'), false)
  const target = documentTableColumnTarget(layout.tableFragments, regions, 'narrow')
  assert.equal(target.tableId, 'narrow')
  const changes = documentTableColumnOffsets(target, regions, 1, 1)
  assert.deepEqual(changes.map(change => change.tableId), ['owner'])
  const after = documentTableViewports(layout, viewport, true, new Map(changes.map(change => [change.tableId, change.value])))
  assert.deepEqual(documentTableColumnOffsets(target, after, 1, 1), [])
  assert.equal(documentTableColumnTarget(layout.tableFragments, new Map(), 'narrow'), undefined)
})

test('mobile table editing permission applies before capture and is rechecked before release', () => {
  const { model, layout } = wideTableFixture()
  let readOnly = true
  const fixture = touchFixture(model, layout, [], () => ({ documentId: model.id, userId: 'local', readOnly }))
  const cell = layout.cells[0], point = { x: cell.x + 10, y: cell.y + 10 }
  assert.equal(fixture.down(point), false)
  assert.equal(fixture.captured, undefined)
  readOnly = false
  fixture.tap(point)
  assert.ok(fixture.key)
  assert.equal(fixture.down(point), true)
  readOnly = true
  fixture.up(point)
  assert.equal(fixture.log.length, 1)
  assert.equal(fixture.key, undefined)
  assert.equal(fixture.captured, undefined)
})

test('floating popup compares free space after the table gap and both popup offsets', () => {
  const popup = { width: 96, height: 32 }, viewport = { width: 220, height: 180 }
  const place = y => documentTableFloatingPosition({ x: 50, y, width: 60, height: 20 }, popup, viewport)
  assert.deepEqual(place(30), { left: 32, top: 58 })
  assert.deepEqual(place(90), { left: 32, top: 30 })
  assert.deepEqual(place(89), { left: 32, top: 117 })
})

test('a partial selection on a continuation cannot anchor a floating popup without both physical rows', () => {
  const strip = { tableId: 't', page: 2, x: 20, y: 60, width: 100, height: 40, columnWidths: [100],
    rows: [{ row: 0, y: 60, height: 20 }, { row: 5, y: 80, height: 20 }] }
  const view = { tableId: 't', kind: 'range', pageAffinity: 2, range: { startRow: 4, endRow: 5, startColumn: 0, endColumn: 0 } }
  const viewport = { x: 0, y: 0, width: 150, height: 200 }
  assert.equal(documentTableFloatingAnchor([strip], view, viewport), undefined)
  assert.deepEqual(documentTableFloatingAnchor([strip], { ...view, range: { ...view.range, startRow: 0 } }, viewport),
    { x: 20, y: 60, width: 100, height: 40 })
})


test('keyboard focus requires a visible owner, axis selection keeps its physical page and host', () => {
  const selection = { tableSelection: { tableId: 't', pageAffinity: 1, kind: 'column',
    range: { startRow: 0, endRow: 8, startColumn: 2, endColumn: 2 } } }
  const repeated = { tableId: 't', page: 1, row: 0, columnIndex: 2, x: 120, y: 0, width: 60, height: 20, repeatedHeader: true }
  const local = { ...repeated, repeatedHeader: false, row: 4, y: 20 }
  const owner = { ...local, page: 2, row: 7, rowSpan: 2, columnIndex: 1, colSpan: 2 }
  const focus = { row: 8, column: 2 }
  assert.equal(documentTableSelectionFocusCell({ cells: [repeated, owner, local] }, selection), local)
  assert.equal(documentTableSelectionFocusCell({ cells: [local, owner] }, selection, focus), owner)
  const hidden = { ...owner, clip: { x: 0, y: 0, width: 50, height: 80 } }
  assert.equal(documentTableSelectionFocusCell({ cells: [local, hidden] }, selection, focus), undefined)
  const active = { tableId: 't', depth: 0, page: 1, host: { kind: 'story', sectionId: 's', story: 'defaultHeader' } }
  const storyCell = { ...local, host: { ...active.host } }
  assert.equal(documentTableSelectionFocusCell({ cells: [local, storyCell] }, selection, undefined, active), storyCell)
  assert.equal(documentTableSelectionFocusCell({ cells: [storyCell] }, selection, undefined, { ...active, tableId: 'other' }), undefined)
})


test('desktop corner and first tap share physical rows while a column still spans all source rows', () => {
  const { model, fragments, select } = touchPages()
  const header = fragments.find(item => item.repeatedHeader)
  const active = desktopControlSlices(fragments).find(item => item.page === header.page)
  const corner = documentTableSliceSelection(model, active, {})
  assert.deepEqual(corner, select(header))
  const local = documentTableDesktopSelectionSlices(fragments, corner.tableSelection)
  assert.equal(local.length, 1)
  assert.equal(local[0].page, header.page)
  assert.equal(local[0].rows[0].row, 0)
  assert.equal(local[0].rows.at(-1).row, corner.tableSelection.range.endRow)
  const column = documentTableAxisSelection(model, 'table', 'column', 0, header.page, corner)
  assert.equal(column.tableSelection.range.endRow, 11)
  assert.equal(documentTableDesktopSelectionSlices(fragments, column.tableSelection).length, desktopControlSlices(fragments).length)
})


test('a desktop repeated row in the second column owns the active frame without changing the model selection', () => {
  const { fragments, select } = touchPages()
  const head = fragments.find(item => item.repeatedHeader)
  const duplicate = { ...head, column: 12, x: head.x + head.width + 40 }
  const selection = select(head).tableSelection
  const view = { ...selection, kind: 'row', range: { ...selection.range, endRow: 0 } }
  const active = documentTableDesktopSelectionSlices([head, duplicate], view, documentTableTouchKey(duplicate))
  assert.deepEqual(active, [duplicate])
  assert.deepEqual(documentTableDesktopSelectionSlices([head], view, documentTableTouchKey(duplicate)), [head])
  assert.equal(view.pageAffinity, head.page)
})


test('keyboard follows the clicked repeated strip until the next logical row leaves its column', () => {
  const first = { tableId: 'table', depth: 0, page: 1, column: 0, repeatedHeader: true, x: 20, y: 30, width: 40, height: 20,
    rows: [{ row: 0, y: 30, height: 20 }] }
  const second = { ...first, x: 110, column: 1 }
  const next = { ...first, page: 2, repeatedHeader: false, rows: [{ row: 6, y: 30, height: 20 }] }
  const cell = { row: 0, columnIndex: 1, x: 20, y: 30, width: 40, height: 20 }
  const layout = { tableFragments: [first, second, next], cells: [{ ...first, ...cell }, { ...second, ...cell, x: 110 }, { ...next, ...cell, row: 6 }] }
  const selection = { tableSelection: { tableId: 'table', pageAffinity: 1, kind: 'range',
    range: { startRow: 0, endRow: 6, startColumn: 1, endColumn: 1 } } }
  assert.equal(documentTableKeyboardDestination(layout, selection, { row: 0, column: 1 }, second).fragment, second)
  assert.equal(documentTableKeyboardDestination(layout, selection, { row: 6, column: 1 }, second).fragment, next)
  assert.equal(documentTableKeyboardDestination(layout, selection, { row: 5, column: 1 }, second), undefined)
})

function mergedHeaderFixture() {
  const block = tableBlock('axis-table', 3, 3), table = tableForBlock(block)
  Object.assign(table.rows[0].cells[0], { rowSpan: 2, colSpan: 2 })
  table.rows[0].cells.splice(1, 1)
  table.rows[1].cells.splice(0, 2)
  const model = documentWith([block, paragraph('tail', 'tail')])
  const point = { blockId: 'tail', offset: 0 }
  return { model, select: axis => documentTableAxisSelection(model, block.id, axis, 1, 0, { anchor: point, focus: point }) }
}

for (const axis of ['row', 'column']) test(`covered ${axis} header keeps only the selected slots through deletion`, () => {
  const { model, select } = mergedHeaderFixture(), selection = select(axis), row = axis === 'row'
  const range = row ? { startRow: 1, endRow: 1, startColumn: 0, endColumn: 2 }
    : { startRow: 0, endRow: 2, startColumn: 1, endColumn: 1 }
  assert.deepEqual(selection.tableSelection.range, range)
  const context = readAxisSelection(model, selection)
  for (const key of Object.keys(range)) assert.equal(context[key], range[key])
  assert.deepEqual(axisTextTargets(model, selection.tableSelection).map(t => t.cellBlockId),
    ['axis-table-p-0-0', row ? 'axis-table-p-1-2' : 'axis-table-p-2-1'])
  assert.equal(axisContextContains(selection.tableSelection, { fragment: { tableId: 'axis-table' }, cell: { row: 0, columnIndex: 0 } }), false)
  assert.equal(documentTableHeaderContextSelection(model, 'axis-table', axis, 1, 0, selection), selection)
  const ordinary = makeAxisView(model, 'axis-table', range, 'range')
  assert.deepEqual(ordinary.tableSelection.range, { ...range, startRow: 0, startColumn: 0 })
  const next = runAxisCommand(model, selection, { id: row ? 'doc.command.table-delete-rows' : 'doc.command.table-delete-columns' })
  const table = tableForBlock(model.blocks[0]), owner = table.rows[0].cells[0]
  assert.equal(next.tableSelection.kind, axis)
  assert.deepEqual(next.tableSelection.range, range)
  assert.equal(next.tableSelection.pageAffinity, undefined)
  assert.equal(table.rows.length, row ? 2 : 3)
  assert.equal(table.columnWidths.length, row ? 3 : 2)
  assert.equal(owner.rowSpan, row ? 1 : 2)
  assert.equal(owner.colSpan, row ? 2 : 1)
  assert.equal(runText(owner.blocks[0].runs), 'Row0Col0')
})

test('covered column follows insert and delete even when its owner starts in another column', () => {
  const { model, select } = mergedHeaderFixture()
  const inserted = runAxisCommand(model, select('column'), { id: 'doc.command.table-insert-column', position: 'before', column: 0 })
  assert.deepEqual(inserted.tableSelection.range, { startRow: 0, endRow: 2, startColumn: 2, endColumn: 2 })
  assert.equal(inserted.tableSelection.pageAffinity, undefined)
  const deleted = runAxisCommand(model, inserted, { id: 'doc.command.table-delete-columns',
    range: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 0 } })
  assert.deepEqual(deleted.tableSelection.range, { startRow: 0, endRow: 2, startColumn: 1, endColumn: 1 })
})

test('axis format affects intersecting owners without painting the other row of a merged rectangle', () => {
  const { model, select } = mergedHeaderFixture(), initial = select('row')
  const fill = { id: 'doc.command.table-set-background', color: '#123456' }
  const next = runAxisCommand(model, initial, fill)
  const aligned = runAxisCommand(model, next, { id: 'doc.command.table-set-vertical-align', value: 'bottom' })
  assert.deepEqual(aligned.tableSelection, initial.tableSelection)
  const table = tableForBlock(model.blocks[0])
  for (const cell of [table.rows[0].cells[0], table.rows[1].cells[0]]) {
    assert.equal(cell.style.fill, fill.color)
    assert.equal(cell.style.verticalAlign, 'bottom')
  }
  assert.notEqual(table.rows[0].cells[1].style.fill, fill.color)
  assert.notEqual(table.rows[0].cells[1].style.verticalAlign, 'bottom')
})

test('axis border patches leave the far side of a merge alone and protect replacement neighbours', () => {
  const { model, select } = mergedHeaderFixture(), selection = select('row')
  const owner = tableForBlock(model.blocks[0]).rows[0].cells[0]
  const top = { color: '#123456', width: 4, style: 'dash' }
  owner.style.borders = { top }
  const next = runAxisCommand(model, selection, { id: 'doc.command.table-set-border-width', width: 2 })
  const borders = tableForBlock(model.blocks[0]).rows[0].cells[0].style.borders
  assert.deepEqual(borders.top, top)
  assert.equal(borders.bottom.width, 2)
  model.permissionRules = [{ id: 'protect-adjacent', scope: 'paragraph', targetId: 'axis-table-p-2-2',
    action: 'edit', effect: 'deny', userIds: ['local-user'] }]
  const replace = { id: 'doc.command.table-set-border', preset: 'top', replacePreset: true }
  assert.equal(axisCommandState(model, next, replace).available, false)
  const before = copy(model)
  assert.throws(() => runAxisCommand(model, next, replace), /permission denied/)
  assert.deepEqual(model, before)
})

test('mobile corner capture measures against original endpoints in a scrolled repeat slice', () => {
  const window = { x: 20, y: 0, width: 90, height: 200 }
  const fragment = { tableId: 'repeat', x: 9, y: 40, width: 130, height: 60, page: 1, columnWidths: [50, 80],
    tableViewportBounds: window, clip: { ...window, y: 40, height: 60 },
    rows: [{ row: 0, y: 40, height: 20 }, { row: 7, y: 60, height: 40 }] }
  const view = { tableId: 'repeat', kind: 'range', pageAffinity: 1, range: { startRow: 0, endRow: 7, startColumn: 0, endColumn: 1 } }
  const pages = [window, window], start = { x: 20, y: 40 }
  assert.deepEqual(documentTableSelectionFrame(fragment, view, window).handles, [])
  assert.equal(documentTableCornerAt([fragment], view, window, start, 2, pages), 'start')
  assert.equal(documentTableCornerAt([fragment], view, window, { x: 20.1, y: 40 }, 2, pages), undefined)
  assert.equal(documentTableCornerAt([fragment], view, window, { x: 110, y: 100 }, 1, pages), undefined)
  assert.equal(documentTableCornerAt([fragment], view, window, start, 1, [window, { ...window, isParityBlank: true }]), undefined)
  assert.equal(documentTableCornerAt([fragment], { ...view, range: { ...view.range, endRow: 6 } }, window, start, 1, pages), undefined)
})

test('a stationary tap on an empty part of the mobile handle leaves the same-cell edit sequence intact', () => {
  const model = documentWith([tableBlock('handle', 2, 2)]), layout = layoutDocument(model, measurer)
  const fixture = touchFixture(model, layout), cell = layout.cells[0]
  const text = { x: cell.x + 38, y: cell.y + 10 }, outside = { x: cell.x - 5, y: cell.y + 1 }
  fixture.tap(text)
  assert.equal(fixture.tap(text).tableSelection.kind, 'cell')
  assert.equal(hitTestDocumentTableTouch(layout, outside), undefined)
  assert.equal(fixture.down(outside), true)
  fixture.up(outside)
  assert.equal(fixture.log.length, 2)
  assert.equal(fixture.tap(text).tableSelection, undefined)
  assert.equal(fixture.log.at(-1).editing, true)
  assert.equal(fixture.log.at(-1).value.focus.cellBlockId, 'handle-p-0-0')
  assert.equal(fixture.captured, undefined)
})

test('dragging an empty part of the mobile handle consumes the pending edit tap', () => {
  const model = documentWith([tableBlock('handle', 2, 2)]), layout = layoutDocument(model, measurer)
  const fixture = touchFixture(model, layout), cell = layout.cells[0]
  const text = { x: cell.x + 38, y: cell.y + 10 }, outside = { x: cell.x - 5, y: cell.y + 1 }
  fixture.tap(text); fixture.tap(text)
  assert.equal(fixture.down(outside), true)
  const dragged = { ...outside, y: outside.y + 14 }
  fixture.move(dragged); fixture.up(dragged)
  assert.equal(fixture.tap(text).tableSelection.kind, 'cell')
  assert.equal(fixture.log.at(-1).editing, false)
})

test('merge and split actions use the top-left owner, including a covered start slot', () => {
  const { model, select } = mergedHeaderFixture(), table = tableForBlock(model.blocks[0])
  table.rows[2].cells[0].colSpan = 2
  table.rows[2].cells.splice(1, 1)
  const selection = select('column'), context = readAxisSelection(model, selection)
  const merge = { id: 'doc.command.table-merge-cells' }, split = { id: 'doc.command.table-unmerge-cells' }
  assert.equal(context.canMergeCells, false)
  assert.equal(context.canUnmergeCells, true)
  assert.equal(axisCommandState(model, selection, merge).available, false)
  assert.equal(axisCommandState(model, selection, split).available, true)
  const before = copy(model)
  assert.throws(() => runAxisCommand(model, selection, merge))
  assert.deepEqual(model, before)
  const next = runAxisCommand(model, selection, split)
  assert.equal(next.tableSelection.kind, 'range')
  assert.deepEqual(next.tableSelection.range, { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 })
  assert.equal(tableForBlock(model.blocks[0]).rows[2].cells[0].colSpan, 2)
  const merged = runAxisCommand(model, next, merge)
  assert.equal(merged.tableSelection.kind, 'cell')
  assert.deepEqual(merged.tableSelection.range, next.tableSelection.range)
})

test('a later merge cannot enable split for an ordinary top-left slot', () => {
  const model = documentWith([tableBlock('mixed', 2, 3)])
  const table = tableForBlock(model.blocks[0])
  table.rows[0].cells[1].colSpan = 2
  table.rows[0].cells.pop()
  const selection = makeAxisView(model, 'mixed', { startRow: 0, endRow: 0, startColumn: 0, endColumn: 2 }, 'row')
  const state = readAxisSelection(model, selection)
  assert.equal(state.canMergeCells, false)
  assert.equal(state.canUnmergeCells, false)
  const split = { id: 'doc.command.table-unmerge-cells' }
  assert.equal(axisCommandState(model, selection, split).available, false)
  assert.throws(() => runAxisCommand(model, selection, split))
  assert.equal(tableForBlock(model.blocks[0]).rows[0].cells[1].colSpan, 2)
})

test('merge then split restores original cell identities and live edited paragraphs in row order', () => {
  const model = documentWith([tableBlock('parts', 2, 3)])
  const table = tableForBlock(model.blocks[0])
  table.rows[1].cells[1].blocks.push(paragraph('extra', 'old'))
  const selection = makeAxisView(model, 'parts', { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 })
  const merged = runAxisCommand(model, selection, { id: 'doc.command.table-merge-cells' })
  const anchor = tableForBlock(model.blocks[0]).rows[0].cells[0]
  assert.deepEqual(anchor.blocks.map(block => block.id), ['parts-p-0-0', 'parts-p-0-1', 'parts-p-1-0', 'parts-p-1-1', 'extra'])
  anchor.blocks.at(-1).runs[0].text = 'live'
  runAxisCommand(model, merged, { id: 'doc.command.table-unmerge-cells' })
  const rows = tableForBlock(model.blocks[0]).rows
  assert.deepEqual(rows.map(row => row.cells.map(cell => cell.id)), [
    ['parts-cell-0-0', 'parts-cell-0-1', 'parts-cell-0-2'], ['parts-cell-1-0', 'parts-cell-1-1', 'parts-cell-1-2']])
  assert.deepEqual(rows[1].cells[1].blocks.map(block => runText(block.runs)), ['Row1Col1', 'live'])
  assert.ok(rows.every(row => row.cells.every(cell => cell.mergeOrigin === undefined)))
})

test('split after replacing merged paragraphs never resurrects discarded blocks', () => {
  const model = documentWith([tableBlock('parts', 1, 2)])
  const merged = runAxisCommand(model, makeAxisView(model, 'parts', { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 }),
    { id: 'doc.command.table-merge-cells' })
  tableForBlock(model.blocks[0]).rows[0].cells[0].blocks = [paragraph('replacement', 'current')]
  const result = runAxisCommand(model, merged, { id: 'doc.command.table-unmerge-cells' })
  assert.equal(result.tableSelection.kind, 'table')
  const cells = tableForBlock(model.blocks[0]).rows[0].cells
  assert.deepEqual(cells.map(cell => cell.blocks.map(block => runText(block.runs))), [['current'], ['']])
  assert.equal(cells[0].blocks[0].id, 'replacement')
})

for (const axis of ['row', 'column']) test(`deleting the last selected ${axis} falls back to its predecessor`, () => {
  const model = documentWith([tableBlock('last', 4, 4)])
  const range = axis === 'row' ? { startRow: 2, endRow: 3, startColumn: 0, endColumn: 3 }
    : { startRow: 0, endRow: 3, startColumn: 2, endColumn: 3 }
  const selection = makeAxisView(model, 'last', range, axis, 3)
  const next = runAxisCommand(model, selection, { id: `doc.command.table-delete-${axis}s` })
  assert.deepEqual(next.tableSelection, { tableId: 'last', kind: axis, range: axis === 'row'
    ? { startRow: 1, endRow: 1, startColumn: 0, endColumn: 3 } : { startRow: 0, endRow: 3, startColumn: 1, endColumn: 1 } })
  assert.equal(next.anchor.cellBlockId, axis === 'row' ? 'last-p-1-0' : 'last-p-0-1')
})

for (const axis of ['row', 'column']) test(`deleting the first ${axis} of a local merge promotes the first surviving cell and its live paragraphs`, () => {
  const model = documentWith([tableBlock('trim', 3, 3)])
  const range = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 }
  const merged = runAxisCommand(model, makeAxisView(model, 'trim', range), { id: 'doc.command.table-merge-cells' })
  const selected = documentTableAxisSelection(model, 'trim', axis, 0, 0, merged)
  const next = runAxisCommand(model, selected, { id: `doc.command.table-delete-${axis}s` })
  const owner = tableForBlock(model.blocks[0]).rows[0].cells[0]
  assert.equal(owner.id, axis === 'row' ? 'trim-cell-1-0' : 'trim-cell-0-1')
  assert.deepEqual(owner.blocks.map(block => block.id), [axis === 'row' ? 'trim-p-1-0' : 'trim-p-0-1', 'trim-p-1-1'])
  runAxisCommand(model, next, { id: 'doc.command.table-unmerge-cells' })
  const rows = tableForBlock(model.blocks[0]).rows
  const last = axis === 'row' ? rows[0].cells[1] : rows[1].cells[0]
  assert.equal(last.id, 'trim-cell-1-1')
  assert.equal(last.blocks[0].id, 'trim-p-1-1')
})

test('modern column insertion grows from the previous slot while traditional layout preserves total width', () => {
  for (const modern of [true, false]) {
    const model = documentWith([tableBlock('insert', 2, 3)]), table = tableForBlock(model.blocks[0])
    model.metadata = { documentStyle: { documentFlavor: modern ? 2 : 1 } }
    table.style.width = 300
    table.columnWidths = [60, 90, 150]
    const selection = makeAxisView(model, 'insert', { startRow: 0, endRow: 1, startColumn: 1, endColumn: 2 }, 'column')
    const result = runAxisCommand(model, selection, { id: 'doc.command.table-insert-column', position: 'before' })
    const updated = tableForBlock(model.blocks[0])
    assert.equal(updated.style.width, modern ? 420 : 300)
    assert.deepEqual(updated.columnWidths, modern ? [60, 60, 60, 90, 150] : [37.5, 56.25, 56.25, 56.25, 93.75])
    assert.deepEqual(result.tableSelection.range, { startRow: 0, endRow: 1, startColumn: 3, endColumn: 4 })
    if (modern) {
      runAxisCommand(model, result, { id: 'doc.command.table-insert-column', position: 'before', column: 0, count: 1 })
      assert.deepEqual(tableForBlock(model.blocks[0]).columnWidths, [100, 60, 60, 60, 90, 150])
    }
  }
})

test('multi-row command defaults to selection size while an explicit seam insertion adds only one row', () => {
  const model = documentWith([tableBlock('insert', 4, 2)])
  const initial = makeAxisView(model, 'insert', { startRow: 1, endRow: 2, startColumn: 0, endColumn: 1 }, 'row')
  const next = runAxisCommand(model, initial, { id: 'doc.command.table-insert-row', position: 'before' })
  assert.equal(tableForBlock(model.blocks[0]).rows.length, 6)
  assert.deepEqual(next.tableSelection.range, { startRow: 3, endRow: 4, startColumn: 0, endColumn: 1 })
  runAxisCommand(model, next, { id: 'doc.command.table-insert-row', position: 'before', row: 1, count: 1 })
  assert.equal(tableForBlock(model.blocks[0]).rows.length, 7)
})

test('inserting inside a local merge preserves the four original corners and splits into editable blank slots', () => {
  const model = documentWith([tableBlock('stretch', 2, 2)])
  const range = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 }
  const merged = runAxisCommand(model, makeAxisView(model, 'stretch', range), { id: 'doc.command.table-merge-cells' })
  const rows = runAxisCommand(model, merged, { id: 'doc.command.table-insert-row', position: 'before', row: 1, count: 1 })
  const columns = runAxisCommand(model, rows, { id: 'doc.command.table-insert-column', position: 'before', column: 1, count: 1 })
  assert.equal(tableForBlock(model.blocks[0]).rows[0].cells[0].blocks.length, 4)
  runAxisCommand(model, columns, { id: 'doc.command.table-unmerge-cells' })
  const table = tableForBlock(model.blocks[0])
  assert.deepEqual(table.rows.map(row => row.cells.map(cell => runText(cell.blocks[0].runs))),
    [['Row0Col0', '', 'Row0Col1'], ['', '', ''], ['Row1Col0', '', 'Row1Col1']])
  assert.equal(new Set(table.rows.flatMap(row => row.cells.map(cell => cell.id))).size, 9)
  assert.equal(table.rows[2].cells[2].id, 'stretch-cell-1-1')
})

for (const axis of ['row', 'column']) test(`partial ${axis} deletion protects locked paragraphs inside covered slots`, () => {
  const model = documentWith([tableBlock('locked', 3, 3)])
  const range = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 }
  const merged = runAxisCommand(model, makeAxisView(model, 'locked', range), { id: 'doc.command.table-merge-cells' })
  model.contentControls = [{ id: 'protected', type: 'text', blockId: 'locked-p-1-1', startOffset: 0, endOffset: 2, lock: 'sdtLocked' }]
  const command = { id: `doc.command.table-delete-${axis}s` }
  const covered = documentTableAxisSelection(model, 'locked', axis, 1, 1, merged)
  const before = copy(model)
  assert.equal(axisCommandState(model, covered, command).available, false)
  assert.throws(() => runAxisCommand(model, covered, command), /锁定内容控件/)
  assert.deepEqual(model, before)
  const first = documentTableAxisSelection(model, 'locked', axis, 0, 0, merged)
  runAxisCommand(model, first, command)
  assert.equal(model.contentControls[0].blockId, 'locked-p-1-1')
  assert.equal(tableForBlock(model.blocks[0]).rows[0].cells[0].blocks.at(-1).id, 'locked-p-1-1')
})

function typedSortFixture(type, values) {
  const model = documentWith([tableBlock('sort', values.length, 2)])
  const table = tableForBlock(model.blocks[0])
  table.columnTypes = { 1: { type } }
  table.rowStyles = values.map((_, index) => ({ height: 30 + index }))
  values.forEach((value, index) => { table.rows[index].cells[1].blocks = [paragraph(`sort-p-${index}-1`, value)] })
  const selection = makeAxisView(model, 'sort', { startRow: 0, endRow: values.length - 1, startColumn: 1, endColumn: 1 }, 'column')
  return { model, selection }
}

for (const [type, values, direction, order] of [
  ['number', ['bad', '2', ' ', '-1', '002', 'NaN'], 'ascending', [3, 2, 1, 4, 0, 5]],
  ['number', ['bad', '2', ' ', '-1', '002', 'NaN'], 'descending', [0, 5, 1, 4, 2, 3]],
  ['date', ['2020-02-01', 'bad', 'January 1, 2020', ''], 'ascending', [2, 0, 1, 3]],
  ['checkbox', ['✓', ' CHECKED ', 'Yes', '☑', '1', 'true', '0'], 'descending', [1, 2, 4, 5, 0, 3, 6]],
  ['text', ['a2', ' a10 ', 'a1', 'a2'], 'ascending', [2, 1, 0, 3]],
]) test(`typed table sort preserves equal rows and style identities for ${type} ${direction}`, () => {
  const { model, selection } = typedSortFixture(type, values)
  runAxisCommand(model, selection, { id: 'doc.command.table-sort', direction, locale: 'en' })
  const table = tableForBlock(model.blocks[0])
  assert.deepEqual(table.rows.map(row => row.id), order.map(index => `sort-row-${index}`))
  assert.deepEqual(table.rowStyles.map(style => style.height), order.map(index => 30 + index))
})

for (const axis of ['row', 'column']) test(`sort preflight rejects local ${axis} merges even outside the active column`, () => {
  const { model } = typedSortFixture('text', ['Z', 'B', 'A'])
  const range = { startRow: 0, endRow: axis === 'row' ? 1 : 0, startColumn: 0, endColumn: axis === 'column' ? 1 : 0 }
  const merged = runAxisCommand(model, makeAxisView(model, 'sort', range), { id: 'doc.command.table-merge-cells' })
  const before = copy(model), sort = { id: 'doc.command.table-sort', column: 1, direction: 'ascending' }
  assert.equal(axisCommandState(model, merged, sort).available, false)
  assert.throws(() => runAxisCommand(model, merged, sort))
  assert.deepEqual(model, before)
})

test('a title above an existing horizontal merge can split into editable cells without pinning an unpinned table', () => {
  const model = documentWith([tableBlock('title', 3, 3)])
  const merge = { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 }
  const merged = runAxisCommand(model, makeAxisView(model, 'title', merge), { id: 'doc.command.table-merge-cells' })
  const selection = runAxisCommand(model, merged, { id: 'doc.command.table-insert-title-row', text: 'Report' })
  const table = tableForBlock(model.blocks[0])
  assert.equal(table.titleRow, true)
  assert.equal(table.headerRowCount, 0)
  assert.equal(table.rows[0].cells[0].colSpan, 3)
  assert.equal(table.rows[1].cells[0].colSpan, 2)
  runAxisCommand(model, selection, { id: 'doc.command.table-unmerge-cells', range: { ...merge, endColumn: 2 } })
  const split = tableForBlock(model.blocks[0])
  assert.equal(split.titleRow, false)
  assert.deepEqual(split.rows[0].cells.map(cell => runText(cell.blocks[0].runs)), ['Report', '', ''])
  assert.equal(split.rows[1].cells[0].id, 'title-cell-0-0')
})

test('title and repeat flags are counted independently when ordering a single-column table', () => {
  const model = documentWith([tableBlock('titlesort', 4, 1)])
  const table = tableForBlock(model.blocks[0])
  table.headerRowCount = 1
  ;['Z', 'B', 'A', 'C'].forEach((text, row) => { table.rows[row].cells[0].blocks = [paragraph(`item-${row}`, text)] })
  const selected = makeAxisView(model, 'titlesort', { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 })
  const title = runAxisCommand(model, selected, { id: 'doc.command.table-insert-title-row', text: 'Title' })
  assert.equal(tableForBlock(model.blocks[0]).headerRowCount, 2)
  runAxisCommand(model, title, { id: 'doc.command.table-sort', column: 0, direction: 'descending' })
  assert.deepEqual(tableForBlock(model.blocks[0]).rows.map(row => runText(row.cells[0].blocks[0].runs)), ['Title', 'Z', 'B', 'C', 'A'])
})

test('inserting after the last pinned row inherits its repeat flag while inserting before the first body row does not', () => {
  for (const position of ['before', 'after']) {
    const model = documentWith([tableBlock('pin', 4, 2)])
    tableForBlock(model.blocks[0]).headerRowCount = 2
    const selected = makeAxisView(model, 'pin', { startRow: 1, endRow: 1, startColumn: 0, endColumn: 1 }, 'row')
    runAxisCommand(model, selected, { id: 'doc.command.table-insert-row', position, row: position === 'before' ? 2 : 1, count: 2 })
    assert.equal(tableForBlock(model.blocks[0]).headerRowCount, position === 'after' ? 4 : 2)
  }
})

test('column changes preserve live labels and clear obsolete option identities without rewriting text', () => {
  const model = documentWith([tableBlock('options', 2, 2)])
  const range = { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }
  let selection = makeAxisView(model, 'options', range)
  const execute = command => { selection = runAxisCommand(model, selection, { tableId: 'options', range, ...command }) }
  const configure = config => execute({ id: 'doc.command.table-set-column-type', column: 0, config })
  const cell = () => tableForBlock(model.blocks[0]).rows[0].cells[0]
  const config = { type: 'dropdown', dropdownOptions: [{ id: 'a', label: 'same' }, { id: 'b', label: 'same' }] }
  configure(config)
  execute({ id: 'doc.command.table-set-cell-text', row: 0, column: 0, text: 'same', optionId: 'b' })
  configure({ ...config, dropdownOptions: [...config.dropdownOptions].reverse() })
  assert.equal(cell().style.selectedDropdownOptionId, 'b')
  configure({ type: 'dropdown', dropdownOptions: [{ id: 'b', label: 'renamed' }] })
  assert.equal(cell().style.selectedDropdownOptionId, undefined)
  assert.equal(runText(cell().blocks[0].runs), 'same')
  configure(config)
  execute({ id: 'doc.command.table-set-cell-text', row: 0, column: 0, text: 'same', optionId: 'a' })
  configure({ type: 'text' })
  assert.equal(cell().style.selectedDropdownOptionId, undefined)
  assert.equal(runText(cell().blocks[0].runs), 'same')
})

test('row distribution averages stored sizes in the selected interval and keeps split preferences', () => {
  const model = documentWith([tableBlock('dist', 4, 2)])
  const table = tableForBlock(model.blocks[0])
  table.rows[0].height = 100
  table.rows[1].allowSplit = false
  table.rows[2].height = 42
  table.rows[2].heightRule = 'exact'
  const selection = makeAxisView(model, 'dist', { startRow: 1, endRow: 2, startColumn: 0, endColumn: 1 }, 'row')
  const next = runAxisCommand(model, selection, { id: 'doc.command.table-distribute-rows' })
  const rows = tableForBlock(model.blocks[0]).rows
  assert.deepEqual(rows.map(row => row.height), [100, 21, 21, undefined])
  assert.equal(rows[1].allowSplit, false)
  assert.equal(rows[2].heightRule, 'atLeast')
  runAxisCommand(model, next, { id: 'doc.command.table-distribute-rows', heights: [55, 22, 40, 66] })
  assert.deepEqual(tableForBlock(model.blocks[0]).rows.map(row => row.height), [100, 31, 31, undefined])
})

test('column distribution retains the layout policy and changes only selected model widths', () => {
  const model = documentWith([tableBlock('dist', 2, 4)])
  const table = tableForBlock(model.blocks[0])
  table.columnWidths = [70, 35, 95, 120]
  table.style = { layout: 'auto', width: 360 }
  const selection = makeAxisView(model, 'dist', { startRow: 0, endRow: 1, startColumn: 1, endColumn: 2 }, 'column')
  runAxisCommand(model, selection, { id: 'doc.command.table-distribute-columns' })
  const after = tableForBlock(model.blocks[0])
  assert.deepEqual(after.style, { layout: 'auto', width: 360 })
  assert.deepEqual(after.columnWidths, [70, 65, 65, 120])
})

import { prepareDocumentTablePasteMutation as planMergedPaste } from '../src/features/document/commands/table-mutations.ts'
import { copyDocumentBlocksForPaste as copyMergedBlocks } from '../src/features/document/services/document-block-paste.ts'

for (const mode of ['source', 'destination']) test(`pasted local merges split into independent live cells in ${mode} mode`, () => {
  const source = documentWith([tableBlock('from', 2, 2)])
  const range = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 }
  runAxisCommand(source, makeAxisView(source, 'from', range), { id: 'doc.command.table-merge-cells' })
  const before = copy(source), destination = documentWith([tableBlock('to', 3, 3)])
  const target = makeAxisView(destination, 'to', { startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 }, 'cell')
  const plan = planMergedPaste(destination, target, source.blocks, { documentId: destination.id, userId: 'local-user' }, mode)
  const owner = tableForBlock(plan.model.blocks[0]).rows[1].cells[1]
  assert.deepEqual(owner.mergeOrigin.rows, ['to-row-1', 'to-row-2'])
  assert.equal(owner.mergeOrigin.cells[0].id, 'to-cell-1-1')
  assert.deepEqual(owner.mergeOrigin.cells.flatMap(part => part.blockIds), owner.blocks.map(block => block.id))
  runAxisCommand(plan.model, plan.selection, { id: 'doc.command.table-unmerge-cells' })
  const copied = tableForBlock(plan.model.blocks[0]).rows.slice(1).flatMap(row => row.cells.slice(1))
  assert.deepEqual(copied.map(cell => runText(cell.blocks[0].runs)), ['Row0Col0', 'Row0Col1', 'Row1Col0', 'Row1Col1'])
  assert.equal(copied.some(cell => cell.id.startsWith('from-') || cell.blocks[0].id.startsWith('from-')), false)
  assert.deepEqual(source, before)
})

test('copying an edited merge never replays obsolete source block identifiers', () => {
  const source = documentWith([tableBlock('changed', 1, 2)])
  const selection = makeAxisView(source, 'changed', { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 })
  runAxisCommand(source, selection, { id: 'doc.command.table-merge-cells' })
  tableForBlock(source.blocks[0]).rows[0].cells[0].blocks = [paragraph('rewritten', 'live')]
  const copied = tableForBlock(copyMergedBlocks(source.blocks)[0]).rows[0].cells[0]
  assert.equal(copied.mergeOrigin, undefined)
  assert.equal(runText(copied.blocks[0].runs), 'live')
})

import { documentTableClipboardData as copyAxisClipboard } from '../src/features/document/services/document-clipboard.ts'

for (const axis of ['row', 'column']) test(`copying a middle ${axis} retains only the live slots of a clipped local merge`, () => {
  const model = documentWith([tableBlock('clip', 3, 3)])
  const range = { startRow: 0, endRow: 2, startColumn: 0, endColumn: 2 }
  const merged = runAxisCommand(model, makeAxisView(model, 'clip', range), { id: 'doc.command.table-merge-cells' })
  const selected = documentTableAxisSelection(model, 'clip', axis, 1, 1, merged)
  const before = copy(model), data = copyAxisClipboard(model, selected.tableSelection)
  assert.equal(data.text, axis === 'row' ? 'Row1Col0\tRow1Col1\tRow1Col2' : 'Row0Col1\nRow1Col1\nRow2Col1')
  assert.match(data.html, /Row1Col1/)
  assert.doesNotMatch(data.html, /Row0Col0|Row2Col2/)
  assert.deepEqual(model, before)
})

test('copying an inserted blank slot in a merge does not require an original paragraph', () => {
  const model = documentWith([tableBlock('blank', 1, 2)])
  const range = { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 }
  const merged = runAxisCommand(model, makeAxisView(model, 'blank', range), { id: 'doc.command.table-merge-cells' })
  const inserted = runAxisCommand(model, merged, { id: 'doc.command.table-insert-column', column: 1, position: 'before', count: 1 })
  const selected = documentTableAxisSelection(model, 'blank', 'column', 1, 1, inserted)
  const data = copyAxisClipboard(model, selected.tableSelection)
  assert.equal(data.text, '')
  assert.doesNotMatch(data.html, /Row0Col0|Row0Col1/)
})

import { documentTablePasteCommand as plainAxisPaste } from '../src/features/document/services/document-clipboard.ts'

test('plain clipboard clips at the destination edge and distinguishes missing TSV fields from empty ones', () => {
  const model = documentWith([tableBlock('tsv', 4, 3)])
  const selection = makeAxisView(model, 'tsv', { startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 }, 'cell')
  const command = plainAxisPaste(model, selection, { text: 'A\tB\tC\r\nD\r\nE\t\r\nF' }, true)
  assert.deepEqual(command.values, [['A', 'B'], ['D'], ['E', '']])
  assert.deepEqual(command.range, { startRow: 1, endRow: 3, startColumn: 1, endColumn: 2 })
  runAxisCommand(model, selection, command)
  const values = tableForBlock(model.blocks[0]).rows.slice(1).map(row => row.cells.slice(1).map(cell => runText(cell.blocks[0].runs)))
  assert.deepEqual(values, [['A', 'B'], ['D', 'Row2Col2'], ['E', '']])
  const before = copy(model)
  assert.throws(() => runAxisCommand(model, selection, { ...command, values: [['A', 'B', 'C']] }), /超出目标范围/)
  assert.deepEqual(model, before)
})

test('plain paste from a whole row selection addresses the supplied cells only', () => {
  const model = documentWith([tableBlock('one', 2, 3)])
  const selection = makeAxisView(model, 'one', { startRow: 0, endRow: 0, startColumn: 0, endColumn: 2 }, 'row')
  const command = plainAxisPaste(model, selection, { text: 'only' }, true)
  assert.deepEqual(command.range, { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 })
  runAxisCommand(model, selection, command)
  assert.deepEqual(tableForBlock(model.blocks[0]).rows[0].cells.map(cell => runText(cell.blocks[0].runs)), ['only', 'Row0Col1', 'Row0Col2'])
})

test('matrix paste into merged slots preserves neighbouring cells through multiline replacements and split', () => {
  const model = documentWith([tableBlock('matrix', 2, 2)])
  const range = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 }
  const selection = runAxisCommand(model, makeAxisView(model, 'matrix', range), { id: 'doc.command.table-merge-cells' })
  const command = plainAxisPaste(model, selection, { text: '"alpha\nbeta"\tsecond\nthird' }, true)
  const next = runAxisCommand(model, selection, command)
  const merged = tableForBlock(model.blocks[0]).rows[0].cells[0]
  assert.deepEqual(merged.mergeOrigin.cells.map(part => part.blockIds.length), [2, 1, 1, 1])
  assert.deepEqual(merged.blocks.map(block => runText(block.runs)), ['alpha', 'beta', 'second', 'third', 'Row1Col1'])
  runAxisCommand(model, next, { id: 'doc.command.table-unmerge-cells' })
  assert.deepEqual(tableForBlock(model.blocks[0]).rows.flatMap(row => row.cells.map(cell => cell.blocks.map(block => runText(block.runs)))),
    [['alpha', 'beta'], ['second'], ['third'], ['Row1Col1']])
})

test('a single covered slot accepts text without rewriting a locked neighbouring paragraph', () => {
  const model = documentWith([tableBlock('bound', 1, 3)])
  const range = { startRow: 0, endRow: 0, startColumn: 0, endColumn: 2 }
  const merged = runAxisCommand(model, makeAxisView(model, 'bound', range), { id: 'doc.command.table-merge-cells' })
  model.contentControls = [{ id: 'protected', type: 'text', blockId: 'bound-p-0-2', startOffset: 0, endOffset: 1, lock: 'sdtContentLocked' }]
  const column = documentTableAxisSelection(model, 'bound', 'column', 1, 1, merged)
  const blocked = plainAxisPaste(model, column, { text: 'a\tb' }, true), before = copy(model)
  assert.equal(axisCommandState(model, column, blocked).available, false)
  assert.throws(() => runAxisCommand(model, column, blocked))
  assert.deepEqual(model, before)
  runAxisCommand(model, column, plainAxisPaste(model, column, { text: 'ok' }, true))
  assert.deepEqual(tableForBlock(model.blocks[0]).rows[0].cells[0].blocks.map(block => runText(block.runs)), ['Row0Col0', 'ok', 'Row0Col2'])
})

test('newly inserted covered slots materialize their own paragraphs on paste', () => {
  const model = documentWith([tableBlock('inserted', 1, 2)])
  const range = { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 }
  const merged = runAxisCommand(model, makeAxisView(model, 'inserted', range), { id: 'doc.command.table-merge-cells' })
  const expanded = runAxisCommand(model, merged, { id: 'doc.command.table-insert-column', column: 1, position: 'before', count: 1 })
  const column = documentTableAxisSelection(model, 'inserted', 'column', 1, 1, expanded)
  const next = runAxisCommand(model, column, plainAxisPaste(model, column, { text: 'middle' }, true))
  runAxisCommand(model, next, { id: 'doc.command.table-unmerge-cells' })
  assert.deepEqual(tableForBlock(model.blocks[0]).rows[0].cells.map(cell => runText(cell.blocks[0].runs)), ['Row0Col0', 'middle', 'Row0Col1'])
})

for (const axis of ['row', 'column']) test(`clearing an interior ${axis} of a local merge leaves all other slots intact`, () => {
  const model = documentWith([tableBlock('clear', 3, 3)])
  const range = { startRow: 0, endRow: 2, startColumn: 0, endColumn: 2 }
  const merged = runAxisCommand(model, makeAxisView(model, 'clear', range), { id: 'doc.command.table-merge-cells' })
  const selected = documentTableAxisSelection(model, 'clear', axis, 1, 1, merged)
  const cleared = runAxisCommand(model, selected, { id: 'doc.command.table-set-range-text', mode: 'clear' })
  runAxisCommand(model, cleared, { id: 'doc.command.table-unmerge-cells' })
  const table = tableForBlock(model.blocks[0])
  table.rows.forEach((row, r) => row.cells.forEach((cell, c) => {
    assert.equal(cell.id, `clear-cell-${r}-${c}`)
    assert.equal(runText(cell.blocks[0].runs), (axis === 'row' ? r : c) === 1 ? '' : `Row${r}Col${c}`)
  }))
})

test('a partial clear without a reliable text partition is atomic', () => {
  const model = documentWith([tableBlock('lost', 2, 2)])
  const range = { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 }
  const merged = runAxisCommand(model, makeAxisView(model, 'lost', range), { id: 'doc.command.table-merge-cells' })
  tableForBlock(model.blocks[0]).rows[0].cells[0].blocks.push(paragraph('added', 'keep'))
  const selected = documentTableAxisSelection(model, 'lost', 'column', 1, 1, merged), before = copy(model)
  const command = { id: 'doc.command.table-set-range-text', mode: 'clear' }
  assert.equal(axisCommandState(model, selected, command).available, false)
  assert.throws(() => runAxisCommand(model, selected, command))
  assert.deepEqual(model, before)
})

import { documentContentControlBindingSources as slotBindingSources } from '../src/features/document/services/content-control-bindings.ts'
import { documentTableTextInputEdits as planSlotInput } from '../src/features/document/commands/table-mutations.ts'
import { documentClipboardPermissions as slotClipboardPermissions } from '../src/features/document/services/document-clipboard.ts'

test('merged slot edit provenance keeps adjacent insertions ordered at the same UTF-16 position', () => {
  const model = documentWith([tableBlock('origin', 1, 2)])
  const range = { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 }
  const merged = runAxisCommand(model, makeAxisView(model, 'origin', range), { id: 'doc.command.table-merge-cells' })
  const inserted = runAxisCommand(model, merged, { id: 'doc.command.table-insert-column', column: 1, position: 'before', count: 2 })
  const selected = documentTableAxisSelection(model, 'origin', 'column', 1, 2, inserted)
  const command = plainAxisPaste(model, selected, { text: 'one\ttwo' }, true)
  const edits = planSlotInput(model, command, { blockId: 'origin', range: command.range })
  assert.deepEqual(edits.map(edit => edit.tableCell.slotIndex), [1, 2])
  assert.equal(edits[0].startOffset, edits[1].startOffset)
  const before = copy(model)
  runAxisCommand(model, selected, command)
  assert.deepEqual(slotBindingSources(before, model, { originTextEdits: edits }), [])
  const bad = copy(edits)
  bad[0].tableCell.slotIndex = 2
  assert.throws(() => slotBindingSources(before, model, { originTextEdits: bad }))
})

test('selection endpoints and copy permissions cover only the selected original column', () => {
  const model = documentWith([tableBlock('access', 2, 2)])
  const range = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 }
  const merged = runAxisCommand(model, makeAxisView(model, 'access', range), { id: 'doc.command.table-merge-cells' })
  model.permissionRules = [{ id: 'deny-left', scope: 'paragraph', targetId: 'access-p-0-0', action: 'view', effect: 'deny', userIds: ['local-user'] }]
  const context = { documentId: model.id, userId: 'local-user' }
  const first = documentTableAxisSelection(model, 'access', 'column', 0, 0, merged)
  const second = documentTableAxisSelection(model, 'access', 'column', 1, 1, merged)
  assert.equal(second.anchor.cellBlockId, 'access-p-0-1')
  assert.equal(second.focus.cellBlockId, 'access-p-1-1')
  assert.equal(slotClipboardPermissions(model, first, context).copy, false)
  assert.equal(slotClipboardPermissions(model, second, context).copy, true)
})


test('split restores distinct visual properties and keeps edits on covered column slots', () => {
  const model = documentWith([tableBlock('paint', 2, 2)])
  const rows = tableForBlock(model.blocks[0]).rows
  const inner = { width: 3, color: '#ee1100', style: 'dash' }
  rows[0].cells[0].style = { background: '#eeeeee', borders: { right: inner } }
  rows[1].cells[0].style = { verticalAlign: 'top', fill: '#00ff00' }
  rows[1].cells[1].style = { margin: { top: 9, left: 7, bottom: 3, right: 2 }, borders: { left: inner } }
  const range = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 }
  const merged = runAxisCommand(model, makeAxisView(model, 'paint', range), { id: 'doc.command.table-merge-cells' })
  let view = documentTableAxisSelection(model, 'paint', 'column', 1, 1, merged)
  view = runAxisCommand(model, view, { id: 'doc.command.table-set-background', color: '#556677' })
  view = runAxisCommand(model, view, { id: 'doc.command.table-set-vertical-align', value: 'bottom' })
  view = runAxisCommand(model, view, { id: 'doc.command.table-set-cell-margin', marginPatch: { left: 12 } })
  runAxisCommand(model, view, { id: 'doc.command.table-unmerge-cells' })
  const after = tableForBlock(model.blocks[0]).rows
  assert.deepEqual(after[0].cells[0].style, { background: '#eeeeee', borders: { right: inner } })
  assert.deepEqual(after[1].cells[0].style, { verticalAlign: 'top', fill: '#00ff00' })
  assert.deepEqual(after[0].cells[1].style.margin, { top: 4, right: 4, bottom: 4, left: 12 })
  assert.deepEqual(after[1].cells[1].style.margin, { top: 9, right: 2, bottom: 3, left: 12 })
  assert.deepEqual(after[1].cells[1].style.borders, { left: inner })
  for (const row of after) {
    assert.equal(row.cells[1].style.fill, '#556677')
    assert.equal(row.cells[1].style.verticalAlign, 'bottom')
  }
})

test('deleting the anchor column promotes the surviving original appearance', () => {
  const model = documentWith([tableBlock('promote', 1, 2)])
  const cells = tableForBlock(model.blocks[0]).rows[0].cells
  cells[0].style = { fill: '#bb0000' }
  cells[1].style = { background: '#eeeecc', verticalAlign: 'center' }
  const view = makeAxisView(model, 'promote', { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 })
  const merged = runAxisCommand(model, view, { id: 'doc.command.table-merge-cells' })
  const first = documentTableAxisSelection(model, 'promote', 'column', 0, 0, merged)
  runAxisCommand(model, first, { id: 'doc.command.table-delete-columns' })
  assert.deepEqual(tableForBlock(model.blocks[0]).rows[0].cells[0].style, { background: '#eeeecc', verticalAlign: 'center' })
})

for (const mode of ['source', 'destination']) test(`paste ${mode} retains each covered cell's color on split`, () => {
  const from = documentWith([tableBlock('colors', 1, 2)]), to = documentWith([tableBlock('target', 1, 2)])
  const range = { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 }
  tableForBlock(from.blocks[0]).rows[0].cells[1].style.fill = '#123456'
  tableForBlock(to.blocks[0]).rows[0].cells[1].style.fill = '#abcdef'
  runAxisCommand(from, makeAxisView(from, 'colors', range), { id: 'doc.command.table-merge-cells' })
  const plan = planMergedPaste(to, makeAxisView(to, 'target', range), from.blocks, { documentId: to.id, userId: 'local-user' }, mode)
  runAxisCommand(plan.model, plan.selection, { id: 'doc.command.table-unmerge-cells' })
  assert.equal(tableForBlock(plan.model.blocks[0]).rows[0].cells[1].style.fill, mode === 'source' ? '#123456' : '#abcdef')
})


test('editing the inside edge of a local merge keeps both sides on split without replacing the perimeter', () => {
  const model = documentWith([tableBlock('line', 2, 2)])
  const range = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 }
  const top = { width: 1, color: '#332211', style: 'solid' }
  const right = { width: 4, color: '#112233', style: 'dot' }
  tableForBlock(model.blocks[0]).rows[0].cells[0].style.borders = { top }
  const merged = runAxisCommand(model, makeAxisView(model, 'line', range), { id: 'doc.command.table-merge-cells' })
  const selected = documentTableAxisSelection(model, 'line', 'column', 0, 0, merged)
  const command = { id: 'doc.command.table-set-border', preset: 'right', border: right }
  model.permissionRules = [{ id: 'deny-right', scope: 'paragraph', targetId: 'line-p-1-1', action: 'edit', effect: 'deny', userIds: ['local-user'] }]
  assert.equal(axisCommandState(model, selected, command).available, false)
  const before = copy(model)
  assert.throws(() => runAxisCommand(model, selected, command))
  assert.deepEqual(model, before)
  model.permissionRules = []
  const edited = runAxisCommand(model, selected, command)
  runAxisCommand(model, edited, { id: 'doc.command.table-unmerge-cells' })
  const rows = tableForBlock(model.blocks[0]).rows
  assert.deepEqual(rows[0].cells[0].style.borders.top, top)
  for (const row of rows) {
    assert.deepEqual(row.cells[0].style.borders.right, right)
    assert.deepEqual(row.cells[1].style.borders.left, right)
    assert.equal(row.cells[1].style.borders.right, undefined)
  }
})

for (const column of [0, 1]) test(`column ${column} format and text alignment respect covered paragraph permissions`, () => {
  const model = documentWith([tableBlock('align', 2, 2)])
  const range = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 }
  const merged = runAxisCommand(model, makeAxisView(model, 'align', range), { id: 'doc.command.table-merge-cells' })
  model.permissionRules = [{ id: 'deny-other', scope: 'paragraph', targetId: `align-p-1-${1 - column}`, action: 'edit', effect: 'deny', userIds: ['local-user'] }]
  let selected = documentTableAxisSelection(model, 'align', 'column', column, column, merged)
  const other = documentTableAxisSelection(model, 'align', 'column', 1 - column, 1 - column, merged)
  for (const command of [{ id: 'doc.command.table-set-text-align', value: 'right' },
    { id: 'doc.command.table-set-background', color: '#ee99aa' },
    { id: 'doc.command.table-set-vertical-align', value: 'center' },
    { id: 'doc.command.table-set-cell-margin', marginPatch: { bottom: 10 } }]) {
    assert.equal(axisCommandState(model, selected, command).available, true)
    assert.equal(axisCommandState(model, other, command).available, false)
    selected = runAxisCommand(model, selected, command)
  }
  const cell = tableForBlock(model.blocks[0]).rows[0].cells[0]
  cell.blocks.forEach((block, index) => {
    assert.equal(block.style.align === 'right', index % 2 === column)
    assert.equal(cell.mergeOrigin.cells[index].appearance.fill === '#ee99aa', index % 2 === column)
  })
})


test('direct cell input edits only the logical slot and supplies the same binding identity as matrix input', () => {
  const model = documentWith([tableBlock('write', 2, 2)])
  const range = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 }
  const merged = runAxisCommand(model, makeAxisView(model, 'write', range), { id: 'doc.command.table-merge-cells' })
  model.permissionRules = [{ id: 'protected', scope: 'paragraph', targetId: 'write-p-0-0', action: 'edit', effect: 'deny', userIds: ['local-user'] }]
  const command = { id: 'doc.command.table-set-cell-text', tableId: 'write', row: 1, column: 0, text: 'changed\nsecond' }
  const edits = planSlotInput(model, command, { blockId: 'write', range })
  assert.equal(edits[0].tableCell.slotIndex, 2)
  assert.equal(axisCommandState(model, merged, { ...command, row: 0 }).available, false)
  const before = copy(model)
  const next = runAxisCommand(model, merged, command)
  assert.deepEqual(slotBindingSources(before, model, { originTextEdits: edits }), [])
  const cell = tableForBlock(model.blocks[0]).rows[0].cells[0]
  assert.deepEqual(cell.blocks.map(block => runText(block.runs)), ['Row0Col0', 'Row0Col1', 'changed', 'second', 'Row1Col1'])
  assert.equal(next.focus.cellBlockId, cell.blocks[3].id)
  model.permissionRules = []
  runAxisCommand(model, makeAxisView(model, 'write', range), { id: 'doc.command.table-unmerge-cells' })
  assert.deepEqual(tableForBlock(model.blocks[0]).rows[1].cells[0].blocks.map(block => runText(block.runs)), ['changed', 'second'])
})

for (const changeType of [true, false]) test(`covered dropdown identity survives split only with the same column configuration, changed=${changeType}`, () => {
  const model = documentWith([tableBlock('choice', 1, 2)])
  const range = { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 }
  const config = { type: 'dropdown', dropdownOptions: [{ id: 'a', label: 'same' }, { id: 'b', label: 'same' }] }
  tableForBlock(model.blocks[0]).columnTypes = { 1: config }
  const merged = runAxisCommand(model, makeAxisView(model, 'choice', range), { id: 'doc.command.table-merge-cells' })
  const command = { id: 'doc.command.table-set-cell-text', row: 0, column: 1, text: 'same', optionId: 'b' }
  assert.equal(axisCommandState(model, merged, { ...command, column: 0 }).available, false)
  runAxisCommand(model, merged, command)
  const view = makeAxisView(model, 'choice', range)
  if (changeType) {
    runAxisCommand(model, view, { id: 'doc.command.table-set-column-type', column: 1, config: { type: 'text' } })
    runAxisCommand(model, view, { id: 'doc.command.table-set-column-type', column: 1, config })
  }
  runAxisCommand(model, view, { id: 'doc.command.table-unmerge-cells' })
  const cells = tableForBlock(model.blocks[0]).rows[0].cells
  assert.equal(cells[0].style.selectedDropdownOptionId, undefined)
  assert.equal(cells[1].style.selectedDropdownOptionId, changeType ? undefined : 'b')
  assert.equal(runText(cells[1].blocks[0].runs), 'same')
})

test('single-cell writes cannot drop a newly inserted paragraph from an unpartitionable merge', () => {
  const model = documentWith([tableBlock('safe-write', 1, 2)])
  const range = { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 }
  const merged = runAxisCommand(model, makeAxisView(model, 'safe-write', range), { id: 'doc.command.table-merge-cells' })
  tableForBlock(model.blocks[0]).rows[0].cells[0].blocks.push(paragraph('extra-block', 'keep'))
  const before = copy(model), command = { id: 'doc.command.table-set-cell-text', row: 0, column: 0, text: 'x' }
  assert.equal(axisCommandState(model, merged, command).available, false)
  assert.throws(() => runAxisCommand(model, merged, command))
  assert.deepEqual(model, before)
})


import { documentTableTypedControlRect as typedControlBox } from '../src/features/document/layout/document-table-controls.ts'
import { documentTableFormatSlots as readFormatSlots } from '../src/features/document/model/document-table-merge-origin.ts'
import { documentTableGrid as readFormatGrid } from '../src/features/document/model/document-table-grid.ts'

test('table style controls read the covered column rather than the owner projection', () => {
  const model = documentWith([tableBlock('read-color', 1, 2)])
  const range = { startRow: 0, startColumn: 0, endRow: 0, endColumn: 1 }
  const table = tableForBlock(model.blocks[0])
  table.rows[0].cells[1].style = { fill: '#123456', verticalAlign: 'center', margin: { top: 8, bottom: 7, left: 6, right: 5 } }
  runAxisCommand(model, makeAxisView(model, 'read-color', range), { id: 'doc.command.table-merge-cells' })
  const before = copy(model), grid = readFormatGrid(tableForBlock(model.blocks[0]))
  const slots = readFormatSlots(grid, grid.anchors, { ...range, startColumn: 1 })
  assert.equal(slots.cells.length, 1)
  assert.equal(slots.cellAt(0, 1), slots.cells[0])
  assert.equal(slots.cells[0].cell.style.fill, '#123456')
  assert.equal(slots.cells[0].cell.style.verticalAlign, 'center')
  assert.equal(slots.cells[0].cell.style.margin.left, 6)
  assert.deepEqual(model, before)
})

for (const kind of ['checkbox', 'dropdown']) test(`projected ${kind} fits the correct physical slice, viewport and clip`, () => {
  const cell = { tableId: 'typed', x: -15, y: 100, width: 110, height: 50, page: 2,
    clip: { x: 0, y: 100, width: 100, height: 50 } }
  const fragment = { tableId: 'typed', x: -15, y: 96, width: 200, height: 60, page: 2, clip: cell.clip }
  const viewport = { x: 0, y: 90, width: 100, height: 80 }, margin = { top: 5, right: 5, bottom: 5, left: 5 }
  const box = (c = cell, f = fragment, v = viewport) => typedControlBox(c, margin, kind, 2, v, [f])
  assert.deepEqual(box(), { x: kind === 'checkbox' ? 81 : 77, y: 105, width: kind === 'checkbox' ? 9 : 13, height: 13 })
  assert.equal(box({ ...cell, clip: { ...cell.clip, width: 89 } }), undefined)
  assert.equal(box(cell, { ...fragment, page: 3 }), undefined)
  assert.equal(box(cell, { ...fragment, repeatedHeader: true }), undefined)
  assert.equal(box(cell, fragment, { ...viewport, y: 106 }), undefined)
  assert.equal(box({ ...cell, width: 12 }), undefined)
  assert.equal(box({ ...cell, host: { kind: 'story', sectionId: 's', story: 'header' } }), undefined)
})


import { documentTablePaintBorder as resolvePaintEdge } from '../src/features/document/model/document-table-style.ts'
import { appendDocumentTableCell as paintOneCell, documentTableExposedEdges as paintLeadingEdges } from '../src/features/document/rendering/document-table-scene.ts'

test('paint chooses the visible primary, falls back to its neighbour and respects deliberate zero width', () => {
  const main = { width: 2, color: '#536511', style: 'solid' }, adjacent = { width: 5, color: '#ff1111', style: 'dash' }
  assert.deepEqual(resolvePaintEdge(main, adjacent), main)
  assert.deepEqual(resolvePaintEdge({ ...main, color: 'transparent' }, adjacent), adjacent)
  assert.deepEqual(resolvePaintEdge({ ...main, width: 0 }, adjacent), adjacent)
  assert.equal(resolvePaintEdge(undefined, { ...adjacent, width: 0 }).width, 0)
  assert.notEqual(resolvePaintEdge(main, adjacent), main)
})

test('only exposed parts of the leading edge draw when the preceding row omits columns', () => {
  const cell = { tableId: 'seam', page: 2, x: 5, y: 40, width: 100, height: 30, fill: '#fefefe' }
  const above = { ...cell, x: 15, y: 10, width: 64 }, left = { ...cell, x: -5, width: 10 }
  const other = { ...above, x: 5, width: 100, host: { kind: 'story', sectionId: 's', story: 'footer' } }
  const exposed = paintLeadingEdges([cell, above, left, other, { ...other, host: undefined, page: 3 }])
  assert.deepEqual(exposed.get(cell), { left: [], top: [{ start: 0, end: 10 }, { start: 74, end: 100 }] })
  const fills = [], edges = []
  paintOneCell(fills, cell, { x: 10, y: 80, width: 200, height: 60 }, { x: 0, y: 0, width: 220, height: 160 }, 2, undefined, false, exposed.get(cell), edges)
  assert.deepEqual(fills.map(item => item.kind), ['rect'])
  assert.deepEqual(edges.filter(edge => edge.y1 === 80 && edge.y2 === 80).map(edge => [edge.x1, edge.x2]), [[10, 30], [158, 210]])
  assert.equal(edges.some(edge => edge.x1 === 10 && edge.x2 === 10), false)
})

for (const headerRowCount of [0, 1]) test(`vertical merge draws a continuation top at the first body row, headers=${headerRowCount}`, () => {
  const block = tableBlock('merged-edge', 9, 2), table = tableForBlock(block)
  table.headerRowCount = headerRowCount
  table.rows.forEach(row => { row.height = 36; row.heightRule = 'exact'; row.allowSplit = false })
  const border = { width: 2, style: 'solid', color: '#692a14' }
  for (const row of table.rows.slice(2, 7)) row.cells[0].style.borders = { top: border }
  const model = documentWith([block])
  const view = makeAxisView(model, 'merged-edge', { startRow: 1, endRow: 6, startColumn: 0, endColumn: 0 })
  runAxisCommand(model, view, { id: 'doc.command.table-merge-cells' })
  const layout = layoutDocument(model, measurer)
  const part = layout.cells.find(cell => cell.cellId === 'merged-edge-cell-1-0' && cell.continuedBefore)
  assert.deepEqual(part.continuationTop, border)
  assert.equal(part.mergePageTops, undefined)
  const commands = []
  paintOneCell(commands, part, part, layout.pages[part.page], 1)
  assert.equal(commands.some(item => item.kind === 'line' && item.y1 === part.y && item.y2 === part.y && item.color === border.color), true)
  const ordinary = []
  paintOneCell(ordinary, { ...part, rowSpan: 1, continuationTop: undefined }, part, layout.pages[part.page], 1)
  assert.equal(ordinary.some(item => item.kind === 'line' && item.y1 === part.y && item.y2 === part.y), false)
})


for (const style of ['dot', 'dash']) test(`${style} ink keeps its document pitch through zoom, width changes and clipping`, () => {
  const off = { width: 0, color: '#112233', style: 'solid' }
  const source = { x: 0.25, y: 8.25, width: 160, height: 60 }, page = { x: 0, y: 0, width: 400, height: 240 }
  const draw = (width, snap, clip) => {
    const commands = []
    const cell = { ...source, fill: '#ffffff', borders: { top: { width, style, color: '#415261' }, bottom: off, left: off, right: off } }
    paintOneCell(commands, cell, source, page, 1.5, clip, snap)
    return commands.filter(command => command.kind === 'line')
  }
  const normal = draw(1, false), thick = draw(3, true), length = style === 'dot' ? 3 : 9
  assert.equal(normal[0].x2 - normal[0].x1, length)
  assert.equal(thick[1].x1 - thick[0].x1, 2 * length)
  assert.deepEqual(normal.map(item => item.x1), thick.map(item => item.x1))
  assert.equal(thick.every(item => item.pixelSnap && item.width === 4.5), true)
  assert.equal(normal.some(item => item.pixelSnap), false)
  const clipped = draw(3, true, { x: length * 4 + 0.75, y: 1, width: 70, height: 80 })
  assert.equal(clipped[0].x1, thick[2].x1)
  assert.equal(clipped[0].y1, source.y)
})


for (const repeat of [false, true]) test(`traditional page edges distinguish authored borders, internal rules and repeated headers, repeat=${repeat}`, () => {
  const block = tableBlock('page-frame', 14, 2), table = tableForBlock(block)
  const line = color => ({ color, style: 'solid', width: 2 })
  const top = line('#610011'), bottom = line('#006611'), insideHorizontal = line('#001166'), authored = line('#444444')
  table.style.borders = { top, bottom, insideHorizontal }
  table.headerRowCount = repeat ? 1 : 0
  for (const row of table.rows) {
    row.height = 36
    row.allowSplit = false
    row.heightRule = 'exact'
    row.cells[1].style.borders = { top: authored, bottom: authored }
  }
  const model = documentWith([block]), before = copy(model), layout = layoutDocument(model, measurer)
  const first = layout.cells.filter(cell => cell.page === 0 && cell.columnIndex === 0).at(-1)
  const next = layout.cells.find(cell => cell.page === 1 && cell.columnIndex === 0 && !cell.repeatedHeader)
  assert.deepEqual(first.borders.bottom, bottom)
  assert.deepEqual(next.borders.top, repeat ? insideHorizontal : top)
  if (repeat) assert.deepEqual(layout.cells.find(cell => cell.page === 1 && cell.repeatedHeader).borders.bottom, insideHorizontal)
  for (const cell of layout.cells.filter(cell => cell.columnIndex === 1)) {
    assert.deepEqual(cell.borders.top, authored)
    assert.deepEqual(cell.borders.bottom, authored)
    assert.equal(cell.pageFrameBorders, undefined)
  }
  assert.deepEqual(model, before)
})


test('row defaults override only supplied sides and explicit edges survive pagination', () => {
  const block = tableBlock('row-frame', 3, 2), table = tableForBlock(block)
  const line = color => ({ width: 2, style: 'solid', color })
  const insideHorizontal = line('#2288aa'), left = line('#335599'), top = line('#993366'), explicit = line('#aa8844')
  table.style.borders = { top: line('#555555'), insideHorizontal, left }
  table.rows[1].borderDefaults = { top, insideHorizontal: line('#334455') }
  table.rows[1].cells[1].style.borders = { top: explicit }
  const measured = measureDocumentTable(block, 260, new Map(), measurer)
  const [first, second] = measured.cells.filter(cell => cell.row === 1)
  assert.deepEqual(first.borders.left, left)
  assert.deepEqual(first.borders.top, table.rows[1].borderDefaults.insideHorizontal)
  assert.deepEqual(first.pageFrameBorders.top, top)
  assert.deepEqual(second.borders.top, explicit)
  assert.equal(second.pageFrameBorders?.top, undefined)
})

test('table spacing rejects invalid patches atomically, preserves row overrides and distinguishes null from zero', () => {
  const block = tableBlock('spacing-command', 2, 2), table = tableForBlock(block)
  table.rows[1].defaultCellSpacing = 3
  const model = documentWith([block]), before = copy(model)
  const range = { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }
  const view = () => makeAxisView(model, block.id, range)
  const command = cellSpacing => ({ id: 'doc.command.table-set-style', patch: { cellSpacing, indent: 8 } })
  for (const invalid of [-1, Infinity, NaN, '2']) {
    assert.equal(axisCommandState(model, view(), command(invalid)).available, false)
    assert.throws(() => runAxisCommand(model, view(), command(invalid)))
    assert.deepEqual(model, before)
  }
  const measure = () => measureDocumentTable(model.blocks[0], 260, new Map(), measurer).cells
  assert.equal(measure()[0].spacingInsets, undefined)
  runAxisCommand(model, view(), command(0))
  const cells = measure()
  assert.equal(cells[0].spacingInsets.left, 0)
  assert.equal(cells[0].borders.right.width, 0)
  assert.equal(cells[2].spacingInsets.left, 6)
  runAxisCommand(model, view(), command(null))
  assert.equal(measure()[0].spacingInsets, undefined)
  assert.equal(measure()[2].spacingInsets.left, 6)
  assert.equal(Object.hasOwn(tableForBlock(model.blocks[0]).style, 'cellSpacing'), false)
})

test('spaced cells share vertical content insets but retain their own border rectangles and full hit grid', () => {
  const block = tableBlock('row-spacing', 2, 2), table = tableForBlock(block)
  const line = width => ({ width, style: 'solid', color: '#225566' })
  table.style.cellSpacing = 3
  table.rows[0].cells[0].style.borders = { top: line(2), left: line(4), bottom: line(2) }
  table.rows[0].cells[1].style.margin = { top: 9, bottom: 4, left: 4, right: 4 }
  table.rows[0].cells[1].style.borders = { top: line(6) }
  table.rows[0].cells[0].rowSpan = 2
  table.rows[1].cells.shift()
  table.rows[1].defaultCellSpacing = 10
  table.rows[1].cellSpacing = 5
  const before = copy(block), measured = measureDocumentTable(block, 260, new Map(), measurer)
  const [merged, peer] = measured.cells
  assert.deepEqual(merged.spacingInsets, { top: 9, left: 8, right: 3, bottom: 6 })
  assert.deepEqual(merged.contentMargin, { top: 18, left: 14, right: 7, bottom: 11 })
  assert.equal(merged.contentMargin.top, peer.contentMargin.top)
  assert.equal(merged.x, 2)
  assert.equal(measured.lines[0].clip.x, merged.x + 14)
  const commands = []
  paintOneCell(commands, merged, merged, { x: 0, y: 0, width: 260, height: 300 }, 1)
  assert.equal(commands[0].width, 100)
  assert.equal(commands[1].x1, merged.x + 8)
  assert.equal(commands[1].x2, merged.x + 97)
  assert.equal(commands[1].y1, 9)
  assert.deepEqual(block, before)
})

test('narrow spacing retains one text unit while automatic sizing accounts for both outside gaps', () => {
  const block = tableBlock('narrow-space', 1, 1), table = tableForBlock(block)
  table.columnWidths = [9]
  table.style.cellSpacing = 4
  const measure = () => measureDocumentTable(block, 260, new Map(), measurer)
  const fixed = measure()
  assert.equal(fixed.cells[0].contentMargin.left, 4)
  assert.equal(fixed.lines[0].clip.width, 1)
  table.style.layout = 'auto'
  const expanded = measure().width
  table.style.cellSpacing = 0
  assert.equal(expanded - measure().width, 16)
})

test('spaced frames share one perimeter across repeated headers without painting the internal join', () => {
  const block = tableBlock('spacing-frame', 9, 2), table = tableForBlock(block)
  table.style.cellSpacing = 1
  table.headerRowCount = 1
  const line = width => ({ width, style: 'solid', color: '#cc1144' })
  table.style.borders = { top: line(2), bottom: line(4), left: line(2), right: line(2) }
  table.rows[0].borderDefaults = { left: line(6) }
  for (const row of table.rows) { row.heightRule = 'exact'; row.height = 36; row.allowSplit = false }
  const layout = layoutDocument(documentWith([block]), measurer)
  const fragments = layout.tableFragments.filter(item => item.page === 1)
  const [header, body] = documentTableSpacedFrames(fragments)
  assert.equal(header.fragment.repeatedHeader, true)
  assert.equal(header.y, body.y)
  assert.equal(header.height, header.fragment.height + body.fragment.height)
  assert.equal(body.borders.left.width, 6)
  const commands = []
  for (const frame of [header, body]) appendDocumentTableFrame(commands, frame, frame, frame.fragment, layout.pages[1], 1, true)
  const horizontal = commands.filter(item => item.y1 === item.y2 && item.y1 >= item.clip.y && item.y1 <= item.clip.y + item.clip.height)
  assert.deepEqual(horizontal.map(item => item.y1), [header.y + 1, header.y + header.height - 2])
  assert.equal(horizontal.every(item => item.pixelSnap && item.x1 === header.x + 3), true)
})


for (const repeat of [0, 1]) test(`continued merged sides resolve each row's neighbour and close once, repeat=${repeat}`, () => {
  const block = tableBlock('side-rows', 10, 2), table = tableForBlock(block)
  const border = color => ({ color, width: 2, style: 'solid' })
  const top = border('#aa33aa'), closing = border('#881133')
  table.headerRowCount = repeat
  table.style.borders = { top, insideHorizontal: border('#4488ff') }
  const colours = table.rows.map((row, index) => {
    row.heightRule = 'exact'; row.height = 36; row.allowSplit = false
    const left = border(`#1122a${index}`)
    row.cells[1].style.borders = { left }
    row.cells[0].style.borders = { right: { ...left, width: 0 }, ...(index === 7 ? { bottom: closing } : {}) }
    return left.color
  })
  const model = documentWith([block])
  runAxisCommand(model, makeAxisView(model, block.id, { startRow: 1, endRow: 7, startColumn: 0, endColumn: 0 }), { id: 'doc.command.table-merge-cells' })
  const before = copy(model), layout = layoutDocument(model, measurer)
  const parts = layout.cells.filter(cell => cell.cellId === 'side-rows-cell-1-0' && cell.continuedBefore)
  assert.ok(parts.length >= 2)
  for (const part of parts) {
    const neighbours = layout.cells.filter(cell => cell.page === part.page && cell.columnIndex === 1 && !cell.repeatedHeader && cell.row <= 7)
    assert.deepEqual(part.continuationTop, top)
    assert.equal(part.mergePageTops, undefined)
    const commands = []
    paintOneCell(commands, part, part, layout.pages[part.page], 1)
    const right = commands.filter(item => item.kind === 'line' && item.x1 === item.x2 && item.x1 === part.x + part.width)
    assert.deepEqual(right.map(item => [item.y1, item.y2, item.color]), neighbours.map(cell => [cell.y, cell.y + cell.height, colours[cell.row]]))
    assert.equal(commands.filter(item => item.color === closing.color).length, part.continuedAfter ? 0 : 1)
  }
  assert.deepEqual(model, before)
})


for (const rule of ['atLeast', 'exact']) test(`separated ${rule} row size converts from the measured box back to the authored height once`, () => {
  const block = tableBlock('separated-height', 1, 2), table = tableForBlock(block)
  const row = table.rows[0]
  row.height = 50; row.heightRule = rule; row.cellSpacing = 2
  row.cells[0].style.borders = { top: { width: 3, style: 'solid', color: '#256788' } }
  row.cells[1].style.borders = { bottom: { width: 5, style: 'solid', color: '#122334' } }
  const model = documentWith([block]), measure = () => measureDocumentTable(model.blocks[0], 260, new Map(), measurer).tables[0].rows[0]
  const before = measure(), inset = rule === 'exact' ? 12 : 20
  assert.equal(before.height, 50 + inset)
  assert.equal(before.resizeInset, inset)
  const view = makeAxisView(model, block.id, { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 })
  runAxisCommand(model, view, { id: 'doc.command.table-resize-row', row: 0, heightRule: rule, height: before.contentHeight - before.resizeInset + 6 })
  assert.equal(tableForBlock(model.blocks[0]).rows[0].height, 56)
  assert.equal(measure().height, before.height + 6)
})

test('a covered row on the next page uses split merge side rules before ordinary separated cell insets', () => {
  const block = tableBlock('separated-resume', 8, 2), table = tableForBlock(block)
  table.style.cellSpacing = 2
  for (const row of table.rows) { row.height = 34; row.heightRule = 'exact'; row.allowSplit = false }
  table.rows[0].cells[0].rowSpan = 6
  for (const row of table.rows.slice(1, 6)) row.cells.shift()
  const layout = layoutDocument(documentWith([block]), measurer)
  const parts = layout.cells.filter(cell => cell.cellId === 'separated-resume-cell-0-0')
  assert.equal(parts[0].spacingInsets.left, 4)
  assert.equal(parts[1].spacingInsets, undefined)
  assert.ok(parts[1].continuationSides.length > 0)
  assert.ok(layout.cells.find(cell => cell.page === parts[1].page && cell.columnIndex === 1).spacingInsets)
})


for (const [align, offset] of [['left', 17], ['center', 30], ['right', 60]]) test(`inline ${align} table uses a single horizontal origin when moved`, () => {
  const block = tableBlock('align-move', 2, 2), table = tableForBlock(block)
  Object.assign(table.style, { align, indent: 17 })
  const model = documentWith([block]), location = () => {
    const layout = layoutDocument(model, measurer)
    return layout.tableFragments[0].x - layout.pages[0].content.x
  }
  const view = () => makeAxisView(model, block.id, { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 })
  assert.equal(location(), offset)
  runAxisCommand(model, view(), { id: 'doc.command.table-move', deltaY: 5 })
  assert.equal(location(), offset)
  assert.equal(tableForBlock(model.blocks[0]).style.align, align)
  runAxisCommand(model, view(), { id: 'doc.command.table-move', deltaX: 6, inlineOffsetX: offset })
  assert.equal(location(), offset + 6)
  assert.equal(tableForBlock(model.blocks[0]).style.align, 'left')
  const before = copy(model)
  assert.throws(() => runAxisCommand(model, view(), { id: 'doc.command.table-move', deltaX: 4, inlineOffsetX: Infinity }))
  assert.deepEqual(model, before)
})

for (const [align, overflow] of [['center', -10], ['right', -20]]) test(`traditional ${align} permits negative offsets only with a declared table width`, () => {
  const block = tableBlock('align-wide', 1, 2), table = tableForBlock(block)
  table.style.align = align
  table.style.indent = 40
  table.columnWidths = [140, 140]
  const model = documentWith([block]), position = () => {
    const layout = layoutDocument(model, measurer)
    return layout.tableFragments[0].x - layout.pages[0].content.x
  }
  assert.equal(position(), 0)
  table.style.width = 280
  assert.equal(position(), overflow)
})


test('independent frame halves move the grid, hit seam and column-reveal target without resizing columns', () => {
  const block = tableBlock('spaced-columns', 2, 2), table = tableForBlock(block)
  const line = width => ({ width, color: '#44aa99', style: 'solid' })
  table.style.cellSpacing = 3
  table.style.borders = { left: line(4), right: line(6) }
  table.rows[1].borderDefaults = { left: line(8) }
  const layout = layoutDocument(documentWith([block]), measurer), frame = layout.tableFragments[0]
  assert.equal(frame.width, 207)
  assert.equal(frame.gridInsetLeft, 4)
  assert.deepEqual(frame.columnWidths, [100, 100])
  assert.equal(layout.cells[0].x, frame.x + 4)
  assert.equal(hitTestDocumentTable(layout, frame.x + 102, frame.y + 15).cell.columnIndex, 0)
  assert.equal(hitTestDocumentTable(layout, frame.x + 104, frame.y + 15).cell.columnIndex, 1)
  const viewport = { width: 500, height: 360, zoom: 100, scrollLeft: 0, scrollTop: 0 }
  const narrow = { ...layout, pages: layout.pages.map(page => ({ ...page, content: { ...page.content, width: 125 } })) }
  const regions = documentTableViewports(narrow, viewport, true, new Map())
  assert.deepEqual(documentTableColumnOffsets(frame, regions, 1, 1), [{ tableId: block.id, value: 79 }])
  assert.deepEqual(table.columnWidths, [100, 100])
})


for (const repeat of [false, true]) test(`outer gaps preserve source row cuts and repeated header space, repeat=${repeat}`, () => {
  const block = tableBlock('vertical-gaps', 11, 2), table = tableForBlock(block)
  table.style.cellSpacing = 3
  table.headerRowCount = repeat ? 1 : 0
  for (const row of table.rows) { row.heightRule = 'exact'; row.height = 30; row.allowSplit = false }
  const model = documentWith([block]), before = copy(model), layout = layoutDocument(model, measurer)
  const body = layout.tableFragments.filter(item => !item.repeatedHeader)
  assert.ok(body.length >= 3)
  assert.equal(body[0].gridInsetTop, 3)
  assert.equal(body[1].gridInsetTop ?? 0, 0)
  assert.equal(body[0].gridInsetBottom ?? 0, 0)
  assert.equal(body.at(-1).gridInsetBottom, 3)
  assert.equal(body.at(-1).sourceEnd, 11 * 36)
  assert.equal(body[0].sourceEnd, body[1].sourceStart)
  const headers = layout.tableFragments.filter(item => item.repeatedHeader)
  assert.equal(headers.length, repeat ? body.length - 1 : 0)
  for (const header of headers) {
    assert.equal(header.height, 39)
    assert.equal(header.gridInsetTop, 3)
    assert.equal(header.y + header.height, body.find(item => item.page === header.page).y)
    assert.deepEqual(documentTableFragmentRows(header).map(item => item.row), [0])
    assert.equal(hitTestDocumentTableTouch(layout, { x: header.x + 10, y: header.y + 1 }), undefined)
  }
  for (const frame of body) {
    const rows = documentTableFragmentRows(frame)
    assert.ok(rows.every(item => item.height === 36))
    assert.equal(frame.height, frame.sourceEnd - frame.sourceStart + (frame.gridInsetTop ?? 0) + (frame.gridInsetBottom ?? 0))
  }
  assert.deepEqual(model, before)
})

test('nested table reserves the outer gap exactly once inside the parent content box', () => {
  const outer = tableBlock('gap-parent', 1, 1), nested = tableBlock('gap-child', 1, 1)
  tableForBlock(outer).columnWidths = [160]
  tableForBlock(outer).rows[0].cells[0].blocks = [nested]
  const inner = tableForBlock(nested)
  inner.style.cellSpacing = 3
  inner.rows[0].heightRule = 'exact'; inner.rows[0].height = 32
  const layout = layoutDocument(documentWith([outer]), measurer)
  const fragment = layout.tableFragments.find(item => item.tableId === nested.id)
  const parent = layout.cells.find(cell => cell.tableId === outer.id), child = layout.cells.find(cell => cell.tableId === nested.id)
  assert.equal(child.y, fragment.y + 3)
  assert.equal(fragment.height, child.height + 6)
  assert.equal(parent.height, fragment.height + 8)
  assert.equal(child.clip.y, parent.y + 4)
})


test('a single automatic empty table terminator does not enlarge an authored minimum or lose its insertion line', () => {
  const block = tableBlock('terminator', 1, 1), table = tableForBlock(block), row = table.rows[0]
  Object.assign(row, { heightRule: 'atLeast', height: 12 })
  const cell = row.cells[0], empty = paragraph('end', '')
  Object.assign(empty.style, { spacingRule: 'auto', lineHeight: 3 })
  cell.blocks = [empty]
  const measure = () => measureDocumentTable(block, 260, new Map(), measurer)
  const result = measure()
  assert.equal(result.height, 12)
  assert.equal(result.lines.length, 1)
  assert.equal(result.lines[0].target.cellBlockId, 'end')
  assert.ok(result.lines[0].clip.height > 0)
  for (const spacingRule of ['exact', 'atLeast']) {
    Object.assign(empty.style, { spacingRule, lineHeight: 28 })
    assert.ok(measure().height >= 36)
  }
  Object.assign(empty.style, { spacingRule: 'auto', lineHeight: 3 })
  cell.blocks = [empty, { ...copy(empty), id: 'second' }]
  assert.ok(measure().height > 12)
  cell.blocks = [paragraph('space', ' ')]
  Object.assign(cell.blocks[0].style, { spacingRule: 'auto', lineHeight: 3 })
  assert.ok(measure().height > 12)
  cell.blocks = [empty]
  row.heightRule = 'auto'
  assert.ok(measure().height > 12)
})

test('vertical merge overflow changes the last adjustable row without moving earlier row boundaries', () => {
  const block = tableBlock('merge-overflow', 3, 1), table = tableForBlock(block)
  const anchor = table.rows[0].cells[0]
  anchor.rowSpan = 3
  table.rows[1].cells = []; table.rows[2].cells = []
  anchor.blocks = Array.from({ length: 7 }, (_, i) => paragraph(`merged-${i}`, 'A'))
  for (const row of table.rows) Object.assign(row, { heightRule: 'atLeast', height: 24 })
  const measure = () => measureDocumentTable(block, 260, new Map(), measurer)
  assert.deepEqual(measure().rowHeights, [24, 24, 100])
  table.rows[2].heightRule = 'exact'
  assert.deepEqual(measure().rowHeights, [24, 100, 24])
  for (const row of table.rows) row.heightRule = 'exact'
  assert.deepEqual(measure().rowHeights, [24, 24, 24])
})

test('traditional row minimum protects only the opening band of a taller splittable row', () => {
  const block = tableBlock('row-min-band', 1, 1), row = tableForBlock(block).rows[0]
  Object.assign(row, { heightRule: 'atLeast', height: 50, allowSplit: true })
  row.cells[0].blocks = Array.from({ length: 10 }, (_, i) => paragraph(`body-${i}`, 'row'))
  const measure = traditional => measureDocumentTable(block, 260, new Map(), measurer, 0, 120, { paragraphBorderTraditional: traditional })
  const result = measure(true), band = result.indivisible.find(interval => interval.kind === 'row')
  assert.equal(band.start, 0)
  assert.equal(band.end, 50 + result.tables[0].rows[0].resizeInset)
  assert.ok(band.end < result.height)
  assert.equal(measure(false).indivisible.some(interval => interval.kind === 'row'), false)
})


test('native percentage projects per host and an explicit frame consumes part of the outer width', () => {
  const block = tableBlock('percent', 1, 2), table = tableForBlock(block)
  table.columnWidths = [150, 50]
  table.style.preferredWidth = { type: 'pct', value: 50 }
  const measure = width => measureDocumentTable(block, width, new Map(), measurer)
  assert.deepEqual(measure(400).tables[0].columnWidths, [150, 50])
  assert.deepEqual(measure(200).tables[0].columnWidths, [75, 25])
  table.style.cellSpacing = 2
  const edge = { width: 4, color: '#000000', style: 'solid' }
  table.style.borders = { left: edge, right: edge }
  const framed = measure(400)
  assert.equal(framed.width, 200)
  assert.deepEqual(framed.tables[0].columnWidths, [147, 49])
  assert.deepEqual(table.columnWidths, [150, 50])
})

test('sparse grid assigns remaining merged preference before unconstrained columns', () => {
  const block = tableBlock('sparse', 1, 4), table = tableForBlock(block)
  const first = table.rows[0].cells[0]
  first.colSpan = 2
  first.style.preferredWidth = { type: 'pct', value: 50 }
  table.rows[0].cells.splice(1, 1)
  table.style.nativeGridTwips = [450, null, 0, null]
  table.rows[0].cells[1].style.preferredWidth = { type: 'dxa', value: 600 }
  const measure = width => measureDocumentTable(block, width, new Map(), measurer).tables[0].columnWidths
  assert.deepEqual(measure(260), [30, 100, 40, 90])
  assert.deepEqual(measure(320), [30, 130, 40, 120])
})


test('native autofit uses percentage tcW against projected grid and gives unused width to automatic columns', () => {
  const block = tableBlock('fit', 2, 2), table = tableForBlock(block)
  Object.assign(table.style, { layout: 'auto', preferredWidth: { type: 'pct', value: 80 } })
  table.rows[0].cells[0].style.preferredWidth = { type: 'pct', value: 25 }
  table.rows[1].cells[0].style.preferredWidth = { type: 'dxa', value: 900 }
  const widths = available => measureDocumentTable(block, available, new Map(), measurer).tables[0].columnWidths
  assert.deepEqual(widths(250), [60, 140])
  assert.deepEqual(widths(400), [80, 240])
  table.rows[0].cells[1].style.textDirection = 'tbRl'
  assert.deepEqual(widths(400), [160, 160])
  assert.deepEqual(table.columnWidths, [100, 100])
})

test('native automatic table ignores trailing whitespace and honors unbreakable words when shrinking', () => {
  const block = tableBlock('trim', 1, 2), table = tableForBlock(block)
  Object.assign(table.style, { layout: 'auto', preferredWidth: { type: 'auto' } })
  const [first, last] = table.rows[0].cells
  first.blocks = [paragraph('trim-a', 'ab   ')]
  last.blocks = [paragraph('trim-b', 'xy')]
  const widths = available => measureDocumentTable(block, available, new Map(), measurer).tables[0].columnWidths
  assert.deepEqual(widths(260), [24, 24])
  first.blocks[0].style.wordWrap = false
  last.blocks[0].style.wordWrap = false
  assert.deepEqual(widths(32), [24, 24])
  first.blocks[0].style.wordWrap = true
  last.blocks[0].style.wordWrap = true
  assert.deepEqual(widths(32), [16, 16])
})

test('native fit preserves merged grids and rounds all but the final column in twips', () => {
  const block = tableBlock('round', 1, 3), table = tableForBlock(block)
  Object.assign(table.style, { layout: 'auto', preferredWidth: { type: 'dxa', value: 3001 } })
  for (const cell of table.rows[0].cells) cell.style.preferredWidth = { type: 'dxa', value: 300 }
  const widths = () => measureDocumentTable(block, 260, new Map(), measurer).tables[0].columnWidths
  assert.deepEqual(widths().map(value => Math.round(value * 15)), [1000, 1000, 1001])
  table.columnWidths = [100, 50, 50]
  table.rows[0].cells[0].colSpan = 2
  table.rows[0].cells.splice(1, 1)
  assert.deepEqual(widths().map(value => Math.round(value * 60)), [6002, 3001, 3001])
})

function verticalTextBlock(direction = 'tbRlV', text = 'abcde', align = 'top') {
  const block = tableBlock('rotated', 1, 1), row = tableForBlock(block).rows[0]
  row.height = 48
  row.heightRule = 'exact'
  row.cells[0].style = { textDirection: direction, verticalAlign: align }
  row.cells[0].blocks = [paragraph('rotated-text', text)]
  return block
}

test('vertical cell divider labels preserve direction and form an indivisible page band', () => {
  for (const direction of ['tbRlV', 'tbLrV', 'btLr']) {
    const block = verticalTextBlock(direction, 'abc')
    const cell = tableForBlock(block).rows[0].cells[0]
    cell.blocks.unshift({ ...paragraph('rule', ''), type: 'divider' })
    const display = { leadingLabels: new Map([['rule', { noteKind: 'footnote', noteId: 'n', label: '2' }]]) }
    const result = measureDocumentTable(block, 260, new Map(), measurer, 0, 400, display)
    const carrier = result.dividers.find(item => item.noteBodyLabel)
    assert.equal(carrier.noteBodyLabel.vertical, direction === 'btLr' ? 'up' : 'down')
    assert.ok(result.lines[0].verticalBaseline != null)
    assert.equal(carrier.width, 0)
    assert.ok(carrier.height > 0)
    assert.equal(direction === 'btLr' ? carrier.y + carrier.height : carrier.y, direction === 'btLr' ? 44 : 4)
    assert.ok(result.indivisible.some(item => item.kind === 'line' && item.cellId === cell.id
      && item.start === carrier.y && item.end === carrier.y + carrier.height))
    assert.ok(result.dividers.some(item => !item.noteBodyLabel && item.vertical))
    cell.blocks.pop()
    cell.style.verticalAlign = 'center'
    const only = measureDocumentTable(block, 260, new Map(), measurer, 0, 400, display)
    assert.ok(only.dividers.every(item => item.tableCellId === cell.id))
    assert.ok(only.dividers.some(item => item.noteBodyLabel))
  }
})

test('vertical comb geometry keeps editable UTF-16 cell boundaries in both advance directions', () => {
  for (const direction of ['tbRlV', 'tbLrV', 'btLr']) {
    const block = verticalTextBlock(direction, '12')
    const controls = new Map([['rotated-text', [{ id: 'comb', type: 'text', blockId: 'rotated-text',
      startOffset: 0, endOffset: 2, textForm: { maxCharacters: 2, comb: { widthTwips: 300, widthRule: 'exact' } } }]]])
    const [line] = measureDocumentTable(block, 260, new Map(), measurer, 0, 400, { combControls: controls }).lines
    assert.ok(line.verticalBaseline != null)
    assert.equal(line.glyphs[0].height, 40)
    assert.equal(logicalTableLine(line).glyphs[0].comb.controlId, 'comb')
    assert.equal(hitTestDocumentLine(line, line.x + 5, line.y + 20).offset, 1)
    assert.equal(hitTestDocumentLine(line, line.x + 5, line.y + 1).offset, direction === 'btLr' ? 2 : 0)
  }
})

test('vertical comb cells clip the ink in the same physical order as their caret stops at zoom', () => {
  for (const direction of ['tbRlV', 'tbLrV', 'btLr', 'lrTbV']) {
    const model = documentWith([verticalTextBlock(direction, '中A')])
    model.contentControls = [{ id: 'comb', type: 'text', blockId: 'rotated-text', startOffset: 0, endOffset: 2,
      textForm: { maxCharacters: 2, comb: { widthTwips: 300, widthRule: 'exact', border: { style: 'single', color: '553344' } } } }]
    const layout = layoutDocument(model, measurer)
    const scene = sceneFromDocument(model, layout, { width: 900, height: 500, zoom: 125, scrollLeft: 7, scrollTop: 2 }, inactiveScene(layout))
    const ink = value => scene.commands.find(command => command.kind === 'text' && command.text === value)
    const first = ink('中'), last = ink('A')
    assert.ok(first?.matrix && first.clip && last?.clip)
    const borders = scene.commands.filter(command => command.kind === 'rect' && command.stroke === '#553344')
    assert.equal(borders.length, 2)
    if (direction === 'lrTbV') {
      assert.ok(!last.matrix && borders.every(command => !command.matrix))
      assert.equal(last.clip.x - first.clip.x, 25)
    } else {
      assert.equal(last.clip.y - first.clip.y, direction === 'btLr' ? -25 : 25)
      assert.equal(first.clip.height, 25)
      assert.ok(borders.every(command => command.matrix?.b === first.matrix.b))
    }
  }
})

test('callouts, quote rules and icon hit targets use the leading edge of vertical cells', () => {
  for (const direction of ['tbRlV', 'tbLrV', 'btLr']) {
    const block = verticalTextBlock(direction, 'ab'), row = tableForBlock(block).rows[0]
    row.height = 100
    row.cells[0].blocks = [{ ...paragraph('callout', ''), type: 'callout',
      callout: { showIcon: true, icon: '!', iconSize: 12, iconGap: 4, paddingTop: 6, paddingBottom: 6, paddingLeft: 6, paddingRight: 6 },
      children: [{ ...paragraph('quote', ''), type: 'quote', children: [paragraph('inside', 'ab')] }] }]
    const result = measureDocumentTable(block, 260, new Map(), measurer, 0, 400)
    const frame = result.containers.find(item => item.kind === 'callout')
    const quote = result.containers.find(item => item.kind === 'quote')
    assert.equal(frame.cellDirection, direction)
    const icon = documentCalloutIconRect(frame)
    assert.deepEqual(documentCalloutIconHitRect(frame, 12, result.cells[0]), icon)
    assert.equal(documentCalloutIconHitRect(frame, 22, result.cells[0]).x, icon.x)
    assert.equal(icon.y, frame.y + (direction === 'btLr' ? frame.height - 18 : 6))
    const commands = []
    appendDocumentContainerDecoration(commands, quote, quote, quote.clip, 1)
    assert.equal(commands[0].y1, commands[0].y2)
    assert.equal(commands[0].y1, quote.y + (direction === 'btLr' ? quote.height - 3 : 3))
    const continuation = { ...frame, [direction === 'btLr' ? 'last' : 'first']: false }
    assert.equal(documentCalloutIconRect(continuation), undefined)
  }
})

test('vertical cell fragments share the original callout icon and clip its drawing and hit to each page', () => {
  for (const direction of ['tbRlV', 'tbLrV', 'btLr']) {
    const reverse = direction === 'btLr'
    const frame = { cellDirection: direction, kind: 'callout', width: 44, x: 13, y: 73, height: 10,
      callout: { icon: '!', showIcon: true, iconSize: 12, paddingTop: 8, paddingLeft: 4 },
      calloutFirstLineOffset: 8, first: !reverse, last: reverse, verticalFragment: { extent: 90, offset: reverse ? 80 : 0 } }
    const continuation = { ...frame, first: false, last: false, verticalFragment: { extent: 90, offset: reverse ? 70 : 10 } }
    for (const [index, slice] of [frame, continuation].entries()) {
      const rect = documentCalloutIconRect(slice)
      const clip = documentCalloutIconHitRect(slice, 12, slice)
      assert.equal(clip.height, 6)
      const commands = []
      appendDocumentContainerDecoration(commands, slice, slice, slice, 1)
      const ink = commands.find(item => item.kind === 'text')
      assert.equal(ink.y, rect.y)
      assert.equal(ink.y, slice.y + (reverse ? -6 + index * 10 : 4 - index * 10))
      assert.equal(ink.clip, slice)
    }
  }
})

test('vertical pictures and their zero-offset input hosts stay together in plain and mixed cells', () => {
  for (const direction of ['tbRlV', 'tbLrV', 'btLr']) for (const mixed of [true, false]) {
    const block = verticalTextBlock(direction, ''), row = tableForBlock(block).rows[0]
    row.height = 120
    row.heightRule = 'atLeast'
    const picture = { ...paragraph('input-image', ''), type: 'image', runs: [], metadata: {
      pictureInputAnchor: true, anchorBlockId: 'rotated-text', anchorOffset: 0,
      image: { src: 'test-picture', alt: 'Input', width: 30, height: 16, wrappingStyle: 'inline' } } }
    row.cells[0].blocks.push(picture)
    if (mixed) row.cells[0].blocks.unshift(tableBlock('nested', 1, 1))
    const result = measureDocumentTable(block, 260, new Map(), measurer, 0, 400)
    const anchor = result.lines.find(line => line.pictureInputAnchorImageId === picture.id)
    const [image] = result.images
    assert.ok(anchor?.verticalBaseline != null)
    assert.equal(anchor.target.cellBlockId, 'rotated-text')
    assert.equal(anchor.start, 0)
    assert.equal(anchor.end, 0)
    assert.equal(anchor.x, image.x)
    assert.deepEqual([image.width, image.height], [16, 30])
    assert.equal(image.angle, direction === 'btLr' ? -90 : 90)
    assert.ok(anchor.y >= image.y && anchor.y + anchor.height <= image.y + image.height)
    if (!mixed && direction !== 'btLr') {
      const edge = image.y + image.height / 2
      image.clip = { ...image.clip, y: image.y, height: image.height / 2 }
      assert.ok(!captureMarkContinuation(block, result, edge - 1).content.complete.has(picture.id))
      const continuation = captureMarkContinuation(block, result, edge)
      assert.ok(continuation.content.complete.has('rotated-text'))
      assert.ok(continuation.content.complete.has(picture.id))
      const rest = measureDocumentTable(block, 200, new Map(), measurer, 0, 400, undefined, undefined, continuation)
      assert.equal(rest.images.length, 0)
      assert.ok(!rest.lines.some(line => line.pictureInputAnchorImageId === picture.id))
    }
  }
})

test('a sole embedded editor consumes the rotated cell viewport without extending beyond its cross margin', () => {
  for (const direction of ['tbRlV', 'tbLrV', 'btLr']) {
    const block = verticalTextBlock(direction, 'Child')
    tableForBlock(block).rows[0].cells[0].blocks[0].metadata.officeEmbeddedDocBlock =
      { version: 1, embeddingId: 'embedding', childId: 'unit' }
    const [line] = measureDocumentTable(block, 260, new Map(), measurer, 0, 400).lines
    assert.ok(line.embedded && line.verticalBaseline != null)
    assert.deepEqual([line.x, line.y, line.width, line.height], [4, 4, 92, 40])
  }
})

test('embedded editors and decorated frames retain independent bounds around vertical text', () => {
  for (const direction of ['tbRlV', 'tbLrV', 'btLr']) {
    const block = verticalTextBlock(direction, 'ab'), row = tableForBlock(block).rows[0]
    row.heightRule = 'atLeast'
    const editor = paragraph('child', 'embedded')
    editor.metadata.officeEmbeddedDocBlock = { version: 1, embeddingId: 'embedding', childId: 'unit' }
    const quote = { ...paragraph('quote', ''), type: 'quote', children: [paragraph('inside', 'cd')] }
    row.cells[0].blocks.push(editor, quote, paragraph('after', 'ef'))
    const result = measureDocumentTable(block, 260, new Map(), measurer, 0, 400)
    const [before, embedded, inner] = result.lines
    const after = result.lines.find(line => line.target.cellBlockId === 'after')
    assert.ok(before.verticalBaseline != null && inner.verticalBaseline != null && after.verticalBaseline != null)
    assert.equal(embedded.embedded, true)
    assert.equal(embedded.verticalBaseline, undefined)
    assert.ok(before.y + before.height <= embedded.y && embedded.y + embedded.height <= inner.y)
    assert.ok(inner.y + inner.height <= after.y)
    const frame = result.containers.find(item => item.blockId === 'quote')
    assert.ok(inner.x >= frame.x && inner.x + inner.width <= frame.x + frame.width)
    assert.ok(inner.y >= frame.y && inner.y + inner.height <= frame.y + frame.height)
  }
})

test('tbRlV uses the explicit row height for advances and the right edge for the first column', () => {
  for (const [align, left] of [['top', 76], ['center', 40], ['bottom', 4]]) {
    const [line] = measureDocumentTable(verticalTextBlock('tbRlV', 'abcde', align), 260, new Map(), measurer).lines
    assert.equal(rendered([line]), 'abcde')
    assert.deepEqual([line.x, line.y, line.width, line.height], [left, 4, 20, 40])
    assert.deepEqual(line.glyphs.map(glyph => glyph.y), [4, 12, 20, 28, 36])
    assert.equal(hitTestDocumentLine(line, left + 10, 13).offset, 1)
    assert.equal(hitTestDocumentLine(line, left + 10, 19).offset, 2)
  }
  for (const direction of ['lrTb', 'lrTbV']) {
    const [line] = measureDocumentTable(verticalTextBlock(direction), 260, new Map(), measurer).lines
    assert.equal(line.verticalBaseline, undefined)
    assert.deepEqual(line.glyphs.map(glyph => glyph.x), [4, 12, 20, 28, 36])
  }
})

test('vertical paragraph rules preserve source sides and rotate the stroke centres with the text', () => {
  for (const direction of ['tbRlV', 'tbLrV', 'btLr']) {
    const block = verticalTextBlock(direction, 'ab', 'center')
    const p = tableForBlock(block).rows[0].cells[0].blocks[0]
    const border = { width: 1, padding: 0, color: { rgb: '#123456' }, dashStyle: 1 }
    p.metadata.univerBodyParagraphSource = { version: 1, paragraph: { paragraphId: p.id, paragraphStyle: {
      borderTop: border, borderBottom: border, borderLeft: border, borderRight: border,
    } } }
    const { lines: [line], dividers } = measureDocumentTable(block, 260, new Map(), measurer)
    const bySide = Object.fromEntries(dividers.map(rule => [rule.paragraphBorderSide, rule]))
    assert.ok(line.verticalBaseline != null)
    assert.equal(dividers.length, 4)
    assert.ok(bySide.top.vertical && bySide.bottom.vertical && !bySide.left.vertical && !bySide.right.vertical)
    assert.equal(bySide.top.x > bySide.bottom.x, direction === 'tbRlV')
    assert.equal(bySide.left.y > bySide.right.y, direction === 'btLr')
    assert.equal(bySide.top.width, bySide.left.height)
    assert.equal(bySide.top.verticalCellAlignmentShift, line.verticalCellAlignmentShift)
    assert.ok(bySide.top.clip.width > line.clip.width)
  }
})

test('vertical unwrapped code scrolls along the text axis and leaves the gutter fixed', () => {
  for (const direction of ['tbRlV', 'tbLrV', 'btLr']) {
    const block = verticalTextBlock(direction, 'abcdefghijklmnopqrstuv'), row = tableForBlock(block).rows[0]
    row.height = 110
    const [p] = row.cells[0].blocks
    row.cells[0].blocks = [{ ...paragraph('vertical-code', ''), type: 'code', runs: [], children: [p],
      code: { language: 'plain', showLineNumbers: true, tabSize: 4, wrap: false } }]
    const model = documentWith([block], { height: 280 }), layout = layoutDocument(model, measurer)
    const regions = documentCodeScrollRegions(layout), [region] = regions
    const source = layout.lines.find(line => line.codeBlock?.containerId === 'vertical-code')
    assert.ok(source.verticalBaseline != null && region.maxScroll > 16)
    assert.equal(region.vertical, direction === 'btLr' ? 'up' : 'down')
    const scrolled = projectDocumentCodeScroll(layout, { [region.key]: 16 }, regions)
    const line = scrolled.lines.find(line => line.codeBlock?.containerId === 'vertical-code')
    assert.equal(line.x, source.x)
    assert.equal(line.y - source.y, direction === 'btLr' ? 16 : -16)
    assert.equal(line.codeBlock.gutterX, line.x + 16)
    assert.ok(line.codeBlock.gutterClip.height > line.clip.height)
    const glyph = line.glyphs[3]
    assert.equal(hitTestDocument(scrolled, glyph.x + glyph.width / 2, glyph.y + (line.bottomToTop ? glyph.height - 1 : 1)).offset, glyph.offset)
    const offset = documentCodeCaretScrollOffset(layout, { ...source.target, offset: source.end }, {}, regions)
    assert.equal(offset.offset, region.maxScroll)
    const scene = sceneFromDocument(model, scrolled, { width: 900, height: scrolled.height + 100, zoom: 100, scrollLeft: 0, scrollTop: 0 }, inactiveScene(scrolled))
    assert.ok(scene.commands.some(item => item.kind === 'text' && item.text === '1' && item.matrix?.b === (line.bottomToTop ? -1 : 1)))
  }
})

test('legacy code paragraphs keep their vertical text and language', () => {
  const block = verticalTextBlock('btLr', 'let x')
  const p = tableForBlock(block).rows[0].cells[0].blocks[0]
  p.metadata.codeBlock = { source: 'let x', language: 'rust', lineNumbers: false, tabSize: 4, wrap: true }
  const { lines } = measureDocumentTable(block, 260, new Map(), measurer)
  assert.ok(lines.length && lines.every(line => line.bottomToTop && line.codeBlock?.language === 'rust'))
})

test('a horizontal tbRl cell supplies a base direction without rewriting the paragraph', () => {
  const block = verticalTextBlock('tbRl', 'A12')
  const paragraph = tableForBlock(block).rows[0].cells[0].blocks[0]
  delete paragraph.style.direction
  const measured = () => measureDocumentTable(block, 260, new Map(), measurer).lines[0]
  assert.equal(measured().direction, 'rtl')
  assert.equal(paragraph.style.direction, undefined)
  paragraph.style.direction = 'ltr'
  assert.equal(measured().direction, 'ltr')
})

test('btLr uses bottom-up caret, story, keyboard, and drawing coordinates', () => {
  const model = documentWith([verticalTextBlock('btLr', 'abcdefghij')])
  const layout = layoutDocument(model, measurer)
  const [first, second] = layout.lines.filter(line => line.bottomToTop)
  assert.ok(second.x > first.x)
  assert.deepEqual(first.glyphs.map(glyph => glyph.y - first.y), [32, 24, 16, 8, 0])
  const point = hitTestDocumentLine(first, first.x + 6, first.y + 24)
  assert.equal(point.offset, 2)
  assert.equal(caretRect(layout, point).y, first.y + 24)
  assert.equal(documentPhysicalLineNavigation(layout, point, 'down').offset, 7)
  assert.equal(hitTestDocumentStory([first, second], second.x + 6, second.y + 24), 7)
  const scene = sceneFromDocument(model, layout, { width: 900, height: layout.height + 100, zoom: 100, scrollLeft: 0, scrollTop: 0 }, inactiveScene(layout))
  assert.ok(scene.commands.some(item => item.kind === 'text' && item.matrix?.b === -1 && item.matrix.c === 1))
})

test('lrTbV turns only East Asian ink in a horizontal run', () => {
  const model = documentWith([verticalTextBlock('lrTbV', 'A漢B')])
  const layout = layoutDocument(model, measurer)
  const scene = sceneFromDocument(model, layout, { width: 900, height: layout.height + 100, zoom: 100, scrollLeft: 0, scrollTop: 0 }, inactiveScene(layout))
  const text = scene.commands.filter(item => item.kind === 'text')
  assert.ok(text.some(item => item.text === '漢' && item.matrix?.b === -1 && item.matrix.c === 1))
  assert.ok(text.some(item => item.text === 'A' && !item.matrix))
  assert.ok(text.some(item => item.text === 'B' && !item.matrix))
})

test('tbLrV advances columns to the right while glyphs and picture bullets still turn clockwise', () => {
  for (const [align, left] of [['top', 4], ['center', 30], ['bottom', 56]]) {
    const block = verticalTextBlock('tbLrV', 'abcdefghij', align)
    const [first, second] = measureDocumentTable(block, 260, new Map(), measurer).lines
    assert.deepEqual([first.x, second.x], [left, left + 20])
    assert.deepEqual(second.glyphs.map(glyph => glyph.y), [4, 12, 20, 28, 36])
    assert.equal(hitTestDocumentLine(second, second.x + 5, 13).offset, 6)
    assert.equal(second.x + (second.verticalCellAlignmentShift ?? 0), 24)
  }
  const marker = { marker: '', inset: 20, markerIndent: 0, gap: 4, rightIndent: 0, fontFamily: 'Arial',
    fontSize: 10, bold: false, italic: false, color: '#000000', picture: { src: 'bullet.png', widthPx: 12, heightPx: 8 } }
  const block = verticalTextBlock('tbLrV', 'ab', 'center')
  const { lines: [line], images: [picture] } = measureDocumentTable(block, 260, new Map([['rotated-text', marker]]), measurer)
  assert.equal(line.x, 40)
  assert.equal(picture.x + picture.width / 2, line.x + line.width / 2)
  assert.equal(picture.verticalCellAlignmentShift, -36)
  assert.equal(hitDocumentListMarker({ lines: [line] }, picture.x + 2, picture.y + 1), line)
})

test('vertical table numbering preserves its logical inset and paints above the first glyph', () => {
  const block = verticalTextBlock('tbRlV', 'ab')
  const marker = { marker: '1.', inset: 20, markerIndent: 0, gap: 4, rightIndent: 0, fontFamily: 'Arial',
    fontSize: 10, bold: false, italic: false, color: '#000000' }
  const [first] = measureDocumentTable(block, 260, new Map([['rotated-text', marker]]), measurer).lines
  assert.equal(first.marker, '1.')
  assert.ok(first.verticalBaseline != null)
  const line = translateDocumentLine(first, 26, 104)
  const bounds = documentListMarkerBounds(line)
  assert.equal(bounds.y, line.y - 20)
  assert.equal(bounds.x, line.x)
  assert.equal(bounds.width, line.width)
  assert.equal(hitDocumentListMarker({ lines: [line] }, bounds.x + 4, bounds.y + 2), line)
  assert.equal(hitDocumentListMarker({ lines: [line] }, bounds.x - 4, bounds.y + 2), undefined)
  assert.equal(hitDocumentListMarker({ lines: [{ ...line, repeatedHeader: true }] }, bounds.x + 4, bounds.y + 2), undefined)
  const clipped = { ...line, clip: { ...line.clip, y: line.y + 30 } }
  assert.equal(documentListMarkerBounds(clipped), undefined)
})

test('a rotated table group keeps each drawing offset relative to its shared frame', () => {
  const origin = { x: 105, y: 70 }
  const child = { a: 1, b: 0, c: 0, d: 1, e: 115, f: 76 }
  const turn = line => verticalTableDrawingMatrix(line, origin, 60, 30, child)
  assert.equal(turn({}), child)
  const clockwise = turn({ verticalBaseline: 10 })
  assert.deepEqual([clockwise.e, clockwise.f], [129, 80])
  const reverse = turn({ verticalBaseline: 10, bottomToTop: true })
  assert.deepEqual([reverse.e, reverse.f], [111, 120])
  assert.equal(child.e, 115)
})

test('rotated floating objects project their own origin, not the glyph origin', () => {
  const box = { width: 12, height: 8 }, origin = { dx: 10, dy: 4 }
  const glyph = { x: 6, y: 2, width: 0, height: 20 }
  const line = { ...glyph, baseline: 17, width: 30, glyphs: [
    { ...glyph, chartAtom: { origin, box } }, { ...glyph, imageAtom: { origin, box } },
    { ...glyph, shapeAtom: { origin, box, reference: { pageDx: -6, paragraphDy: -2 } } },
  ] }
  const clip = { x: 0, y: 10, width: 100, height: 100 }
  for (const reverse of [false, true]) {
    const view = verticalTableLine(line, 100, 10, clip, reverse)
    for (const item of view.glyphs) {
      const atom = item.chartAtom ?? item.imageAtom ?? item.shapeAtom
      assert.equal(item.x + atom.origin.dx, reverse ? 82 : 86)
      assert.equal(item.y + atom.origin.dy, reverse ? 82 : 26)
    }
  }
  assert.deepEqual(origin, { dx: 10, dy: 4 })
})

test('fixed vertical floats keep their physical position through alignment and split restoration', () => {
  const placement = relativeFrom => ({ wrappingStyle: 'behindText', positionV: { relativeFrom } })
  const origin = { dx: 4, dy: 7 }, box = { width: 8, height: 10 }, glyph = { x: 3, y: 1, width: 0, height: 20 }
  const source = {
    lines: [{ ...glyph, width: 40, baseline: 12, tableCellId: 'cell', glyphs: [
      { ...glyph, shapeAtom: { box, origin, shape: { placement: placement(0) } } },
      { ...glyph, chartAtom: { box, origin, chart: { placement: placement(2) } } },
      { ...glyph, imageAtom: { box, origin, imageId: 'group', group: { placement: placement(3) } } },
    ] }],
    images: [true, false].map(fixedCellAnchor => ({ ...box, x: 8, y: 4, fixedCellAnchor, tableCellId: 'cell' })),
    containers: [], dividers: [],
  }
  const before = copy(source)
  const positions = line => line.glyphs.map(item => item.x + (item.shapeAtom ?? item.chartAtom ?? item.imageAtom).origin.dx)
  for (const direction of ['tbRlV', 'tbLrV', 'btLr']) {
    const measure = offset => {
      const result = { lines: [], images: [], dividers: [], containers: [] }
      appendVerticalTableContent(source, result, { x: 20, y: 8, width: 90, height: 80 }, direction, offset)
      return result
    }
    const top = measure(0), aligned = measure(12)
    const shift = direction === 'tbRlV' ? 12 : -12
    const [page, paragraph, margin] = positions(top.lines[0])
    assert.deepEqual(positions(aligned.lines[0]), [page, paragraph - shift, margin])
    assert.equal(aligned.images[0].x, top.images[0].x)
    assert.equal(aligned.images[0].verticalCellAlignmentShift, undefined)
    assert.equal(aligned.images[1].x, top.images[1].x - shift)
    const split = translateDocumentLine(aligned.lines[0], shift, 0)
    alignCellDrawings(split, 0, shift)
    assert.deepEqual(positions(split), positions(top.lines[0]))
    assert.deepEqual(positions(aligned.lines[0]), [page, paragraph - shift, margin])
  }
  assert.deepEqual(source, before)
})

test('vertical inline images turn their local geometry without losing crop or source anchors', () => {
  const clip = { x: 0, y: 10, width: 100, height: 50 }
  const source = { x: 3, y: 8, width: 12, height: 5, paintWidth: 12, paintHeight: 5, crop: { left: 0.1 },
    anchor: { target: { blockId: 'cell' }, startOffset: 3, endOffset: 4 },
    localGeometry: { width: 12, height: 5, matrix: { a: -1, b: 0, c: 0, d: 1, e: 12, f: 0 } } }
  for (const reverse of [false, true]) {
    const image = verticalTablePictureMarker(source, 90, 10, clip, 0, reverse)
    assert.deepEqual([image.x, image.y, image.width, image.height], [77, reverse ? 45 : 13, 5, 12])
    assert.equal(image.localGeometry.matrix.b, reverse ? 1 : -1)
    assert.equal(image.anchor, source.anchor)
    assert.equal(image.crop, source.crop)
    assert.ok(documentImageContainsPoint(image, 80, image.y + 5))
    assert.equal(documentImageContainsPoint(image, 84, image.y + 5), false)
  }
  assert.equal(source.localGeometry.matrix.a, -1)
})

test('vertical picture bullets share the line alignment and indivisible pagination interval', () => {
  const marker = { marker: '', inset: 20, markerIndent: 0, gap: 4, rightIndent: 0, fontFamily: 'Arial',
    fontSize: 10, bold: false, italic: false, color: '#000000', picture: { src: 'bullet.png', widthPx: 12, heightPx: 8 } }
  const block = verticalTextBlock('tbRlV', 'ab', 'center')
  const measurement = measureDocumentTable(block, 260, new Map([['rotated-text', marker]]), measurer)
  const [line] = measurement.lines, [image] = measurement.images
  assert.equal(line.markerStyle.picture, true)
  assert.equal(image.listMarkerTarget.cellBlockId, 'rotated-text')
  assert.deepEqual([image.width, image.height, image.paintWidth, image.paintHeight, image.angle], [8, 12, 12, 8, 90])
  assert.equal(image.y, line.y - 20)
  assert.equal(image.x + image.width / 2, line.x + line.width / 2)
  assert.equal(image.verticalCellAlignmentShift, line.verticalCellAlignmentShift)
  assert.equal(documentTablePaginationContent(line).y, image.y)
  assert.equal(hitDocumentListMarker({ lines: [line] }, image.x + 2, image.y + 1), line)
})

test('a translated vertical table bar keeps its distance from the first glyph', () => {
  const [line] = measureDocumentTable(verticalTextBlock('lrTb', 'ab'), 260, new Map(), measurer).lines
  line.tabBars = [line.x + 7, line.x + 17]
  const vertical = verticalTableLine(line, 150, 30, { x: 50, y: 30, width: 100, height: 100 })
  const projected = logicalTableLine(translateDocumentLine(vertical, -24, 27))
  assert.deepEqual(projected.tabBars.map(position => position - projected.x), [7, 17])
  assert.equal(projected.glyphs[0].x, projected.x)
})

test('vertical cell pointer, touch, selection and scene caret use one physical axis', () => {
  const model = documentWith([verticalTextBlock()]), layout = layoutDocument(model, measurer)
  const line = layout.lines.find(item => item.verticalBaseline != null)
  const at = { x: line.x + 10, y: line.y + 15 }, point = hitTestDocument(layout, at.x, at.y)
  assert.equal(point.offset, 2)
  assert.equal(documentTableTouchCaret(layout, hitTestDocumentTable(layout, at.x, at.y), at).offset, 2)
  const box = caretRect(layout, point)
  assert.equal(box.y, line.y + 16)
  assert.ok(box.width > box.height)
  const caretCommands = []
  const draw = offset => sceneFromDocument(model, layout, { width: 900, height: layout.height + 100, zoom: 125, scrollLeft: 7, scrollTop: 2 },
    { selection: { anchor: point, focus: { ...point, offset } }, focused: true, caretVisible: true, composing: false, images: new Map(), caretCommands }).commands
  assert.ok(draw(2).some(item => item.kind === 'text' && item.matrix?.b === 1 && item.matrix.c === -1))
  assert.equal(caretCommands.length, 1)
  assert.equal(caretCommands[0].y1, caretCommands[0].y2)
  assert.ok(caretCommands[0].x2 > caretCommands[0].x1)
  assert.ok(draw(4).some(item => item.kind === 'rect' && item.matrix?.b === 1 && item.clip))
})

test('vertical cell keyboard and story geometry preserve advances across adjacent columns', () => {
  const layout = layoutDocument(documentWith([verticalTextBlock('tbRlV', 'abcdefghij')]), measurer)
  const lines = layout.lines.filter(item => item.verticalBaseline != null)
  assert.equal(lines.length, 2)
  const [right, left] = lines
  assert.ok(right.x > left.x)
  const point = { ...right.target, offset: 2 }
  assert.equal(documentVisualHorizontalNavigation(layout, point, 'right').offset, 3)
  assert.equal(documentVisualHorizontalNavigation(layout, point, 'left').offset, 1)
  assert.equal(documentPhysicalLineNavigation(layout, point, 'home').offset, 0)
  assert.equal(documentPhysicalLineNavigation(layout, point, 'end').offset, 5)
  const down = documentPhysicalLineNavigation(layout, point, 'down')
  assert.equal(down.offset, 7)
  assert.equal(documentPhysicalLineNavigation(layout, down, 'up').offset, 2)
  assert.equal(hitTestDocumentStory(lines, left.x + left.width / 2, left.y + 16), 7)
  assert.deepEqual(documentStoryCaretRect(lines, 7), caretRect(layout, down))
  assert.equal(documentStoryCaretRect([{ ...left, clip: { ...left.clip, width: 0 } }], 7), undefined)
})

test('an empty vertical story cell has a horizontal insertion point and no phantom character', () => {
  const layout = layoutDocument(documentWith([verticalTextBlock('tbRlV', '')]), measurer)
  const lines = layout.lines.filter(item => item.verticalBaseline != null)
  const box = documentStoryCaretRect(lines, 0)
  assert.ok(box.width > box.height)
  assert.equal(hitTestDocumentStory(lines, box.x, box.y + 25), 0)
  assert.equal(lines[0].glyphs.length, 0)
})

test('only a traditional hidden final empty cell paragraph loses its line and spacing contribution', () => {
  for (const traditional of [false, true]) for (const tcHideMark of [false, true]) {
    const block = tableBlock('end-mark', 1, 1), cell = tableForBlock(block).rows[0].cells[0]
    cell.style = { tcHideMark }
    cell.blocks = [paragraph('first', 'Cell'), paragraph('middle', ''), paragraph('last', '')]
    const before = copy(block)
    const measurement = measureDocumentTable(block, 260, new Map(), measurer, 0, 120, { paragraphBorderTraditional: traditional })
    const hidden = traditional && tcHideMark
    assert.deepEqual(measurement.lines.map(line => line.height), [20, 20, hidden ? 0 : 20])
    assert.equal(measurement.lines.at(-1).target.cellBlockId, 'last')
    assert.equal(measurement.rowHeights[0], hidden ? 48 : 68)
    assert.equal(measurement.indivisible.filter(item => item.kind === 'line').length, hidden ? 2 : 3)
    assert.deepEqual(block, before)
  }
})

test('hideMark does not hide final text or shrink an exact row', () => {
  const block = tableBlock('keep-final-text', 1, 1), row = tableForBlock(block).rows[0]
  row.height = 80; row.heightRule = 'exact'
  const cell = row.cells[0]
  cell.style = { tcHideMark: true }
  cell.blocks = [paragraph('start', 'Start'), paragraph('end', 'End')]
  const measure = () => measureDocumentTable(block, 260, new Map(), measurer, 0, 120, { paragraphBorderTraditional: true })
  assert.equal(rendered(measure().lines), 'StartEnd')
  assert.equal(measure().lines.at(-1).height, 20)
  cell.blocks.push(paragraph('empty', ''))
  cell.blocks.at(-1).style.spaceBefore = 28
  assert.equal(measure().lines.at(-1).y, measure().lines[1].y + 20)
  assert.equal(measure().rowHeights[0], 80)
})

test('centering uses the physical cell midpoint and clamps to the original starting margin', () => {
  const block = verticalTextBlock('tbRlV', 'abc', 'center'), table = tableForBlock(block)
  table.style.cellMargin = { top: 2, bottom: 10, left: 22, right: 6 }
  const measure = () => measureDocumentTable(block, 260, new Map(), measurer)
  assert.equal(measure().lines[0].x, 40)
  table.style.cellMargin.right = 49
  assert.equal(measure().lines[0].x, 31)
  table.rows[0].cells[0].style.textDirection = 'lrTb'
  assert.equal(measure().lines[0].y, 14)
})

test('an oversized split row uses the original right margin and retains vertical text on a resumed row', () => {
  const block = verticalTextBlock('tbRlV', 'abc', 'bottom'), row = tableForBlock(block).rows[0]
  row.height = 190; row.allowSplit = true
  const measure = continuation => measureDocumentTable(block, 260, new Map(), measurer, 0, 120, undefined, undefined, continuation)
  const original = measure()
  assert.equal(original.lines[0].x, 76)
  const resumed = measure({ row: 0, rowId: row.id, consumedHeight: 120,
    content: { complete: new Set(), paragraphs: new Map(), started: new Set(), tables: new Map() } })
  assert.equal(resumed.rowHeights[0], 70)
  assert.equal(resumed.lines[0].x, 76)
  assert.equal(resumed.lines[0].y, 0)
  assert.deepEqual(resumed.lines[0].glyphs.map(item => item.y), [0, 8, 16])
})

test('a tall minimum row wraps vertical columns to the page without reducing its authored height', () => {
  for (const direction of ['tbRlV', 'tbLrV', 'btLr']) {
    const text = 'abcdefghijklmnopqrstuvwxyz'
    const block = verticalTextBlock(direction, text)
    const row = tableForBlock(block).rows[0]
    Object.assign(row, { heightRule: 'atLeast', height: 300, allowSplit: true })
    const result = measureDocumentTable(block, 260, new Map(), measurer, 0, 120)
    assert.equal(result.rowHeights[0], 300)
    assert.ok(result.lines.length > 1)
    assert.ok(result.lines.every(line => line.height <= 112 && line.verticalBaseline != null))
    assert.equal(rendered(result.lines), text)
    const layout = layoutDocument(documentWith([block]), measurer)
    const lines = layout.lines.filter(line => line.target.cellBlockId === 'rotated-text')
    assert.equal(rendered(lines.sort((a, b) => a.start - b.start)), text)
    assert.ok(lines.every(line => {
      const page = layout.pages[line.page].content
      return line.y >= page.y && line.y + line.height <= page.y + page.height
    }))
  }
})

test('merged vertical continuations wrap to the remaining rows when crossing a column boundary', () => {
  const block = tableBlock('vertical-span', 3, 1), table = tableForBlock(block)
  const owner = table.rows[0].cells[0]
  owner.rowSpan = 3
  owner.style = { textDirection: 'tbRlV' }
  owner.blocks = [paragraph('text-in-span', 'abcdefghijklmnop')]
  for (const [index, row] of table.rows.entries()) {
    if (index) row.cells = []
    Object.assign(row, { heightRule: 'atLeast', height: 80, allowSplit: true })
  }
  const continuation = { row: 2, rowId: table.rows[2].id, consumedHeight: 8,
    content: { complete: new Set(), paragraphs: new Map(), started: new Set(), tables: new Map() } }
  const result = measureDocumentTable(block, 260, new Map(), measurer, 0, 140, undefined, undefined, continuation)
  assert.ok(result.lines.length >= 2)
  assert.ok(result.lines.every(line => line.height <= 68))
  assert.equal(rendered(result.lines), 'abcdefghijklmnop')
  assert.equal(result.cells[0].continuedBefore, true)
})

test('a clipped vertical or embedded line is consumed once at its visible edge during column reflow', () => {
  for (const kind of ['tbRlV', 'tbLrV', 'btLr', 'embedded']) {
    const block = verticalTextBlock(kind === 'embedded' ? 'tbRlV' : kind, 'abcde')
    const row = tableForBlock(block).rows[0]
    row.heightRule = 'atLeast'
    row.height = 200
    if (kind === 'embedded') {
      row.cells[0].blocks[0].metadata.officeEmbeddedDocBlock = { version: 1, embeddingId: 'embedded', childId: 'doc' }
    }
    const measured = measureDocumentTable(block, 260, new Map(), measurer, 0, 120)
    const [line] = measured.lines
    const edge = line.y + line.height / 2
    line.clip = { x: line.x, y: line.y, width: line.width, height: line.height / 2 }
    assert.equal(captureMarkContinuation(block, measured, edge - 1).content.complete.has('rotated-text'), false)
    const continuation = captureMarkContinuation(block, measured, edge)
    assert.equal(continuation.content.complete.has('rotated-text'), true)
    const resumed = measureDocumentTable(block, 180, new Map(), measurer, 0, 120, undefined, undefined, continuation)
    assert.ok(!resumed.lines.some(candidate => candidate.target.cellBlockId === 'rotated-text'))
  }
})

test('vertical dividers recur on repeated headers without duplicating their note label', () => {
  const block = tableBlock('note-label-table', 10, 1), table = tableForBlock(block)
  table.rows.forEach(row => { row.height = 40; row.heightRule = 'exact'; row.allowSplit = false })
  table.headerRowCount = 1
  const header = table.rows[0].cells[0]
  header.style = { textDirection: 'btLr', verticalAlign: 'center' }
  header.blocks = [{ ...paragraph('header-rule', ''), type: 'divider' }, paragraph('header-text', 'Top')]
  const flow = new DocumentSectionFlow(documentWith([block])), result = createDocumentFlowResult(flow)
  const display = { leadingLabels: new Map([['header-rule', { noteKind: 'footnote', noteId: 'n', label: '1' }]]) }
  completeDocumentLayout(layoutDocumentTableSteps(block, new Map(), flow, result, measurer, display))
  const rules = result.dividers.filter(item => item.blockId === 'header-rule')
  assert.ok(new Set(rules.filter(item => item.vertical).map(item => item.page)).size > 1)
  assert.deepEqual(rules.filter(item => item.noteBodyLabel).map(item => item.page), [0])
})

test('repeated vertical headers translate with their clips, without gaining a second editable target', () => {
  const block = tableBlock('repeated-vertical', 10, 1), table = tableForBlock(block)
  table.rows.forEach(row => { row.height = 40; row.heightRule = 'exact'; row.allowSplit = false })
  table.headerRowCount = 1
  const header = table.rows[0].cells[0]
  header.style = { textDirection: 'tbRlV', verticalAlign: 'center' }
  header.blocks = [paragraph('header-vertical', 'Top')]
  const model = documentWith([block]), layout = layoutDocument(model, measurer)
  const copies = layout.lines.filter(line => line.tableCellId === header.id)
  assert.ok(copies.length > 1)
  assert.equal(copies.filter(line => !line.repeatedHeader).length, 1)
  for (const line of copies) {
    assert.equal(line.x - line.clip.x, 36)
    assert.equal(line.glyphs[1].y - line.clip.y, 8)
    const point = { x: line.x + 10, y: line.y + 8 }
    const hit = hitTestDocumentTable(layout, point.x, point.y)
    const caret = documentTableTouchCaret(layout, hit, point)
    if (line.repeatedHeader) assert.equal(caret, undefined)
    else assert.equal(caret.offset, 1)
  }
})

test('ordinary text hits and mobile taps prefer the topmost painted table on blank cell padding', () => {
  const under = tableBlock('under', 1, 1), over = tableBlock('over', 1, 1)
  for (const block of [under, over]) {
    const table = tableForBlock(block)
    table.style.positioning = { horizontal: { anchor: 'page', offset: 35 }, vertical: { anchor: 'page', offset: 24 },
      distances: { top: 0, right: 0, bottom: 0, left: 0 }, allowOverlap: true }
    table.rows[0].height = block === under ? 45 : 60; table.rows[0].heightRule = 'exact'
    if (block === over) table.rows[0].cells[0].blocks = [paragraph('top-empty', '')]
  }
  const layout = layoutDocument(documentWith([under, over]), measurer)
  const owner = layout.cells.find(cell => cell.tableId === 'over')
  const point = { x: owner.x + 84, y: owner.y + 34 }
  const hit = hitTestDocumentTable(layout, point.x, point.y)
  assert.equal(hit.cell.tableId, 'over')
  assert.equal(hitTestDocument(layout, point.x, point.y).cellBlockId, 'top-empty')
  assert.equal(documentTableTouchCaret(layout, hit, point).cellBlockId, 'top-empty')
})

test('a hidden end mark has a clipped insertion band without becoming a measured line again', () => {
  const block = tableBlock('hidden', 1, 1), row = tableForBlock(block).rows[0]
  row.cells[0].blocks = [paragraph('hidden-end', '')]
  row.cells[0].style = { tcHideMark: true }
  row.height = 50; row.heightRule = 'exact'
  const layout = layoutDocument(documentWith([block]), measurer)
  const source = layout.lines.find(line => line.tableCellId === row.cells[0].id)
  const hidden = { ...source, height: 0, width: 0, hiddenCellEndMark: true, cellEndCaretExtent: 20 }
  const withLine = line => ({ ...layout, lines: [line], pageContent: [{ ...layout.pageContent[0], lines: [line] }] })
  const cell = layout.cells[0], point = { x: cell.x + 50, y: cell.y + 35 }, active = withLine(hidden)
  const hit = hitTestDocumentTable(active, point.x, point.y)
  const caret = documentTableTouchCaret(active, hit, point)
  assert.equal(caret.cellBlockId, 'hidden-end')
  assert.deepEqual(hitTestDocument(active, point.x, point.y), caret)
  assert.ok(caretRect(active, caret).height > 0)
  assert.equal(hidden.height, 0)
  const clipped = withLine({ ...hidden, clip: { ...hidden.clip, width: 0 } })
  assert.equal(documentTableTouchCaret(clipped, hit, point), undefined)
  assert.equal(hitTestDocument(clipped, point.x, point.y), undefined)
})

test('repeated header text never creates an editable pointer target', () => {
  const { layout, fragments } = touchPages()
  const header = fragments.find(item => item.repeatedHeader)
  assert.ok(hitTestDocumentTable(layout, header.x + 30, header.y + 10).cell.repeatedHeader)
  assert.equal(hitTestDocument(layout, header.x + 30, header.y + 10), undefined)
})

const tableTextFlags = style => [style.textDirection, style.tcHideMark, style.tcFitText, style.noWrap]

test('cell text directions and explicit off flags survive a merge with an inserted row', () => {
  const model = documentWith([tableBlock('cell-props', 2, 2)]), table = tableForBlock(model.blocks[0])
  table.rows[0].cells[0].style = { textDirection: 'tbRlV', tcHideMark: true, noWrap: false }
  table.rows[0].cells[1].style = { textDirection: 'btLr', tcHideMark: false, tcFitText: true }
  table.rows[1].cells[0].style = { tcFitText: false }
  table.rows[1].cells[1].style = {}
  const before = table.rows.map(row => row.cells.map(cell => tableTextFlags(cell.style)))
  const range = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 }
  const merged = runAxisCommand(model, makeAxisView(model, 'cell-props', range), { id: 'doc.command.table-merge-cells' })
  const next = runAxisCommand(model, merged, { id: 'doc.command.table-insert-row', position: 'before', row: 1, count: 1 })
  runAxisCommand(model, next, { id: 'doc.command.table-unmerge-cells' })
  assert.deepEqual(tableForBlock(model.blocks[0]).rows.map(row => row.cells.map(cell => tableTextFlags(cell.style))),
    [before[0], before[0], before[1]])
})

for (const mode of ['source', 'destination']) test(`pasting merged text flags respects ${mode} formatting before and after split`, () => {
  const source = documentWith([tableBlock('from', 1, 2)]), destination = documentWith([tableBlock('to', 2, 2)])
  const row = tableForBlock(source.blocks[0]).rows[0], targetRow = tableForBlock(destination.blocks[0]).rows[0]
  row.cells[0].style = { textDirection: 'tbRlV', noWrap: true }
  row.cells[1].style = { tcFitText: false }
  targetRow.cells[0].style = { tcHideMark: true }
  targetRow.cells[1].style = { textDirection: 'tbRl', noWrap: false }
  const expected = (mode === 'source' ? row : targetRow).cells.map(cell => tableTextFlags(cell.style))
  const range = { startRow: 0, endRow: 0, startColumn: 0, endColumn: 1 }
  runAxisCommand(source, makeAxisView(source, 'from', range), { id: 'doc.command.table-merge-cells' })
  const target = makeAxisView(destination, 'to', { ...range, endColumn: 0 }, 'cell')
  const plan = planMergedPaste(destination, target, source.blocks, { documentId: destination.id, userId: 'local' }, mode)
  assert.deepEqual(tableTextFlags(tableForBlock(plan.model.blocks[0]).rows[0].cells[0].style), expected[0])
  runAxisCommand(plan.model, plan.selection, { id: 'doc.command.table-unmerge-cells' })
  assert.deepEqual(tableForBlock(plan.model.blocks[0]).rows[0].cells.map(cell => tableTextFlags(cell.style)), expected)
})

for (const vertical of [false, true]) test(`story cell terminator has a clipped insertion band only in editing (vertical=${vertical})`, () => {
  const clip = { x: 100, y: 200, width: 8, height: 12 }
  const hidden = { ...clip, start: 7, end: 7, hiddenCellEndMark: true, cellEndCaretExtent: 17, glyphs: [], baseline: 212,
    ...(vertical ? { x: 108, width: 0, height: 1, verticalBaseline: 10 } : { y: 212, height: 0 }), clip }
  const other = { ...hidden, clip: { ...clip, y: 240 }, y: 240, start: 9, end: 9 }
  const repeated = { ...hidden, repeatedHeader: true, start: 5, end: 5 }
  assert.equal(hitTestDocumentStory([repeated, other, hidden], 104, 200), 7)
  const caret = documentStoryCaretRect([repeated, hidden, other], 7)
  assert.ok(caret.width > 0 && caret.height > 0)
  assert.equal(caret.width > caret.height, vertical)
  assert.ok(caret.x >= 100 && caret.x + caret.width <= 108 && caret.y >= 200 && caret.y + caret.height <= 212)
  assert.equal(documentStoryCaretRect([{ ...hidden, clip: { ...clip, width: 0 } }], 7), undefined)
  assert.equal(documentStoryCaretRect([repeated], 5), undefined)
  assert.equal(vertical ? hidden.width : hidden.height, 0)
})

for (const vertical of [false, true]) test(`a hidden cell end mark on a strip cut resumes once without reserving ink (vertical=${vertical})`, () => {
  const block = tableBlock('end-cut', 1, 2), row = tableForBlock(block).rows[0]
  row.height = 100
  row.heightRule = 'exact'
  row.cells[0].style = { tcHideMark: true, textDirection: vertical ? 'tbRlV' : 'lrTb' }
  row.cells[0].blocks = [paragraph('cut-text', 'A'), paragraph('cut-mark', '')]
  const measurement = measureDocumentTable(block, 260, new Map(), measurer, 0, 120, { paragraphBorderTraditional: true })
  const mark = measurement.lines.find(line => line.target.cellBlockId === 'cut-mark')
  assert.equal(mark.hiddenCellEndMark, true)
  assert.equal(measurement.indivisible.filter(interval => interval.kind === 'line').length, 2)
  const at = captureMarkContinuation(block, measurement, mark.y)
  assert.equal(at.content.complete.has('cut-mark'), false)
  assert.equal(at.content.paragraphs.has('cut-mark'), false)
  assert.equal(captureMarkContinuation(block, measurement, mark.y + 1).content.complete.has('cut-mark'), true)
  const edge = mark.clip.y + mark.clip.height
  mark.y = edge
  assert.equal(captureMarkContinuation(block, measurement, edge).content.complete.has('cut-mark'), true)
  insertDocumentTablePageGap(measurement, edge, 8)
  assert.equal(measurement.lines.find(line => line.target.cellBlockId === 'cut-mark').y, edge)
})

test('an initially clipped vertical end mark reveals its insertion band through both table windows', () => {
  const { layout, windows } = nestedWindows()
  const line = layout.lines.find(item => item.target.cellBlockId === 'inner-p-0-3')
  const right = line.x + line.tableInnerClip.left + line.tableInnerClip.width
  Object.assign(line, { x: right, width: 0, height: 1, verticalBaseline: 0, hiddenCellEndMark: true,
    cellEndCaretExtent: 20, start: 0, end: 0, glyphs: [], tableInnerClip: { left: -line.tableInnerClip.width, width: line.tableInnerClip.width } })
  const focus = { ...line.target, offset: 0, pageAffinity: line.page }
  const moves = documentTableCaretOffsets(layout, windows([]), focus)
  assert.deepEqual(moves.map(move => move.tableId), ['inner', 'outer'])
  const after = windows(moves.map(move => [move.tableId, move.value]))
  const caret = caretRect(projectDocumentTableViewports(layout, after), focus)
  assert.ok(caret.width > caret.height)
  assert.deepEqual(documentTableCaretOffsets(layout, after, focus), [])
})


test('a short page remainder does not create a margin-only opening or split an exact row', () => {
  for (const exact of [false, true]) {
    const block = tableBlock(`move-opening-${exact}`, 2, 1), table = tableForBlock(block)
    Object.assign(table.rows[0], { height: exact ? 72 : 98, heightRule: 'exact' })
    if (exact) Object.assign(table.rows[1], { height: 64, heightRule: 'exact', allowSplit: true })
    const layout = layoutDocument(documentWith([block]), measurer)
    const cells = layout.cells.filter(cell => cell.tableId === block.id && cell.row === 1)
    assert.deepEqual(cells.map(cell => cell.page), [1])
    assert.ok(!cells[0].continuedBefore && !cells[0].continuedAfter)
    assert.equal(layout.lines.find(line => line.target.cellBlockId === `${block.id}-p-1-0`).page, 1)
  }
})

test('traditional pagination moves fitting siblings together if only the short first line fits', () => {
  const block = tableBlock('move-siblings', 2, 2), table = tableForBlock(block)
  Object.assign(table.rows[0], { heightRule: 'exact', height: 80 })
  table.rows[1].cells[1].blocks[0].style.lineHeight = 50
  const source = copy(block)
  const layout = layoutDocument(documentWith([block]), measurer)
  assert.deepEqual(layout.cells.filter(cell => cell.tableId === block.id && cell.row === 1).map(cell => cell.page), [1, 1])
  assert.deepEqual(block, source)
})

test('the final continuation reserves a traditional minimum before the following row', () => {
  const block = tableBlock('row-tail', 2, 1), table = tableForBlock(block)
  Object.assign(table.rows[0], { height: 64, heightRule: 'atLeast', allowSplit: true })
  table.rows[0].cells[0].blocks = Array.from({ length: 6 }, (_, i) => paragraph(`split-${i}`, `${i}`))
  const source = copy(block)
  for (const traditional of [true, false]) {
    const model = documentWith([block])
    withPaginationFlavor(model, traditional)
    const layout = layoutDocument(model, measurer)
    const tail = layout.cells.find(cell => cell.tableId === block.id && cell.row === 0 && cell.continuedBefore)
    const next = layout.cells.find(cell => cell.tableId === block.id && cell.row === 1)
    const metric = layout.tableFragments.find(part => part.tableId === block.id && part.page === tail.page).rows[0]
    if (traditional) assert.equal(tail.height, 64 + (metric.resizeInset ?? 0))
    else assert.ok(tail.height < 64)
    assert.equal(next.page, tail.page)
    assert.ok(Math.abs(next.y - (tail.y + tail.height)) < 1e-6)
    assert.ok(layout.lines.find(line => line.target.cellBlockId === 'row-tail-p-1-0').y >= next.y)
    assert.equal(rendered(layout.lines.filter(line => line.target.cellBlockId?.startsWith('split-'))), '012345')
    assert.deepEqual(block, source)
  }
})


test('a header spanning every source row stays authored without a derived repeat band', () => {
  const block = tableBlock('all-headers', 4, 1), table = tableForBlock(block)
  table.headerRowCount = table.rows.length
  const measure = () => measureDocumentTable(block, 260, new Map(), measurer, 0, 120, { paragraphBorderTraditional: true })
  assert.equal(measure().headerHeight, 0)
  assert.equal(table.headerRowCount, 4)
  table.headerRowCount = 3
  assert.equal(measure().headerHeight, measure().rowStarts[3])
})

test('only traditional headers repeat inside the same body row and both modes repeat at a new row', () => {
  for (const traditional of [true, false]) for (const split of [true, false]) {
    const block = tableBlock('header-mode', 3, 1), table = tableForBlock(block)
    table.headerRowCount = 1
    Object.assign(table.rows[0], { heightRule: 'exact', height: 32 })
    if (split) table.rows[1].cells[0].blocks = Array.from({ length: 7 }, (_, i) => paragraph(`carry-${i}`, `#${i}`))
    else Object.assign(table.rows[1], { heightRule: 'exact', height: 76 })
    Object.assign(table.rows[2], { heightRule: 'exact', height: 44 })
    const model = documentWith([block])
    withPaginationFlavor(model, traditional)
    const layout = layoutDocument(model, measurer)
    const headers = layout.tableFragments.filter(part => part.page === 1 && part.repeatedHeader)
    assert.equal(headers.length, traditional || !split ? 1 : 0)
    if (headers.length) assert.equal(headers[0].rows[0].id, table.rows[0].id)
    if (split) assert.equal(rendered(layout.lines.filter(line => line.target.cellBlockId?.startsWith('carry-'))), '#0#1#2#3#4#5#6')
  }
})


test('a completed sibling yields only excess trailing spacing on a traditional split row', () => {
  for (const text of ['done', '', '   ']) for (const traditional of [true, false]) {
    const block = tableBlock('space-after-tail', 1, 2), row = tableForBlock(block).rows[0]
    const done = paragraph('completed', text)
    done.style.spaceAfter = 250
    row.cells[0].blocks = [done]
    row.cells[1].blocks = Array.from({ length: 7 }, (_, i) => paragraph(`peer-${i}`, `P${i}`))
    const measure = () => measureDocumentTable(block, 260, new Map(), measurer, 0, 120, { paragraphBorderTraditional: traditional })
    const result = measure()
    if (traditional && text.trim()) assert.equal(result.height, 148)
    else assert.equal(result.height, 278)
    assert.equal(done.style.spaceAfter, 250)
    row.cells[1].blocks.length = 1
    assert.equal(measure().height, 278)
  }
})


const cellPageBoundary = id => ({ ...paragraph(id, ''), type: 'pageBreak', runs: [] })

test('manual table boundaries join by cell page ordinal and survive a narrower continuation exactly once', () => {
  const block = tableBlock('manual-row', 1, 2), row = tableForBlock(block).rows[0]
  row.cells[0].blocks = [paragraph('first-a', 'A'), cellPageBoundary('break-a'), paragraph('last-a', 'B')]
  row.cells[1].blocks = [paragraph('first-c', 'C'), paragraph('more-c', 'D'), cellPageBoundary('break-c'), paragraph('last-c', 'E')]
  const display = { paragraphBorderTraditional: true }
  const source = copy(block)
  const measured = measureDocumentTable(block, 260, new Map(), measurer, 0, 120, display)
  assert.deepEqual(measured.pageBreaks.map(item => item.at), [48, 48])
  const cursor = captureMarkContinuation(block, measured, 48)
  assert.ok(cursor.content.complete.has('break-a') && cursor.content.complete.has('break-c'))
  const next = measureDocumentTable(block, 220, new Map(), measurer, 0, 120, display, undefined, cursor)
  assert.equal(next.pageBreaks?.length ?? 0, 0)
  assert.equal(rendered(next.lines), 'BE')
  const layout = layoutDocument(documentWith([block]), measurer)
  assert.deepEqual(layout.tableFragments.map(part => part.page), [0, 1])
  assert.equal(rendered(layout.lines.filter(line => !line.page)), 'ACD')
  assert.equal(rendered(layout.lines.filter(line => line.page === 1)), 'BE')
  assert.deepEqual(block, source)
})

test('manual breaks keep a picture, its input anchor and a decorated sibling on the same physical continuation', () => {
  const block = tableBlock('mixed-breaks', 1, 2), row = tableForBlock(block).rows[0]
  const picture = { ...paragraph('photo', ''), type: 'image', runs: [], metadata: {
    pictureInputAnchor: true, anchorBlockId: 'input', anchorOffset: 0,
    image: { src: 'test-picture', alt: 'Photo', width: 30, height: 24, wrappingStyle: 'inline' } } }
  const quote = { ...paragraph('quoted', ''), type: 'quote', children: [paragraph('inside', 'D')] }
  row.cells[0].blocks = [paragraph('first', 'A'), cellPageBoundary('left-break'), paragraph('input', ''), picture]
  row.cells[1].blocks = [paragraph('second', 'B'), paragraph('third', 'C'), cellPageBoundary('right-break'), quote]
  const source = copy(block)
  const measured = measureDocumentTable(block, 260, new Map(), measurer, 0, 120)
  assert.deepEqual(measured.pageBreaks.map(item => item.at), [48, 48])
  const layout = layoutDocument(documentWith([block]), measurer)
  assert.deepEqual(layout.tableFragments.map(item => item.page), [0, 1])
  assert.equal(rendered(layout.lines.filter(line => !line.page)), 'ABC')
  const [image] = layout.images
  const anchor = layout.lines.find(line => line.pictureInputAnchorImageId === picture.id)
  assert.deepEqual([image.page, image.width, image.height], [1, 30, 24])
  assert.equal(anchor.page, image.page)
  assert.ok(anchor.y >= image.y && anchor.y + anchor.height <= image.y + image.height)
  assert.equal(layout.containers.find(frame => frame.blockId === quote.id).page, 1)
  assert.deepEqual(block, source)
})

test('coincident nested cell breaks keep all source markers but consume a single parent page', () => {
  const outer = tableBlock('enclosing', 1, 2), inner = tableBlock('child', 1, 2)
  const [nested, peer] = tableForBlock(outer).rows[0].cells
  tableForBlock(inner).columnWidths = [42, 42]
  nested.blocks = [inner]
  for (const [index, cell] of tableForBlock(inner).rows[0].cells.entries()) {
    cell.blocks = [paragraph(`open-${index}`, 'x'), cellPageBoundary(`child-${index}`), paragraph(`end-${index}`, String(index))]
  }
  peer.blocks = [paragraph('peer-open', 'A'), paragraph('peer-more', 'B'), cellPageBoundary('peer-break'), paragraph('peer-end', 'C')]
  const source = copy(outer)
  const measured = measureDocumentTable(outer, 260, new Map(), measurer, 0, 120)
  assert.deepEqual(measured.pageBreaks.map(item => item.at), [48, 48, 48])
  const { rows, height } = measured.tables.find(table => table.tableId === inner.id)
  assert.equal(rows[0].height, height)
  const cursor = captureMarkContinuation(outer, measured, 48)
  const child = cursor.content.tables.get(inner.id)
  assert.ok(cursor.content.complete.has('peer-break'))
  assert.ok(child.content.complete.has('child-0') && child.content.complete.has('child-1'))
  const next = measureDocumentTable(outer, 220, new Map(), measurer, 0, 120, undefined, undefined, cursor)
  assert.equal(next.pageBreaks?.length ?? 0, 0)
  assert.equal(rendered(next.lines), '01C')
  const layout = layoutDocument(documentWith([outer]), measurer)
  for (const id of [outer.id, inner.id]) {
    assert.deepEqual(layout.tableFragments.filter(item => item.tableId === id).map(item => item.page), [0, 1])
  }
  assert.equal(rendered(layout.lines.filter(line => !line.page)), 'xxAB')
  assert.equal(rendered(layout.lines.filter(line => line.page === 1)), '01C')
  assert.deepEqual(outer, source)
})

test('cell column breaks start a common page even if the later column has the shorter prefix', () => {
  const block = tableBlock('page-columns', 1, 1), table = tableForBlock(block)
  table.columnWidths = [230]
  const columns = [
    { id: 'left', widthRatio: 1, blocks: [paragraph('left-a', 'A'), paragraph('left-b', 'B'),
      cellPageBoundary('left-page'), paragraph('left-end', 'C')] },
    { id: 'right', widthRatio: 1, blocks: [paragraph('right-a', 'D'),
      cellPageBoundary('right-page'), paragraph('right-end', 'E')] },
  ]
  table.rows[0].cells[0].blocks = [paragraph('opening', 'P'), { ...paragraph('columns', ''), type: 'columns',
    columns: { version: 1, gap: 4, horizontalPadding: 0, minHeight: 0, layout: 'fixed', responsive: 'shrink', columns } }]
  const source = copy(block)
  const measure = (width, cursor) => measureDocumentTable(block, width, new Map(), measurer, 0, 120, undefined, undefined, cursor)
  const measured = measure(260)
  assert.deepEqual(measured.pageBreaks, [{ blockId: 'left-page', at: 68 }, { blockId: 'right-page', at: 68 }])
  const cursor = captureMarkContinuation(block, measured, 68)
  assert.ok(cursor.content.complete.has('left-page') && cursor.content.complete.has('right-page'))
  const next = measure(180, cursor)
  assert.equal(next.pageBreaks?.length ?? 0, 0)
  assert.equal(rendered(next.lines), 'CE')
  assert.equal(next.lines[0].y, next.lines[1].y)
  const layout = layoutDocument(documentWith([block]), measurer)
  assert.deepEqual(layout.tableFragments.map(item => item.page), [0, 1])
  assert.equal(rendered(layout.lines.filter(line => !line.page)), 'PABD')
  assert.equal(rendered(layout.lines.filter(line => line.page === 1)), 'CE')
  assert.deepEqual(block, source)
})

test('a completed stacked column leaves no repeated minimum height or leading gap on reflow', () => {
  const block = tableBlock('stacked-columns', 1, 1), table = tableForBlock(block)
  const columns = [
    { id: 'top', minWidth: 90, widthRatio: 1, blocks: [paragraph('first-stack', 'A')] },
    { id: 'lower', minWidth: 90, widthRatio: 1, blocks: [paragraph('next-stack', 'B'),
      cellPageBoundary('stack-break'), paragraph('stack-tail', 'C')] },
  ]
  table.rows[0].cells[0].blocks = [{ ...paragraph('stack', ''), type: 'columns',
    columns: { version: 1, gap: 8, horizontalPadding: 0, minHeight: 32, layout: 'fixed', responsive: 'stack', columns } }]
  const measured = measureDocumentTable(block, 240, new Map(), measurer, 0, 120)
  const cursor = captureMarkContinuation(block, measured, measured.pageBreaks[0].at)
  const next = measureDocumentTable(block, 160, new Map(), measurer, 0, 120, undefined, undefined, cursor)
  assert.equal(rendered(next.lines), 'C')
  assert.equal(next.lines[0].y, next.containers.find(frame => frame.blockId === 'stack').y)
})

for (const resumed of [false, true]) test(`a spanning owner shares its current row's explicit pages (resumed=${resumed})`, () => {
  const block = tableBlock('span-pages', 2, 2), table = tableForBlock(block)
  const owner = table.rows[0].cells[0]
  owner.rowSpan = 2
  table.rows[1].cells.shift()
  owner.blocks = [paragraph('owner-before', 'A'), cellPageBoundary('owner-page'), paragraph('owner-after', 'B')]
  const row = resumed ? 1 : 0
  table.rows[row].cells.at(-1).blocks = [paragraph('peer-first', 'C'), paragraph('peer-more', 'D'),
    cellPageBoundary('peer-page'), paragraph('peer-after', 'E')]
  const cursor = resumed ? { row: 1, rowId: table.rows[1].id, consumedHeight: 0,
    content: { complete: new Set(), paragraphs: new Map(), started: new Set(), tables: new Map() } } : undefined
  const before = copy(block)
  const result = measureDocumentTable(block, 260, new Map(), measurer, 0, 120, undefined, undefined, cursor)
  const start = result.rowStarts[row]
  assert.deepEqual(result.pageBreaks.map(boundary => boundary.at - start), [48, 48])
  const tails = result.lines.filter(line => ['owner-after', 'peer-after'].includes(line.target.cellBlockId))
  assert.deepEqual(tails.map(line => line.y - start), [52, 52])
  const next = captureMarkContinuation(block, result, start + 48, cursor)
  assert.ok(next.content.complete.has('owner-page') && next.content.complete.has('peer-page'))
  assert.deepEqual(block, before)
})

test('a nested manual break propagates through the outer row and a marker-only prefix does not add a page', () => {
  const outer = tableBlock('outer-break', 1, 1), inner = tableBlock('inner-break', 1, 1)
  tableForBlock(outer).rows[0].cells[0].blocks = [inner]
  tableForBlock(inner).rows[0].cells[0].blocks = [cellPageBoundary('leading'), paragraph('before', 'A'),
    cellPageBoundary('manual'), cellPageBoundary('duplicate'), paragraph('after', 'B'), cellPageBoundary('trailing')]
  const measurement = measureDocumentTable(outer, 260, new Map(), measurer)
  assert.deepEqual(measurement.pageBreaks.map(item => item.blockId), ['manual'])
  const layout = layoutDocument(documentWith([outer]), measurer)
  for (const id of [outer.id, inner.id]) assert.deepEqual(layout.tableFragments.filter(part => part.tableId === id).map(part => part.page), [0, 1])
  assert.deepEqual(layout.lines.map(line => [line.page, rendered([line])]), [[0, 'A'], [1, 'B']])
})

for (const align of ['center', 'bottom']) test(`cell ${align} alignment keeps page and margin floats fixed through a split`, () => {
  const block = tableBlock('anchored', 1, 1), row = tableForBlock(block).rows[0]
  row.heightRule = 'atLeast'
  row.height = 100
  row.allowSplit = true
  const cell = row.cells[0]
  const pictures = [0, 1, 2, 3].map(relativeFrom => ({ ...paragraph(`anchor-${relativeFrom}`, ''), type: 'image', runs: [],
    metadata: { image: { src: 'test-picture', alt: 'anchor', width: 8, height: 8,
      positionV: { relativeFrom, posOffset: 2 }, wrappingStyle: 'behindText' } } }))
  cell.blocks = [...pictures, paragraph('aligned-text', 'A')]
  const measure = () => measureDocumentTable(block, 260, new Map(), measurer, 0, 120)
  const top = measure()
  cell.style.verticalAlign = align
  const positioned = measure()
  const delta = positioned.lines[0].y - top.lines[0].y
  assert.ok(delta > 0)
  assert.deepEqual(positioned.images.map((image, i) => image.y - top.images[i].y), [0, delta, delta, 0])
  const split = topAlignDocumentTableRow(positioned, 0)
  assert.equal(split.lines[0].y, top.lines[0].y)
  assert.deepEqual(split.images.map(image => image.y), top.images.map(image => image.y))
  assert.deepEqual(split.indivisible.filter(item => item.kind === 'image').map(item => item.start),
    top.indivisible.filter(item => item.kind === 'image').map(item => item.start))
  assert.notEqual(positioned.lines[0].y, split.lines[0].y)
})

test('page-relative group and chart origins compensate for alignment without changing author offsets', () => {
  const placement = relativeFrom => ({ wrappingStyle: 'inFrontOfText', positionV: { relativeFrom } })
  const origin = { dx: 2, dy: 14 }
  const line = { glyphs: [
    { shapeAtom: { origin, shape: { placement: placement(3) } } },
    { chartAtom: { origin, chart: { placement: placement(0) } } },
    { imageAtom: { origin, image: placement(1), group: { placement: placement(0) } } },
    { shapeAtom: { origin, shape: { placement: placement(0) }, group: { placement: placement(2) } } },
  ] }
  const before = copy(line)
  alignCellDrawings(line, 12)
  assert.deepEqual(line.glyphs.map(glyph => (glyph.shapeAtom ?? glyph.chartAtom ?? glyph.imageAtom).origin.dy), [2, 2, 2, 14])
  assert.deepEqual(origin, { dx: 2, dy: 14 })
  alignCellDrawings(line, -12)
  assert.deepEqual(line, before)
})

for (const align of ['top', 'center', 'bottom']) for (const split of [true, false]) {
  test(`short first page keeps fitting rows with ${align} alignment according to split policy (split=${split})`, () => {
    const block = tableBlock('alignment-cut', 1, 2), row = tableForBlock(block).rows[0]
    row.allowSplit = split
    row.cells[0].blocks = [paragraph('short', 'S')]
    row.cells[0].style.verticalAlign = align
    row.cells[1].blocks = Array.from({ length: 5 }, (_, i) => paragraph(`peer-${i}`, `L${i}`))
    const source = copy(block)
    const layout = layoutDocument(documentWith([paragraph('prefix-1', 'x'), paragraph('prefix-2', 'y'), paragraph('prefix-3', 'z'), block]), measurer)
    const first = layout.lines.find(line => line.target.cellBlockId === 'short')
    const peer = layout.lines.find(line => line.target.cellBlockId === 'peer-0')
    assert.equal(first.page, split && align === 'top' ? 0 : 1)
    assert.equal(first.y - peer.y, align === 'top' ? 0 : align === 'center' ? 40 : 80)
    const last = layout.lines.find(line => line.target.cellBlockId === 'peer-4')
    assert.equal(last.page, 1)
    assert.equal(first.page, peer.page)
    assert.equal(first.glyphs[0].y - peer.glyphs[0].y, first.y - peer.y)
    assert.equal(layout.lines.filter(line => line.target.cellBlockId === 'short').length, 1)
    assert.equal(rendered(layout.lines.filter(line => line.target.cellBlockId?.startsWith('peer-'))), 'L0L1L2L3L4')
    assert.deepEqual(block, source)
  })
}

for (const first of [true, false]) for (const traditional of [true, false]) {
  test(`table overflow allowance is bounded by compatibility and physical row (initial=${first}, traditional=${traditional})`, () => {
    const tolerance = first ? 12 : 4
    for (const excess of [tolerance, tolerance + 0.25]) {
      const block = tableBlock('overflow-table', first ? 1 : 2, 1), table = tableForBlock(block)
      if (!first) Object.assign(table.rows[0], { heightRule: 'exact', height: 40 })
      Object.assign(table.rows.at(-1), { heightRule: 'exact', height: 80 + excess })
      const model = documentWith(first ? [paragraph('p1', 'x'), paragraph('p2', 'y'), block] : [block])
      withPaginationFlavor(model, traditional)
      const layout = layoutDocument(model, measurer)
      const line = layout.lines.find(line => line.target.cellBlockId === table.rows.at(-1).cells[0].blocks[0].id)
      assert.equal(line.page, traditional && excess <= tolerance ? 0 : 1)
      assert.equal(table.rows.at(-1).height, 80 + excess)
    }
  })
}

test('trailing cell paragraph spacing prevents a traditional overflow allowance', () => {
  const block = tableBlock('overflow-spacing', 1, 1), row = tableForBlock(block).rows[0]
  Object.assign(row, { heightRule: 'exact', height: 102 })
  row.cells[0].blocks[0].style.spaceAfter = 2
  const model = documentWith([paragraph('prefix', 'x'), block])
  model.metadata = { ...model.metadata, documentFlavor: 1 }
  assert.equal(layoutDocument(model, measurer).tableFragments[0].page, 1)
})

test('staggered cell lines keep their own last fitting line and continuation origin', () => {
  const block = tableBlock('staggered-lines', 1, 3), row = tableForBlock(block).rows[0]
  const groups = [[45, 4], [20, 8], [25, 6]]
  groups.forEach(([height, count], c) => {
    row.cells[c].blocks = Array.from({ length: count }, (_, i) => {
      const line = paragraph(`cell-${c}-${i}`, `${c}:${i}`)
      line.style.lineHeight = height
      return line
    })
  })
  const source = copy(block), layout = layoutDocument(documentWith([block]), measurer)
  const lookup = id => layout.lines.find(line => line.target.cellBlockId === id)
  // At source y=120 the crossing lines start at 94, 104 and 104.
  assert.equal(lookup('cell-0-1').page, 0)
  assert.equal(lookup('cell-1-4').page, 0)
  assert.equal(lookup('cell-2-3').page, 0)
  const next = ['cell-0-2', 'cell-1-5', 'cell-2-4'].map(lookup)
  assert.deepEqual(next.map(line => line.page), [1, 1, 1])
  assert.equal(new Set(next.map(line => line.y)).size, 1)
  const ids = layout.lines.map(line => line.target.cellBlockId)
  for (const cell of row.cells) for (const paragraph of cell.blocks) assert.equal(ids.filter(id => id === paragraph.id).length, 1)
  assert.deepEqual(block, source)
})

test('short crossing cells consume existing row slack before extending the next row origin', () => {
  const block = tableBlock('row-slack', 2, 2), table = tableForBlock(block)
  const row = table.rows[0]
  row.cells[0].blocks = Array.from({ length: 3 }, (_, i) => {
    const item = paragraph(`wide-line-${i}`, 'A')
    item.style.lineHeight = 45
    return item
  })
  row.cells[1].blocks = Array.from({ length: 9 }, (_, i) => paragraph(`long-cell-${i}`, 'B'))
  Object.assign(table.rows[1], { heightRule: 'exact', height: 32 })
  const layout = layoutDocument(documentWith([block]), measurer)
  // Short column needs 143 + 26. Long column needs 188 + 16.
  // Only the latter determines the row end on page two.
  const next = layout.lines.find(line => line.target.cellBlockId === 'row-slack-p-1-0')
  assert.equal(next.page, 1)
  assert.equal(next.y, layout.pages[1].content.y + 204 - 120 + 4)
  assert.equal(layout.tableFragments.length, 2)
})


test('a vertical merge across the first header repeats only the leading flagged row', () => {
  const block = tableBlock('crossing-header', 6, 2), table = tableForBlock(block)
  table.rows[0].cells[0].rowSpan = 2
  table.rows[1].cells.shift()
  table.headerRowCount = 1
  for (const row of table.rows) Object.assign(row, { heightRule: 'exact', height: 36 })
  const layout = layoutDocument(documentWith([block]), measurer)
  const copies = layout.tableFragments.filter(fragment => fragment.repeatedHeader)
  assert.ok(copies.length > 0)
  for (const fragment of copies) {
    assert.deepEqual(documentTableFragmentRows(fragment).map(row => row.row), [0])
    assert.equal(fragment.sourceEnd, 36)
  }
  assert.equal(layout.lines.filter(line => line.target.cellBlockId === 'crossing-header-p-1-1').length, 1)
  assert.equal(layout.lines.filter(line => line.target.cellBlockId === 'crossing-header-p-0-1').length, 1 + copies.length)
  assert.equal(table.rows[0].cells[0].rowSpan, 2)
})

test('row margin exceptions move only the affected text and explicit zero takes precedence', () => {
  const block = tableBlock('margins', 2, 2), table = tableForBlock(block)
  table.rows[1].cellMargin = { left: 12, top: 0 }
  table.rows[1].cells[1].style.margin = { left: 0, right: 0, top: 0, bottom: 0 }
  table.rows[1].cells[1].style.marginSides = ['left']
  const layout = layoutDocument(documentWith([block]), measurer)
  const line = (row, column) => layout.pageContent[0].lines.find(item => item.tableCellId === table.rows[row].cells[column].id)
  assert.equal(line(1, 0).x - line(0, 0).x, 8)
  assert.equal(line(1, 1).x - line(0, 1).x, -4)
})
