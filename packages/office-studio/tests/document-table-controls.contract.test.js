import { documentTableDropBands, documentTableParagraphDrop } from '../src/features/document/layout/document-table-drop.ts'
import { documentTableCanvasPopupAnchor, documentTableContextContains, documentTableHeaderHit } from '../src/features/document/layout/document-table-interaction.ts'
// Deferred Docs table-control contracts. No execution in the implementation batch.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { documentTableLiveResize, documentTableRangeDrop, documentTableDropChangesOrder, documentTableHeaderDrop, documentTableResizeGuide, documentTableRowHeaderInsert, documentTableControlSlices, documentTableControlTarget, documentTableControlOcclusions, documentTableControlIntervals, documentTableResizeSegments } from '../src/features/document/layout/document-table-controls.ts'

const fragment = { tableId: 'control', depth: 0, page: 0, x: 10, y: 20, width: 300, height: 90,
  rows: [0, 1, 2].map(row => ({ row, y: 20 + row * 30, height: 30 })), columnWidths: [100, 100, 100] }

test('seam subtraction coalesces overlaps, ignores zero spans and keeps disconnected intervals', () => {
  const blocks = [{ start: 80, end: 100 }, { start: 15, end: 20 }, { start: 10, end: 18 }, { start: 40, end: 40 }]
  assert.deepEqual(documentTableControlIntervals(12, 90, blocks), [{ start: 20, end: 80 }])
  assert.deepEqual(documentTableControlIntervals(15, 18, blocks), [])
  assert.equal(blocks[0].start, 80)
})

test('merged columns block only the rows they span; unrelated seams remain usable', () => {
  const segments = documentTableResizeSegments(fragment, { anchors: [{ row: 1, column: 0, rowSpan: 1, colSpan: 2 }] })
  assert.deepEqual(segments.column(0), [{ start: 20, end: 50 }, { start: 80, end: 110 }])
  assert.deepEqual(segments.column(1), [{ start: 20, end: 110 }])
  assert.deepEqual(segments.row(1), [{ start: 10, end: 310 }])
})

test('merged continuation clips both kinds of resize seam to the visible slice', () => {
  const strip = { ...fragment, rows: fragment.rows.slice(1), clip: { x: 55, y: 60, width: 215, height: 42 } }
  const segments = documentTableResizeSegments(strip, { anchors: [{ row: 0, column: 0, rowSpan: 3, colSpan: 2 }] })
  assert.deepEqual(segments.column(0), [])
  assert.deepEqual(segments.column(1), [{ start: 60, end: 102 }])
  assert.deepEqual(segments.row(1), [{ start: 210, end: 270 }])
  assert.deepEqual(segments.row(2), [{ start: 55, end: 270 }])
})


test('paragraph ink splits row controls but only neighboring tables split a column control', () => {
  const active = { ...fragment, x: 50, y: 60 }
  const neighbor = { ...fragment, tableId: 'neighbor', x: 120, y: 25, width: 35, height: 35 }
  const line = (x, y, text) => ({ x, y, width: 25, height: 10, glyphs: [{ x, text, width: 25 }] })
  const layout = { tableFragments: [active, neighbor], pageContent: [{ lines: [line(28, 75, 'A'), line(30, 90, ' '),
    line(70, 50, 'B'), { ...line(24, 65, 'C'), tableCellId: 'not-body' }] }] }
  const visible = documentTableControlOcclusions(layout, active, 1)
  assert.deepEqual(visible.header('row', 60, 100), [{ start: 60, end: 75 }, { start: 85, end: 100 }])
  assert.deepEqual(visible.header('column', 50, 180), [{ start: 50, end: 120 }, { start: 155, end: 180 }])
  assert.equal(visible.insert('row', 80), false)
  assert.equal(visible.insert('column', 80), true)
  assert.equal(visible.insert('column', 130), false)
  const nested = documentTableControlOcclusions(layout, { ...active, depth: 1 }, 1)
  assert.deepEqual(nested.header('column', 50, 180), [{ start: 50, end: 180 }])
  assert.equal(nested.insert('row', 80), true)
})

test('control occlusion respects zoom, physical page, host and clipped table bounds', () => {
  const active = { ...fragment, x: 50, y: 60 }
  const neighbor = { ...fragment, tableId: 'neighbor', x: 20, y: 30, width: 110, height: 50 }
  const layout = { tableFragments: [{ ...neighbor, page: 1 }, { ...neighbor, host: { kind: 'story', sectionId: 'first', story: 'footer' } },
    { ...neighbor, clip: { x: 90, y: 45, width: 12, height: 9 } }], pageContent: [{ lines: [] }] }
  assert.deepEqual(documentTableControlOcclusions(layout, active, 1).header('column', 50, 180),
    [{ start: 50, end: 90 }, { start: 102, end: 180 }])
  assert.deepEqual(documentTableControlOcclusions(layout, active, 2).header('column', 50, 180), [{ start: 50, end: 180 }])
})

test('hover margins stay in CSS pixels around the clipped body and never extend below it', () => {
  const clipped = { ...fragment, clip: { x: 100, y: 55, width: 100, height: 40 } }
  const target = (x, y) => documentTableControlTarget([clipped], { x, y }, 2)
  assert.equal(target(92, 44), clipped)
  assert.equal(target(91.9, 60), undefined)
  assert.equal(target(110, 43.9), undefined)
  assert.equal(target(203, 60), clipped)
  assert.equal(target(203.1, 60), undefined)
  assert.equal(target(120, 95.1), undefined)
})

test('desktop control ownership follows body order, deeper controls and the live active zone', () => {
  const other = { ...fragment, x: 90, y: 45, tableId: 'other' }
  const nested = { ...other, depth: 1 }
  const point = { x: 81, y: 60 }
  assert.equal(documentTableControlTarget([fragment, other], point, 1), fragment)
  assert.equal(documentTableControlTarget([fragment, other], point, 1, other), other)
  assert.equal(documentTableControlTarget([fragment, other], point, 1, { ...other }), fragment)
  assert.equal(documentTableControlTarget([fragment, nested], point, 1), nested)
  assert.equal(documentTableControlTarget([fragment, other], { x: 100, y: 60 }, 1, fragment), other)
  assert.equal(documentTableControlTarget([fragment, { ...nested, page: 1 }], point, 1), fragment)
})

const repeat = { ...fragment, repeatedHeader: true, height: 30, page: 1 }
const continuation = { ...fragment, page: 1, y: 50, height: 50, sourceStart: 156, continuedBefore: true,
  rows: [{ row: 5, y: 50, height: 30, contentHeight: 75 }, { row: 6, y: 80, height: 45 }] }

test('desktop repeat and continuation share one control slice with sparse logical indices', () => {
  const slices = documentTableControlSlices([fragment, repeat, continuation])
  assert.equal(slices.length, 2)
  const slice = slices[1]
  assert.deepEqual(slice.rows.map(row => row.row), [0, 5, 6])
  assert.equal(slice.rows[1].contentHeight, 75)
  assert.equal(slice.rows[2].height, 45)
  assert.equal(slice.sourceStart, 156)
  assert.equal(slice.y, 20)
  assert.equal(slice.height, 80)
  const seams = documentTableResizeSegments(slice, { anchors: [{ row: 3, column: 0, rowSpan: 3, colSpan: 2 }] })
  assert.deepEqual(seams.column(0), [{ start: 20, end: 50 }, { start: 80, end: 100 }])
  assert.deepEqual(seams.row(0), [{ start: 10, end: 310 }])
  assert.equal(repeat.rows.length, 3)
})

test('desktop grouping leaves other columns, gaps, mismatched widths and stories independent', () => {
  for (const change of [{ column: 1 }, { y: 55 }, { columnWidths: [90, 110, 100] }, { page: 2 },
    { host: { kind: 'story', story: 'header', sectionId: 's' } }]) {
    const strips = [repeat, { ...continuation, ...change }]
    assert.deepEqual(documentTableControlSlices(strips), strips)
  }
})

test('column insert hits clip at viewport edges while row hits are outside the visible left edge', () => {
  const occlusion = documentTableControlOcclusions({ tableFragments: [], pageContent: [] }, fragment, 1)
  assert.deepEqual(occlusion.insertBox('column', 10), { x: 10, y: 0, width: 3, height: 6 })
  assert.deepEqual(occlusion.insertBox('column', 110), { x: 107, y: 0, width: 6, height: 6 })
  assert.deepEqual(occlusion.insertBox('column', 310), { x: 307, y: 0, width: 3, height: 6 })
  assert.equal(occlusion.insertBox('column', 5), undefined)
  assert.deepEqual(occlusion.insertBox('row', 50), { x: -7, y: 47, width: 6, height: 6 })
})

test('the row header bottom insertion band scales with zoom and is bounded by the visible segment', () => {
  const header = { start: 20, end: 40 }
  assert.equal(documentTableRowHeaderInsert(header, 37, 2), true)
  assert.equal(documentTableRowHeaderInsert(header, 36.9, 2), false)
  assert.equal(documentTableRowHeaderInsert(header, 41, 1), false)
  assert.equal(documentTableRowHeaderInsert({ start: 38, end: 40 }, 37, 1), false)
})

test('resize preview stays on the pressed run and intersects the projected table', () => {
  const clipped = { ...fragment, clip: { x: 90, y: 35, width: 140, height: 65 } }
  assert.deepEqual(documentTableResizeGuide(clipped, 'column', 135, { start: 20, end: 50 }),
    { x1: 135, y1: 35, x2: 135, y2: 50 })
  assert.deepEqual(documentTableResizeGuide(clipped, 'row', 87, { start: 210, end: 310 }),
    { x1: 210, y1: 87, x2: 230, y2: 87 })
  assert.equal(documentTableResizeGuide(clipped, 'row', 87, { start: 10, end: 60 }), undefined)
})

test('row header drops use the active slice and retain the preceding source row at the repeated seam', () => {
  const slice = documentTableControlSlices([repeat, continuation])[0]
  assert.deepEqual(documentTableHeaderDrop(slice, 'row', { x: -300, y: 50 }), {
    index: 0, before: false, guide: { x1: 10, x2: 310, y1: 50, y2: 50 } })
  assert.equal(documentTableHeaderDrop(slice, 'row', { x: -100, y: 51 }).index, 5)
  assert.equal(documentTableHeaderDrop(slice, 'row', { x: 100, y: 101 }), undefined)
})

test('column header drop ignores Y and keeps uncut midpoints for partial columns', () => {
  const clipped = { ...fragment, clip: { x: 70, y: 30, width: 175, height: 46 } }
  assert.equal(documentTableHeaderDrop(clipped, 'column', { x: 69, y: 40 }), undefined)
  assert.deepEqual(documentTableHeaderDrop(clipped, 'column', { x: 71, y: -200 }), {
    index: 0, before: false, guide: { x1: 110, x2: 110, y1: 30, y2: 76 } })
  assert.equal(documentTableHeaderDrop(clipped, 'column', { x: 110, y: 200 }).index, 0)
})

test('right-click on text or blank space inside a selected cell preserves the structural owner', () => {
  const view = { tableId: 'control', kind: 'range', range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 } }
  const hit = { fragment, cell: { row: 1, columnIndex: 1 } }
  assert.equal(documentTableContextContains(view, hit), true)
  assert.equal(documentTableContextContains(view, { ...hit, cell: { row: 1, columnIndex: 2 } }), false)
  assert.equal(documentTableContextContains({ ...view, tableId: 'other' }, hit), false)
  assert.equal(documentTableContextContains(undefined, hit), false)
})

test('header drag selection keeps closed physical edges and ignores the orthogonal axis', () => {
  const slice = documentTableControlSlices([repeat, continuation])[0]
  assert.equal(documentTableHeaderHit([slice], 'row', -50, 50).index, 0)
  assert.equal(documentTableHeaderHit([slice], 'row', 350, 100).index, 6)
  assert.equal(documentTableHeaderHit([slice], 'row', 100, 101), undefined)
  assert.equal(documentTableHeaderHit([slice], 'column', 110, -40).index, 0)
  assert.equal(documentTableHeaderHit([slice], 'column', 310, 180).index, 2)
})

test('floating anchor keeps full cell coordinates through partial canvas clipping and uses CSS exit margins', () => {
  const view = { tableId: 'control', kind: 'cell', pageAffinity: 0,
    range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } }
  const anchor = (x, y) => documentTableCanvasPopupAnchor([fragment], view, { x, y }, { width: 200, height: 120 }, 2)
  assert.deepEqual(anchor(-75, 0), { x: -55, y: 40, width: 200, height: 60 })
  assert.equal(anchor(-221, 0), undefined)
  assert.equal(anchor(0, -108).y, -68)
  assert.equal(anchor(0, -109), undefined)
  assert.equal(anchor(0, 108).y, 148)
  assert.equal(anchor(0, 109), undefined)
})


test('whole-table move resolves paragraph midpoints, not glyphs, sibling stories or cell text', () => {
  const line = (blockId, y) => ({ target: { blockId }, page: 0, x: 130, y, width: 23, height: 20 })
  const layout = { pages: [{ index: 0, sections: [], content: { x: 20, y: 10, width: 360, height: 500 } }],
    lines: [line('one', 10), line('one', 30), { ...line('other', 60), tableCellId: 'cell' },
      { ...line('story', 70), host: { kind: 'story', sectionId: 'section', story: 'header' } }, line('two', 90)] }
  const bands = documentTableDropBands(layout)
  const drop = y => documentTableParagraphDrop(layout, bands, fragment, { x: 320, y })
  assert.deepEqual(drop(30), { targetBlockId: 'one', position: 'before', guide: { x1: 20, x2: 380, y1: 10, y2: 10 } })
  assert.equal(drop(30.01).targetBlockId, 'two')
  assert.equal(drop(65).guide.y1, 90)
  assert.equal(drop(100).position, 'before')
  assert.equal(drop(101).position, 'after')
  assert.equal(drop(101).guide.y1, 110)
  assert.equal(documentTableParagraphDrop(layout, [], fragment, { x: 30, y: 50 }), undefined)
})


test('range handle tracks the adjacent column fragment and uses the clipped guide on an exact seam', () => {
  const other = { ...fragment, column: 1, x: 400, rows: fragment.rows.map(item => ({ ...item, row: item.row + 3 })),
    clip: { x: 450, y: 20, width: 140, height: 90 } }
  const wrong = { ...other, host: { kind: 'note', noteKind: 'endnote', noteId: 'n' } }
  const drop = documentTableRangeDrop([fragment, other, wrong], fragment, 'row', { x: 465, y: 50 })
  assert.deepEqual(drop, { index: 3, before: false, guide: { x1: 450, y1: 50, x2: 590, y2: 50 } })
  assert.equal(documentTableRangeDrop([wrong], fragment, 'row', { x: 460, y: 40 }), undefined)
  assert.equal(documentTableRangeDrop([other], fragment, 'column', { x: 602, y: 50 }), undefined)
  assert.equal(documentTableDropChangesOrder(2, 4, { index: 5, before: true }), false)
  assert.equal(documentTableDropChangesOrder(2, 4, { index: 1, before: false }), false)
  assert.equal(documentTableDropChangesOrder(2, 4, { index: 3, before: false }), false)
  assert.equal(documentTableDropChangesOrder(2, 4, { index: 5, before: false }), true)
})


test('a captured resize strip follows its projected table and cancels stale or hidden segments', () => {
  const moved = { ...fragment, x: -40, clip: { x: 20, y: 20, width: 140, height: 90 } }
  const seam = { start: 80, end: 160 }
  assert.deepEqual(documentTableLiveResize(fragment, moved, 'row', 0, seam), { edge: 50, segment: { start: 30, end: 110 } })
  assert.equal(documentTableLiveResize(fragment, moved, 'row', 0, { start: 10, end: 60 }), undefined)
  assert.equal(documentTableLiveResize(fragment, moved, 'column', 0, { start: 25, end: 80 }).edge, 60)
  assert.equal(documentTableLiveResize(fragment, { ...moved, columnWidths: [80, 120, 100] }, 'column', 0, seam), undefined)
  assert.equal(documentTableLiveResize(fragment, { ...moved, column: 3 }, 'row', 0, seam), undefined)
})
