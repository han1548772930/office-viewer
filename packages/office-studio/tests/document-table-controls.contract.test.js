// Deferred Docs table-control contracts. No execution in the implementation batch.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { documentTableControlOcclusions, documentTableControlIntervals, documentTableResizeSegments } from '../src/features/document/layout/document-table-controls.ts'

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
