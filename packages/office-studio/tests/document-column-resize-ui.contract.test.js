import assert from 'node:assert/strict'
import { test } from 'vitest'
import { resizeDocumentColumnBoundary, documentColumnResizeLabels, documentColumnResizeBands } from '../src/features/document/controllers/document-structured-canvas.ts'
import { documentColumnWidths } from '../src/features/document/model/document-structural-geometry.ts'

const group = { gap: 12, responsive: 'stack', columns: ['a', 'b', 'c'].map(id => ({ id, widthRatio: 1 })) }
const frame = { x: 10, y: 5, width: 324, height: 40, columnGroup: { columnIds: ['a', 'b', 'c'], ...documentColumnWidths(group, 324) } }

test('resize starts at a gap midpoint with a 12-unit hit band, minimum height and fragment clipping', () => {
  const [first, second] = documentColumnResizeBands(frame)
  assert.deepEqual([first.x, first.left, first.width, first.top, first.height, second.x], [116, 110, 12, 5, 72, 228])
  const clipped = documentColumnResizeBands({ ...frame, clip: { x: 114, y: 15, width: 50, height: 20 } })
  assert.equal(clipped.length, 1)
  assert.deepEqual([clipped[0].left, clipped[0].width, clipped[0].top, clipped[0].height], [114, 8, 15, 20])
  assert.deepEqual(documentColumnResizeBands({ ...frame, columnGroup: { ...frame.columnGroup, stacked: true } }), [])
})

test('drag uses physical width weights, applies explicit minimums and rejects a zero-width mutation', () => {
  const preview = resizeDocumentColumnBoundary(group, frame, 0, -90)
  assert.deepEqual(preview.widthRatios, [10, 190, 100])
  assert.equal(preview.guideX, 26)
  const constrained = { ...group, columns: group.columns.map(column => ({ ...column, minWidth: 40 })) }
  assert.deepEqual(resizeDocumentColumnBoundary(constrained, frame, 1, 90).widthRatios, [100, 160, 40])
  assert.equal(resizeDocumentColumnBoundary(group, frame, 0, -100), undefined)
  assert.equal(resizeDocumentColumnBoundary(group, frame, 1, Infinity), undefined)
  assert.deepEqual(group.columns.map(column => column.widthRatio), [1, 1, 1])
})

test('stacking follows explicit minimums and gaps, label rounding assigns the remainder to the last column', () => {
  assert.equal(documentColumnWidths(group, 24).stacked, false)
  assert.equal(documentColumnWidths(group, 23).stacked, true)
  assert.deepEqual(documentColumnResizeLabels([1, 1, 1]), [33, 33, 34])
  assert.deepEqual(documentColumnResizeLabels([0, 0]), [])
})
