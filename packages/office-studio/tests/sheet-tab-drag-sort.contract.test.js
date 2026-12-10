import assert from 'node:assert/strict'
import { test } from 'vitest'
import { sheetTabDragSort, sheetTabDragTargetOrder } from '../src/features/sheet-workbench/sheet-tab-drag-sort.ts'

const items = [{ id: 'a', left: 0, width: 80 }, { id: 'b', left: 90, width: 40 }, { id: 'c', left: 140, width: 120 }]

test('tab dragging crosses adjacent midlines with the moving edge and shifts by the source width', () => {
  assert.deepEqual(sheetTabDragSort(items, 0, 30), { targetIndex: 0, offsets: [30, 0, 0] })
  assert.deepEqual(sheetTabDragSort(items, 0, 31), { targetIndex: 1, offsets: [31, -80, 0] })
  assert.deepEqual(sheetTabDragSort(items, 0, 120), { targetIndex: 1, offsets: [120, -80, 0] })
  assert.deepEqual(sheetTabDragSort(items, 0, 121), { targetIndex: 2, offsets: [121, -80, -80] })
  assert.deepEqual(sheetTabDragSort(items, 2, -30), { targetIndex: 2, offsets: [0, 0, -30] })
  assert.deepEqual(sheetTabDragSort(items, 2, -31), { targetIndex: 1, offsets: [0, 120, -31] })
  assert.deepEqual(sheetTabDragSort(items, 2, -101), { targetIndex: 0, offsets: [120, 120, -101] })
})

test('returning the pointer restores adjacent tabs without changing layout input', () => {
  const before = structuredClone(items)
  assert.deepEqual(sheetTabDragSort(items, 0, 121).offsets, [121, -80, -80])
  assert.deepEqual(sheetTabDragSort(items, 0, 0), { targetIndex: 0, offsets: [0, 0, 0] })
  assert.deepEqual(items, before)
})

test('empty, removed and invalid tab geometry cannot publish a new target', () => {
  assert.deepEqual(sheetTabDragSort([], 0, 100), { targetIndex: 0, offsets: [] })
  for (const at of [-1, 3, 1.5]) assert.deepEqual(sheetTabDragSort(items, at, 100), { targetIndex: at, offsets: [0, 0, 0] })
  for (const value of [Infinity, NaN]) assert.deepEqual(sheetTabDragSort(items, 0, value), { targetIndex: 0, offsets: [0, 0, 0] })
  assert.deepEqual(sheetTabDragSort([{ id: 'empty', left: 0, width: 0 }], 0, 100), { targetIndex: 0, offsets: [0] })
})

test('RTL projection compares the same logical order while physical drag direction reverses', () => {
  const physical = [{ id: 'a', left: 180, width: 80 }, { id: 'b', left: 130, width: 40 }, { id: 'c', left: 0, width: 120 }]
  const logical = physical.map(item => ({ ...item, left: -(item.left + item.width) }))
  const result = sheetTabDragSort(logical, 0, 121)
  assert.equal(result.targetIndex, 2)
  assert.deepEqual(result.offsets, [121, -80, -80])
})

test('final visible positions map to the original full order including hidden and inaccessible worksheets', () => {
  const order = ['a', 'hidden', 'b', 'private', 'c'], visible = ['a', 'b', 'c']
  assert.equal(sheetTabDragTargetOrder(order, visible, 0), 0)
  assert.equal(sheetTabDragTargetOrder(order, visible, 1), 2)
  assert.equal(sheetTabDragTargetOrder(order, visible, 2), 4)
  for (const index of [-1, 3, 1.5, Infinity]) assert.equal(sheetTabDragTargetOrder(order, visible, index), undefined)
  assert.equal(sheetTabDragTargetOrder(['a'], ['missing'], 0), undefined)
})
