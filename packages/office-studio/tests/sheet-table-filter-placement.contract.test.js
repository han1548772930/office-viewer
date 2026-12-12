import assert from 'node:assert/strict'
import { test } from 'vitest'
import { placeSheetTableFilter, sheetTableHeaderAnchor } from '../src/features/sheet-tables/sheet-table-filter-placement.ts'

test('horizontal placement keeps right offset and moves above a low header when needed', () => {
  const viewport = { width: 1100, height: 800 }
  assert.deepEqual(placeSheetTableFilter({ right: 250, top: 94, bottom: 122 }, viewport, 460),
    { left: 255, top: 94, width: 400, maxHeight: 784 })
  assert.deepEqual(placeSheetTableFilter({ right: 1030, top: 700, bottom: 728 }, viewport, 460),
    { left: 692, top: 268, width: 400, maxHeight: 784 })
})

test('small viewports preserve both insets and permit panel scrolling', () => {
  assert.deepEqual(placeSheetTableFilter({ right: 134, top: 64, bottom: 92 }, { width: 340, height: 390 }, 1200),
    { left: 8, top: 8, width: 324, maxHeight: 374 })
})


test('popup visibility uses the whole cell in its own pane and maintains a nonzero screen origin', () => {
  const cell = { x: 90, y: 70, width: 130, height: 28 }
  const clip = { x: 120, y: 80, width: 60, height: 40 }
  const geometry = { cellRect: () => cell, panes: () => [
    { rows: [0, 1], columns: [2], clip: { x: 0, y: 0, width: 500, height: 200 } },
    { rows: [2], columns: [2], clip },
  ] }
  const anchor = () => sheetTableHeaderAnchor(geometry, {}, 2, 2, { left: 40, top: 15 })
  assert.deepEqual(anchor(), { right: 260, top: 85, bottom: 113 })
  cell.y = 52
  assert.equal(anchor(), undefined)
  cell.y = 70; cell.x = -10
  assert.equal(anchor(), undefined)
  cell.x = -9
  assert.deepEqual(anchor(), { right: 161, top: 85, bottom: 113 })
  assert.equal(sheetTableHeaderAnchor(geometry, {}, 4, 2, { left: 0, top: 0 }), undefined)
})
