import assert from 'node:assert/strict'
import { test } from 'vitest'
import { placeSheetTableFilter } from '../src/features/sheet-tables/sheet-table-filter-placement.ts'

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
