import assert from 'node:assert/strict'
import { test } from 'vitest'
import { nextSheetSelectAll, sheetTableSelectAllRange } from '../src/features/sheet-workbench/sheet-select-all.ts'

const sheet = { id: 's', rowCount: 50, columnCount: 18, cells: {}, mergedRanges: [] }
const range = { startRow: 2, endRow: 7, startCol: 2, endCol: 4 }
const table = { range, sheetId: 's', showHeaderRow: true, showTotalsRow: true }
const start = { range: { startRow: 5, endRow: 5, startCol: 3, endCol: 3 }, primary: { row: 5, column: 3 } }
const keyboard = { expandToGapFirst: true, loop: true }

test('table selection includes totals, adds header, expands to sheet, and loops to the original selection', () => {
  const body = nextSheetSelectAll(sheet, [table], start, undefined, keyboard)
  assert.deepEqual(body.last, { range: { ...range, startRow: 3 }, primary: { row: 3, column: 2 } })
  const entire = nextSheetSelectAll(sheet, [table], body.last, body, keyboard)
  assert.deepEqual(entire.last, { range, primary: { row: 2, column: 2 } })
  const whole = nextSheetSelectAll(sheet, [table], entire.last, entire, keyboard)
  assert.deepEqual(whole.last.range, { startRow: 0, endRow: 49, startCol: 0, endCol: 17 })
  assert.equal(nextSheetSelectAll(sheet, [table], whole.last, whole), undefined)
  assert.deepEqual(nextSheetSelectAll(sheet, [table], whole.last, whole, keyboard).last, start)
  assert.equal(nextSheetSelectAll(sheet, [table], whole.last, undefined, keyboard), undefined)
})

test('the selection cycle restores the explicit range type without tagging intermediate table selections', () => {
  const typed = { ...start, range: { ...start.range, rangeType: 0 } }
  const body = nextSheetSelectAll(sheet, [table], typed, undefined, keyboard)
  assert.equal(body.last.range.rangeType, undefined)
  const entire = nextSheetSelectAll(sheet, [table], body.last, body, keyboard)
  const whole = nextSheetSelectAll(sheet, [table], entire.last, entire, keyboard)
  const restored = nextSheetSelectAll(sheet, [table], whole.last, whole, keyboard)
  assert.deepEqual(restored.last, typed)
  assert.notEqual(restored.last.range, typed.range)
})

test('headerless tables keep their first data row and partial overlaps never become table requests', () => {
  assert.deepEqual(sheetTableSelectAllRange([{ ...table, showHeaderRow: false }], 's', start.range), range)
  assert.equal(sheetTableSelectAllRange([table], 's', { ...start.range, startCol: 1 }), undefined)
  assert.equal(sheetTableSelectAllRange([table], 'other', start.range), undefined)
  assert.equal(sheetTableSelectAllRange([table], 's', range), undefined)
})

test('a manual selection restarts the cycle and ordinary cells first expand across contiguous values', () => {
  const previous = nextSheetSelectAll(sheet, [table], start, undefined, keyboard)
  const cell = { range: { startRow: 0, endRow: 0, startCol: 0, endCol: 0 }, primary: { row: 0, column: 0 } }
  const expanded = nextSheetSelectAll({ ...sheet, cells: { '0:1': { row: 0, col: 1, value: 1 } } }, [], cell, previous, keyboard)
  assert.deepEqual(expanded.initial, cell)
  assert.deepEqual(expanded.last.range, { ...cell.range, endCol: 1 })
  assert.deepEqual(nextSheetSelectAll(sheet, [], cell, previous, { expandToGapFirst: false }).last.range,
    { startRow: 0, endRow: 49, startCol: 0, endCol: 17 })
})
