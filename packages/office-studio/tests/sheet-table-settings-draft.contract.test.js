import assert from 'node:assert/strict'
import { test } from 'vitest'
import { sheetTableResizeDraft, sheetTableFilterButtonChanges } from '../src/features/sheet-tables/sheet-table-settings-draft.ts'

const range = (startRow, endRow, startCol, endCol) => ({ startRow, endRow, startCol, endCol })
const table = { id: 'T', sheetId: 'S', range: range(2, 5, 1, 3) }
const book = { sheets: [{ id: 'S', mergedRanges: [range(6, 6, 0, 1)] }],
  tables: [table, { id: 'peer', sheetId: 'S', range: range(3, 4, 5, 7) }, { id: 'other', sheetId: 'P', range: table.range }],
  pivotTables: [{ anchor: { subUnitId: 'S' }, outputRange: range(8, 10, 3, 4) }] }

test('table resize accepts partial column overlap on the same header row, and blocks conflicts before submission', () => {
  const resize = address => sheetTableResizeDraft(book, table, address)
  assert.deepEqual(resize('D3:E8').range, range(2, 7, 3, 4))
  assert.match(resize('A3:D8').error, /合并/)
  assert.match(resize('B3:F5').error, /其他表格/)
  assert.match(resize('B3:D3').error, /一行/)
  assert.match(resize('D3:E10').error, /透视/)
  assert.match(resize('C4:D6').error, /起始行/)
  assert.match(resize('K3:L6').error, /重叠/)
  for (const address of ['A:A', '$B:$D', '3:5', '$3:$5']) assert.match(resize(address).error, /矩形/)
  assert.deepEqual(resize('$d$3:$e$8').range, range(2, 7, 3, 4))
})

test('filter settings keep absent native defaults and only send explicitly modified stable column IDs', () => {
  const table = { columns: [{ id: 'first' }, { id: 'second', showFilterButton: false }] }
  assert.equal(sheetTableFilterButtonChanges(table, true, { first: true, second: false }), undefined)
  assert.deepEqual(sheetTableFilterButtonChanges(table, false, { first: true, second: false }), { showAutoFilter: false, columns: {} })
  assert.deepEqual(sheetTableFilterButtonChanges(table, true, { first: false, second: false, removed: true }), { columns: { first: false } })
  assert.equal(Object.hasOwn(table.columns[0], 'showFilterButton'), false)
})
