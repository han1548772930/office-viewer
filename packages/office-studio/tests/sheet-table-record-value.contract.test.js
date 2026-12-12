import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { sheetTableRecordValue } from '../src/features/sheet-tables/sheet-table-record-value.ts'
import { readDataPanelSelectedValueKeys, readDataPanelValues } from '../src/features/sheet-sort-filter/sheet-data-panel-state.ts'
import { sheetFilterColumnHiddenRows } from '../src/features/sheet-sort-filter/sort-filter-engine.ts'

test('the visible table members and hidden rows agree on inherited dates and direct numeric overrides', () => {
  const book = createBlankWorkbook(), sheet = book.sheets[0]
  const rows = { startRow: 1, endRow: 2 }, range = { startRow: 0, endRow: 2, startCol: 0, endCol: 0 }
  const criteria = { kind: 'values', selectedItems: [45245], recordSelection: { mode: 'include', values: [{ type: 'date', value: 45245 }] } }
  sheet.autoFilter = { range, filteredRows: [], columns: { 0: criteria } }
  sheet.columnStyles = { 0: { numberFormat: 'yyyy-mm-dd' } }
  sheet.cells['1:0'] = createCell(1, 0, 45245)
  sheet.cells['2:0'] = { ...createCell(2, 0, 45245), authoredStyle: { numberFormat: '0.00' } }
  const items = readDataPanelValues(sheet, range, 0, book, rows)
  assert.deepEqual(items.map(item => item.recordValue.type), ['date', 'number'])
  assert.deepEqual(readDataPanelSelectedValueKeys(sheet, range, 0, items, criteria, book, rows), [items[0].key])
  assert.deepEqual([...sheetFilterColumnHiddenRows(sheet, range, 0, criteria, book, rows)], [2])
  assert.deepEqual([...sheetFilterColumnHiddenRows(sheet, range, 0, criteria, book)], [1, 2])
})

test('table record values honor public bodies and forced storage types', () => {
  const sheet = createBlankWorkbook().sheets[0]
  const read = (value, dataType, overrides = {}) => sheetTableRecordValue(sheet, { ...createCell(1, 0, value), dataType, ...overrides })
  assert.deepEqual(read(10, 'force_string'), { type: 'string', value: '10' })
  assert.deepEqual(read('12.5', 'n'), { type: 'number', value: 12.5 })
  assert.deepEqual(read(0, 'b'), { type: 'boolean', value: false })
  assert.deepEqual(read('TRUE', 'formula', { formula: '=TRUE()', cachedDataType: 'boolean' }), { type: 'boolean', value: true })
  assert.deepEqual(read(null, 's', { metadata: { publicBody: { body: { dataStream: 'Title\r\n' } } } }), { type: 'string', value: 'Title' })
  assert.throws(() => read('yes', 'b'), TypeError)
  assert.throws(() => read('Infinity', 'n'), RangeError)
})
