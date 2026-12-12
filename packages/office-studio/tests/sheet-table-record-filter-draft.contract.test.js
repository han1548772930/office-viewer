import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { getRecordValueKey, recordValueScalar } from '../src/domain/record-value.ts'
import { readDataPanelSelectedValueKeys, readDataPanelValues } from '../src/features/sheet-sort-filter/sheet-data-panel-state.ts'
import { isTableRecordFilter, selectDisplayedTableRecords, tableRecordCounts, tableRecordFilterFromDraft } from '../src/features/sheet-tables/sheet-table-record-filter-draft.ts'

const date = { type: 'date', value: 45245 }, number = { type: 'number', value: 45245 }
const error = { type: 'error', value: '#N/A' }, text = { type: 'string', value: '#N/A' }
const blank = { type: 'blank' }
function rule(mode, values) {
  return { kind: 'values', selectedItems: values.map(recordValueScalar), recordSelection: { mode, values }, selectionMode: mode, recordDate1904: true }
}
const candidate = (recordValue, count = 1) => ({ key: getRecordValueKey(recordValue), recordValue, count })

test('table candidates distinguish date, error and their scalar lookalikes, and count rows', () => {
  const book = createBlankWorkbook(), sheet = book.sheets[0], range = { startRow: 0, endRow: 5, startCol: 0, endCol: 0 }
  book.date1904 = true
  const rows = { startRow: 1, endRow: 5 }, criteria = rule('include', [date, error])
  sheet.autoFilter = { range, columns: { 0: criteria }, filteredRows: [] }
  for (const [offset, item] of [date, number, error, text, text].entries()) {
    const cell = createCell(offset + 1, 0, item.value)
    if (item === date) cell.authoredStyle = { numberFormat: 'yyyy-mm-dd' }
    if (item === error) cell.metadata = { error: '#N/A' }
    sheet.cells[`${offset + 1}:0`] = cell
  }
  const items = readDataPanelValues(sheet, range, 0, book, rows)
  assert.deepEqual(items.map(item => item.recordValue), [date, number, error, text])
  const keys = readDataPanelSelectedValueKeys(sheet, range, 0, items, criteria, book, rows)
  assert.deepEqual(keys, [date, error].map(getRecordValueKey))
  assert.deepEqual(tableRecordCounts(items, keys), { selected: 2, total: 5 })
  const plusText = selectDisplayedTableRecords(keys, [items[3]], true)
  assert.deepEqual(tableRecordCounts(items, plusText), { selected: 4, total: 5 })
  assert.deepEqual(selectDisplayedTableRecords(plusText, [items[3]], false), keys)
})

test('untouched rules keep their identity and invisible members survive visible edits in either mode', () => {
  const items = [candidate(date), candidate(number)], original = rule('include', [date, blank])
  assert.equal(tableRecordFilterFromDraft(original, items, [items[0].key], false), original)
  assert.deepEqual(tableRecordFilterFromDraft(original, items, [items[1].key], false), rule('include', [blank, number]))
  assert.deepEqual(tableRecordFilterFromDraft(rule('exclude', [date, blank]), items, [items[0].key], false), rule('exclude', [blank, number]))
  assert.equal(tableRecordFilterFromDraft(original, items, [], true), undefined)
  assert.equal(tableRecordFilterFromDraft(rule('exclude', [date]), items, items.map(item => item.key), false), undefined)
  assert.deepEqual(tableRecordFilterFromDraft(rule('include', [date]), items, [], false), rule('include', []))
  assert.equal(isTableRecordFilter({ kind: 'values', recordSelection: { mode: 'include', values: [1, number] } }), false)
})
