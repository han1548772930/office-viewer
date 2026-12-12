import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { readDataPanelValues } from '../src/features/sheet-sort-filter/sheet-data-panel-state.ts'
import { compileSheetCellFilterCriteria } from '../src/features/sheet-sort-filter/sort-filter-engine.ts'
import { tableItemSearch, tableManualFilterFromDraft, usesManualTableItems } from '../src/features/sheet-tables/sheet-table-manual-filter-draft.ts'

test('manual table items merge public text identities without changing the original worksheet candidates', () => {
  const book = createBlankWorkbook(), sheet = book.sheets[0]
  const range = { startRow: 0, endRow: 5, startCol: 0, endCol: 0 }, rows = { startRow: 1, endRow: 5 }
  for (const [offset, value] of [42, '42', 'North West', 'West'].entries()) sheet.cells[`${offset + 1}:0`] = createCell(offset + 1, 0, value)
  const items = readDataPanelValues(sheet, range, 0, book, rows, true)
  assert.equal(items[0].count, 2)
  assert.equal(readDataPanelValues(sheet, range, 0, book, rows).length, 5)
  assert.deepEqual(tableItemSearch(items, 'th We').map(item => item.value), ['North West'])
  const rule = tableManualFilterFromDraft(items, [items[0].key, items[3].key])
  assert.equal(rule.comparison, 'tableText')
  const matches = compileSheetCellFilterCriteria(rule)
  assert.ok(matches(sheet.cells['1:0']) && matches(sheet.cells['2:0']) && matches(undefined))
  assert.equal(matches(sheet.cells['3:0']), false)
  assert.equal(tableManualFilterFromDraft(items, items.map(item => item.key)), undefined)
  assert.deepEqual(tableManualFilterFromDraft(items, []), { kind: 'values', comparison: 'tableText', selectedItems: [] })
})

test('new manual table drafts leave scalar, exclusion and record contracts alone', () => {
  assert.equal(usesManualTableItems(), true)
  assert.equal(usesManualTableItems({ kind: 'values', comparison: 'tableText', selectedItems: ['West'] }), true)
  assert.equal(usesManualTableItems({ kind: 'values', selectedItems: [42] }), false)
  assert.equal(usesManualTableItems({ kind: 'values', comparison: 'tableText', selectionMode: 'exclude', selectedItems: ['West'] }), false)
})
