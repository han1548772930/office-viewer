import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { normalizeWorkbook } from '../src/parser/workbookNormalizer.ts'
import { normalizeWorkbookAutoFilter } from '../src/parser/workbookAutoFilter.ts'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { planWorksheetCopy } from '../src/features/sheet-workbench/sheet-worksheet-copy.ts'

// Deferred shared-contract drafts; no test/runtime verification in this batch.
const range = { startRow: 0, startCol: 0, endRow: 2, endCol: 1 }
function fixture() {
  const book = createBlankWorkbook(), sheet = book.sheets[0]
  sheet.cells = { '0:0': createCell(0, 0, 'A'), '0:1': createCell(0, 1, 'B'), '1:0': createCell(1, 0, 1), '2:0': createCell(2, 0, 2) }
  book.tables = [{ id: 'table', sheetId: sheet.id, name: 'Orders', range, showHeaderRow: true, showTotalsRow: false,
    showAutoFilter: true, styleName: 'TableStyleMedium2', columns: [{ id: 'left', name: 'A' }, { id: 'right', name: 'B', showFilterButton: false }],
    sortInfo: { criteria: [{ columnId: 'right', direction: 'descending' }], locale: 'zh-CN' } }]
  return { book, sheet, table: book.tables[0] }
}

test('rendered table-header reservations follow global and per-column visibility without changing stored criteria', () => {
  const { book, table } = fixture()
  assert.deepEqual(toExcelWorkbookView(book).sheets[0].tableFilterHeaders, [{ row: 0, columns: [0] }])
  table.showAutoFilter = false
  assert.deepEqual(toExcelWorkbookView(book).sheets[0].tableFilterHeaders, [])
  table.showAutoFilter = true; table.showHeaderRow = false
  assert.deepEqual(toExcelWorkbookView(book).sheets[0].tableFilterHeaders, [])
})

test('view table sorting state is detached and worksheet copies remap its stable key identities', () => {
  const { book, sheet, table } = fixture(), view = toExcelWorkbookView(book)
  view.tables[0].sortInfo.criteria[0].direction = 'ascending'
  assert.equal(table.sortInfo.criteria[0].direction, 'descending')
  const plan = planWorksheetCopy(book, sheet.id, { userId: 'local-user' })
  const copied = plan.workbook.tables.find(candidate => candidate.id !== table.id)
  assert.equal(copied.sortInfo.criteria[0].columnId, copied.columns[1].id)
  assert.notEqual(copied.sortInfo.criteria[0].columnId, table.columns[1].id)
})

test('table import retains independent button state and sort identity and rejects foreign or duplicate sort keys', () => {
  const table = fixture().table
  const decode = value => normalizeWorkbook({ fileName: 'table.xlsx', format: 'xlsx', parserVersion: 'draft', payload: { data: {
    sheets: [{ name: 'Data', cells: [] }], tables: [{ ...value, sheetIndex: 0 }],
  } } }).tables[0]
  assert.deepEqual(decode(table).sortInfo, table.sortInfo)
  assert.equal(decode(table).showAutoFilter, true)
  for (const sortInfo of [{ criteria: new Array(1) }, { criteria: [{ columnId: 'missing', direction: 'ascending' }] }, { criteria: [table.sortInfo.criteria[0], table.sortInfo.criteria[0]] },
    { criteria: [{ columnId: 'left', direction: 'up' }] }]) assert.throws(() => decode({ ...table, sortInfo }))
})

test('headerless and empty tables accept actual first data rows while worksheet decoder retains header constraints', () => {
  const filter = { range: { startRow: 0, startCol: 0, endRow: 0, endCol: 0 }, columns: {}, filteredRows: [0] }
  assert.throws(() => normalizeWorkbookAutoFilter(filter))
  assert.deepEqual(normalizeWorkbookAutoFilter(filter, { hasHeader: false, allowEmpty: true }).filteredRows, [0])
  assert.throws(() => normalizeWorkbookAutoFilter(filter, { hasHeader: true, allowEmpty: true }))
  const manual = { ...filter, range: { ...filter.range, endRow: 1 }, columns: { 0: { kind: 'values', selectedItems: ['1', 'TRUE', '__UNIVER_TABLE_FILTER_EMPTY__'], comparison: 'tableText' } }, filteredRows: [] }
  assert.equal(normalizeWorkbookAutoFilter(manual).columns[0].comparison, 'tableText')
  assert.throws(() => normalizeWorkbookAutoFilter({ ...manual, columns: { 0: { ...manual.columns[0], selectedItems: [1] } } }))
  assert.throws(() => normalizeWorkbookAutoFilter({ ...manual, columns: { 0: { ...manual.columns[0], recordSelection: { mode: 'all' } } } }))
})
