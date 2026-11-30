import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankSheet, createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { planWorkbookCellShiftCommand } from '../src/features/sheet-workbench/sheet-cell-shift-command.ts'
import { transformTargetSheetTableRows } from '../src/features/sheet-workbench/sheet-table-row-structure.ts'
import { planSheetTableRowCommand } from '../src/features/sheet-tables/sheet-table-rows.ts'

// Deferred resource/ownership contracts. No business or runtime validation here.
function fixture(header = true, totals = true) {
  const book = createBlankWorkbook(); book.id = 'table-rows'; book.calculationMode = 'manual'
  const sheet = createBlankSheet('Data'), report = createBlankSheet('Report'); sheet.id = 'data'; report.id = 'report'
  sheet.rowCount = 15; sheet.columnCount = 8; report.rowCount = 15; report.columnCount = 8
  book.sheets = [sheet, report]; book.activeSheetId = sheet.id
  const table = { id: 'orders', name: 'Orders', sheetId: sheet.id, range: { startRow: 1, startCol: 1, endRow: 4, endCol: 2 },
    showHeaderRow: header, showTotalsRow: totals, styleName: 'TableStyleMedium2', officeTableId: 15,
    columns: [{ id: 'x', name: 'X', officeColumnId: 9 }, { id: 'y', name: 'Y', officeColumnId: 17 }],
    sortInfo: { criteria: [{ columnId: 'y', direction: 'descending' }] } }
  book.tables = [table]
  for (let row = 1; row <= 4; row++) for (let col = 1; col <= 2; col++) sheet.cells[`${row}:${col}`] = createCell(row, col, row * 10 + col)
  if (header) { sheet.cells['1:1'].value = 'X'; sheet.cells['1:2'].value = 'Y' }
  sheet.cells['7:1'] = createCell(7, 1, 'tail'); sheet.cells['7:3'] = createCell(7, 3, 'outside')
  sheet.frozenRows = 2; sheet.rowHeights = { 7: 42 }; sheet.hiddenRows = [8]
  return { book, sheet, report, table }
}
function shift(book, row, count = 1, direction = 'down') {
  const range = { startRow: row, endRow: row + count - 1, startCol: 1, endCol: 2 }
  return planWorkbookCellShiftCommand(book, 'data', range, direction, 'local-user', false, [range], undefined, undefined, 'orders')
}

test('owned row finalization runs after reference movement and before final STOP validation without exposing a partial model', () => {
  const { book, sheet, table, report } = fixture(true, false)
  table.columns[1].formula = '=0'
  sheet.dataValidations = [{ id: 'positive', type: 'whole', operator: 'between', formula1: '1', formula2: '100', allowBlank: true,
    showErrorMessage: true, errorStyle: 'stop', ranges: [{ startRow: 2, endRow: 5, startCol: 2, endCol: 2 }] }]
  report.cells['0:0'] = createCell(0, 0, null); report.cells['0:0'].formula = '=Data!C6'
  const before = cloneModel(book), input = { unitId: book.id, tableId: table.id, sheetId: sheet.id, index: 5 }
  assert.throws(() => planSheetTableRowCommand(book, input, 'insert', 'local-user'), /验证|整数条件/)
  let calls = 0
  const plan = planSheetTableRowCommand(book, input, 'insert', 'local-user', undefined, candidate => {
    calls++; assert.notEqual(candidate, book); assert.equal(candidate.tables[0].range.endRow, 5)
    assert.equal(candidate.sheets[1].cells['0:0'].formula, '=Data!C7')
    candidate.tables[0].showTotalsRow = true
    candidate.sheets[0].cells['5:2'] = createCell(5, 2, 10)
  })
  assert.equal(calls, 1); assert.equal(plan.workbook.tables[0].showTotalsRow, true)
  assert.equal(plan.workbook.sheets[0].cells['5:2'].value, 10); assert.deepEqual(book, before)
})

test('owned row finalization cannot bypass final STOP checks and throwing finalizers keep source identity and contents', () => {
  const { book, sheet, table } = fixture(true, false)
  sheet.dataValidations = [{ id: 'positive', type: 'whole', operator: 'between', formula1: '1', formula2: '100', allowBlank: true,
    showErrorMessage: true, errorStyle: 'stop', ranges: [{ startRow: 2, endRow: 5, startCol: 2, endCol: 2 }] }]
  const before = cloneModel(book), input = { unitId: book.id, tableId: table.id, sheetId: sheet.id, index: 5 }
  assert.throws(() => planSheetTableRowCommand(book, input, 'insert', 'local-user', undefined, candidate => {
    candidate.sheets[0].cells['5:2'] = createCell(5, 2, -1)
  }), /验证|整数条件/)
  assert.throws(() => planSheetTableRowCommand(book, input, 'insert', 'local-user', undefined, candidate => {
    candidate.tables[0].showTotalsRow = true; throw new Error('owned-finalizer-failed')
  }), /owned-finalizer-failed/)
  assert.deepEqual(book, before)
})

test('first data insertion and append before totals keep physical table/column ownership and shift the complete column-band tail', () => {
  for (const row of [2, 4]) {
    const { book, sheet, table } = fixture(), before = cloneModel(book), plan = shift(book, row, 2), next = plan.workbook.sheets[0]
    assert.deepEqual(plan.workbook.tables[0].range, { ...table.range, endRow: 6 })
    assert.deepEqual(plan.workbook.tables[0].columns, table.columns); assert.deepEqual(plan.workbook.tables[0].sortInfo, table.sortInfo)
    assert.equal(next.cells['1:1'].value, 'X'); assert.equal(next.cells['6:1'].value, 41)
    assert.equal(next.cells['9:1'].value, 'tail'); assert.equal(next.cells['7:3'].value, 'outside')
    assert.deepEqual(next.rowHeights, sheet.rowHeights); assert.deepEqual(next.hiddenRows, sheet.hiddenRows); assert.equal(next.frozenRows, 2)
    assert.deepEqual(book, before)
  }
})

test('empty table footprints respect header and totals flags and reject deleting the last required physical row', () => {
  for (const [header, totals] of [[true, true], [true, false], [false, true], [false, false]]) {
    const { book, table } = fixture(header, totals), first = table.range.startRow + Number(header), last = table.range.endRow - Number(totals)
    const count = last - first + 1
    if (!header && !totals) assert.throws(() => shift(book, first, count, 'up'))
    else {
      const next = shift(book, first, count, 'up').workbook.tables[0]
      assert.equal(next.range.startRow, table.range.startRow); assert.equal(next.range.endRow - next.range.startRow + 1, Number(header) + Number(totals))
      assert.deepEqual(next.columns, table.columns)
      const appended = shift(shift(book, first, count, 'up').workbook, first).workbook.tables[0]
      assert.equal(appended.range.endRow - appended.range.startRow + 1, Number(header) + Number(totals) + 1)
    }
  }
})

test('calculated templates retain first-data-relative references through first-row insertion/deletion and future appends', () => {
  const { book, table } = fixture(); table.columns[1].formula = '=B3*2'; table.columns[1].formulaIsArray = true
  const inserted = shift(book, 2).workbook
  assert.equal(inserted.tables[0].columns[1].formula, '=B3*2'); assert.equal(inserted.sheets[0].cells['2:2'].formula, '=B3*2')
  assert.deepEqual(inserted.sheets[0].cells['2:2'].metadata.nativeFormula, { type: 'array', formula: '=B3*2' })
  const deleted = shift(inserted, 2, 1, 'up').workbook
  assert.equal(deleted.tables[0].columns[1].formula, '=B3*2')
  const appended = shift(deleted, 4).workbook
  assert.equal(appended.sheets[0].cells['4:2'].formula, '=B5*2'); assert.equal(appended.tables[0].columns[1].formula, '=B3*2')
})

test('cross-sheet cell references and metadata totals formulas use the same band mapping while calculated templates remain definitions', () => {
  const { book, report, table } = fixture(); table.columns[1].formula = '=B3*2'; table.columns[0].totalsRowFormula = '=SUM(B3:B4)'
  report.cells['0:0'] = createCell(0, 0, null); report.cells['0:0'].formula = '=Data!B3+SUM(Orders[X])'
  const next = shift(book, 2).workbook
  assert.equal(next.sheets[1].cells['0:0'].formula, '=Data!B4+SUM(Orders[X])')
  assert.equal(next.tables[0].columns[0].totalsRowFormula, '=SUM(B4:B5)')
  assert.equal(next.tables[0].columns[1].formula, '=B3*2')
})

test('row insertion beyond current canvas capacity grows only the required physical table and wrong targets/bands remain atomic', () => {
  const { book, table } = fixture(true, false); book.sheets[0].rowCount = 5
  delete book.sheets[0].cells['7:1']; delete book.sheets[0].cells['7:3']
  const result = shift(book, 5, 2).workbook; assert.equal(result.sheets[0].rowCount, 7); assert.equal(result.tables[0].range.endRow, 6)
  const before = cloneModel(book)
  assert.throws(() => shift(book, 1)); assert.deepEqual(book, before)
  assert.throws(() => transformTargetSheetTableRows(table, { axis: 'row', kind: 'insert', start: 2, count: 1, bandStart: 0, bandEnd: 2 }))
  const edge = { ...table, range: { ...table.range, endRow: 1_048_575 } }
  assert.throws(() => transformTargetSheetTableRows(edge, { axis: 'row', kind: 'insert', start: 2, count: 1, bandStart: 1, bandEnd: 2 }))
})

test('row filters keep complete table data scope and recompute hidden caches after deletion rather than reusing shifted old hides', () => {
  const { book, table } = fixture()
  table.autoFilter = { range: { ...table.range, endRow: 3 }, columns: { 1: { kind: 'values', selectedItems: [31] } }, filteredRows: [2] }
  const next = shift(book, 2, 1, 'up').workbook.tables[0]
  assert.deepEqual(next.autoFilter.range, { ...table.range, endRow: 2 }); assert.deepEqual(next.autoFilter.filteredRows, [])
  assert.deepEqual(next.autoFilter.columns, table.autoFilter.columns)
})
