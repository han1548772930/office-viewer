import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankSheet, createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { planWorkbookCellShiftCommand } from '../src/features/sheet-workbench/sheet-cell-shift-command.ts'
import { invalidateFormulaTableColumns } from '../src/features/formula/formula-structured-column-edit.ts'
import { transformTargetSheetTableColumns } from '../src/features/sheet-workbench/sheet-table-column-structure.ts'

// Deferred shared-resource contracts; runtime validation remains scheduled later.
function fixture() {
  const book = createBlankWorkbook(); book.id = 'table-columns'; book.calculationMode = 'manual'
  const sheet = createBlankSheet('Data'), report = createBlankSheet('Report')
  sheet.id = 'data'; report.id = 'report'; sheet.rowCount = report.rowCount = 20; sheet.columnCount = report.columnCount = 10
  book.sheets = [sheet, report]; book.activeSheetId = sheet.id
  const range = { startRow: 1, startCol: 1, endRow: 3, endCol: 3 }
  const columns = ['A', 'B', 'C'].map((name, index) => ({ id: `stable-${name}`, name, officeColumnId: [2, 5, 7][index] }))
  const table = { id: 'orders', name: 'Orders', sheetId: sheet.id, range, columns, showHeaderRow: true, showTotalsRow: false,
    styleName: 'TableStyleMedium2', officeTableId: 99,
    officeSource: { partName: 'xl/tables/table1.xml', xml: '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="99"><tableColumns count="4"><tableColumn id="2" name="A"/><tableColumn id="5" name="B"/><tableColumn id="7" name="C"/><tableColumn id="&#x32;&#x33;" name="Deleted"/></tableColumns></table>' } }
  book.tables = [table]
  for (const [index, column] of columns.entries()) {
    const col = index + 1
    sheet.cells[`1:${col}`] = createCell(1, col, column.name)
    sheet.cells[`2:${col}`] = createCell(2, col, (index + 1) * 10)
    sheet.cells[`3:${col}`] = createCell(3, col, (index + 1) * 10 + 1)
  }
  for (const row of [0, 2, 4]) sheet.cells[`${row}:5`] = createCell(row, 5, `tail-${row}`)
  sheet.frozenCols = 2; sheet.columnWidths = { 1: 92 }; sheet.hiddenColumns = [4]
  return { book, sheet, report, table }
}
function shift(book, index, count = 1, direction = 'right', target = 'orders') {
  const range = { startRow: 1, endRow: 3, startCol: index, endCol: index + count - 1 }
  return planWorkbookCellShiftCommand(book, 'data', range, direction, 'local-user', false, [range], undefined, target).workbook
}

test('prepend middle and append retain the table start, stable fields, native identities and actual unique headers', () => {
  for (const index of [1, 2, 4]) {
    const { book, sheet, table } = fixture(), before = cloneModel(book), result = shift(book, index), next = result.tables[0], data = result.sheets[0]
    assert.equal(next.range.startCol, 1); assert.equal(next.range.endCol, 4)
    assert.deepEqual(next.columns.filter(column => column.id.startsWith('stable-')), table.columns)
    const inserted = next.columns[index - 1]
    assert.equal(inserted.officeColumnId, 24); assert.equal(data.cells[`1:${index}`].value, inserted.name)
    assert.equal(new Set(next.columns.map(column => column.name.toLowerCase())).size, 4)
    assert.equal(data.cells['2:6'].value, 'tail-2')
    assert.equal(data.cells['0:5'].value, 'tail-0'); assert.equal(data.cells['4:5'].value, 'tail-4')
    assert.equal(data.frozenCols, sheet.frozenCols); assert.deepEqual(data.columnWidths, sheet.columnWidths); assert.deepEqual(data.hiddenColumns, sheet.hiddenColumns)
    assert.deepEqual(book, before)
  }
})

test('generic cell insertion retains its original boundary behavior independently of the explicit table-column mode', () => {
  const { book } = fixture(), range = { startRow: 1, endRow: 3, startCol: 1, endCol: 1 }
  const generic = planWorkbookCellShiftCommand(book, 'data', range, 'right').workbook.tables[0]
  assert.deepEqual([generic.range.startCol, generic.range.endCol], [2, 4])
  assert.deepEqual([shift(book, 1).tables[0].range.startCol, shift(book, 1).tables[0].range.endCol], [1, 4])
})

test('removal contracts absolute filter coordinates, drops deleted sort fields and refreshes the final visibility cache', () => {
  const { book, table } = fixture()
  table.autoFilter = { range: { ...table.range }, columns: {
    2: { kind: 'values', selectedItems: [20] }, 3: { kind: 'values', selectedItems: [30] },
  }, filteredRows: [3] }
  table.sortInfo = { criteria: [{ columnId: 'stable-B', direction: 'ascending' }, { columnId: 'stable-C', direction: 'descending' }], locale: 'zh-CN' }
  const first = shift(book, 2, 1, 'left'), next = first.tables[0]
  assert.deepEqual(next.columns.map(column => column.id), ['stable-A', 'stable-C'])
  assert.deepEqual(Object.keys(next.autoFilter.columns), ['2']); assert.deepEqual(next.autoFilter.columns[2].selectedItems, [30])
  assert.deepEqual(next.autoFilter.filteredRows, [3]); assert.equal(next.sortInfo.criteria[0].columnId, 'stable-C')
  const final = shift(first, 2, 1, 'left').tables[0]
  assert.deepEqual(final.autoFilter.columns, {}); assert.deepEqual(final.autoFilter.filteredRows, []); assert.deepEqual(final.sortInfo.criteria, [])
  assert.equal(final.range.startCol, 1); assert.equal(final.range.endCol, 1)
})

test('deleted structured columns update every modeled formula owner while literal validation choices and strings survive', () => {
  const { book, sheet, report, table } = fixture()
  sheet.cells['2:1'].formula = '=[@B]+SUM(Orders[B])+"Orders[B]"'
  sheet.cells['2:3'].formula = '=Orders[A]'
  report.cells['0:0'] = createCell(0, 0, null); report.cells['0:0'].formula = '=SUM(Orders[B])+"Orders[B]"'
  table.columns[2].formula = '=[@B]'; table.columns[2].totalsRowFormula = '=SUM(Orders[B])'
  book.metadata = { definedNames: [{ name: 'Removed', refersTo: '=SUM(Orders[B])', formulaOrRefString: '=SUM(Orders[B])' }] }
  sheet.conditionalFormats = [{ id: 'cf', ranges: [{ startRow: 2, endRow: 3, startCol: 1, endCol: 1 }], type: 'expression',
    formula1: '=Orders[B]>0', priority: 1, stopIfTrue: false, style: { background: '#ffeeaa' } }]
  sheet.dataValidations = [{ id: 'literal', ranges: [{ startRow: 2, endRow: 3, startCol: 0, endCol: 0 }], type: 'list', formula1: 'Orders[B],Allowed', allowBlank: true }]
  const result = shift(book, 2, 1, 'left'), next = result.sheets[0]
  assert.equal(next.cells['2:1'].formula, '=#REF!+SUM(#REF!)+"Orders[B]"')
  assert.equal(next.cells['2:2'].formula, '=Orders[A]')
  assert.equal(result.sheets[1].cells['0:0'].formula, '=SUM(#REF!)+"Orders[B]"')
  assert.equal(result.tables[0].columns[1].formula, '=#REF!'); assert.equal(result.tables[0].columns[1].totalsRowFormula, '=SUM(#REF!)')
  assert.equal(result.metadata.definedNames[0].refersTo, '=SUM(#REF!)'); assert.equal(result.metadata.definedNames[0].formulaOrRefString, '=SUM(#REF!)')
  assert.equal(next.conditionalFormats[0].formula1, '=#REF!>0'); assert.equal(next.dataValidations[0].formula1, 'Orders[B],Allowed')
})

test('column reference scanning handles escaped headers, selectors and endpoint ranges without touching external sources', () => {
  const removed = new Set(['b', 'a]mount'])
  const formula = '=SUM(Orders[[#Data],[B]])+Orders[[A]:[B]]+[@B]+Other[B]+"Orders[B]"+\'[Book.xlsx]Data\'!Orders[B]+[Book.xlsx]Orders[B]+Orders[A\']mount]'
  assert.equal(invalidateFormulaTableColumns(formula, 'Orders', removed, true),
    '=SUM(#REF!)+#REF!+#REF!+Other[B]+"Orders[B]"+\'[Book.xlsx]Data\'!Orders[B]+[Book.xlsx]Orders[B]+#REF!')
  assert.equal(invalidateFormulaTableColumns('=[@B]+Orders[A]', 'Orders', removed), '=[@B]+Orders[A]')
  assert.equal(invalidateFormulaTableColumns('=SUM(Orders [B])+"Orders [B]"', 'Orders', removed), '=SUM(#REF!)+"Orders [B]"')
  assert.equal(invalidateFormulaTableColumns('=SUM([B]!Orders[A])+SUM([B]Orders[A])', 'Orders', removed, true), '=SUM([B]!Orders[A])+SUM([B]Orders[A])')
})

test('table append grows current canvas capacity while Office overflow, wrong bands and deleting every field remain atomic failures', () => {
  const { book, table } = fixture(); book.sheets[0].columnCount = 4
  // Remove the deliberately external tail to isolate the exact capacity edge.
  for (const row of [0, 2, 4]) delete book.sheets[0].cells[`${row}:5`]
  const result = shift(book, 4); assert.equal(result.sheets[0].columnCount, 5)
  const before = cloneModel(book)
  assert.throws(() => shift(book, 1, 3, 'left')); assert.deepEqual(book, before)
  assert.throws(() => shift(book, 2, 1, 'right', 'missing')); assert.deepEqual(book, before)
  assert.throws(() => transformTargetSheetTableColumns(table, { axis: 'column', kind: 'insert', start: 1, count: 1, bandStart: 0, bandEnd: 3 }))
  const edge = { ...table, range: { ...table.range, startCol: 16381, endCol: 16383 } }
  assert.throws(() => transformTargetSheetTableColumns(edge, { axis: 'column', kind: 'insert', start: 16383, count: 1, bandStart: 1, bandEnd: 3 }))
})

test('successive edits reserve native source identities of already removed columns and do not revive their properties', () => {
  const { book, table } = fixture(); table.columns[2].formula = '=SUM(A1:A2)'
  const deleted = shift(book, 3, 1, 'left'), inserted = shift(deleted, 3).tables[0].columns[2]
  assert.equal(inserted.officeColumnId, 24); assert.equal(inserted.formula, undefined); assert.equal(inserted.id.startsWith('stable-'), false)
  assert.equal(inserted.totalsRowFunction, undefined); assert.equal(inserted.totalsRowFormula, undefined)
  const custom = fixture()
  custom.table.officeSource.xml = custom.table.officeSource.xml.replace('</table>', '<extLst><ext uri="u"><x:tableColumn xmlns:x="urn:custom" id="4294967295"/></ext></extLst></table>')
  assert.equal(shift(custom.book, 2).tables[0].columns[1].officeColumnId, 24)
  custom.table.officeSource.xml = custom.table.officeSource.xml.replaceAll('http://schemas.openxmlformats.org/spreadsheetml/2006/main', 'http://purl.oclc.org/ooxml/spreadsheetml/main')
  assert.equal(shift(custom.book, 2).tables[0].columns[1].officeColumnId, 24)
})
