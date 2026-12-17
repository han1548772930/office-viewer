import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createBlankSheet, createCell } from '../src/domain/model.ts'
import { planWorkbookAxisStructureCommand } from '../src/features/sheet-workbench/sheet-axis-structure-command.ts'

function fixture() {
  const book = createBlankWorkbook(), data = createBlankSheet('Data'), report = createBlankSheet('Report')
  book.id = 'table-references'
  book.activeSheetId = data.id = 'data'
  report.id = 'report'
  book.sheets = [data, report]
  book.calculationMode = 'manual'
  book.tables = ['Orders', 'Other'].map((name, index) => {
    const startCol = index * 3
    const columns = ['Product', 'Amount', 'Tax'].map((label, offset) => {
      data.cells[`0:${startCol + offset}`] = createCell(0, startCol + offset, label)
      return { id: name + label, name: label }
    })
    return { id: name, name, sheetId: data.id, columns, showHeaderRow: true, showTotalsRow: false,
      styleName: 'table-default-0', range: { startCol, endCol: startCol + 2, startRow: 0, endRow: 3 } }
  })
  report.cells['0:0'] = { ...createCell(0, 0, null), formula: '=Data!C2+SUM(Orders[Amount],Other[Amount])' }
  report.cells['0:1'] = { ...createCell(0, 1, null), formula: '=SUM(Orders[Tax],Other[Tax])&"Orders[Tax]"' }
  report.cells['0:2'] = { ...createCell(0, 2, null), formula: '=SUM(Orders,Other)' }
  data.cells['1:2'] = { ...createCell(1, 2, null), formula: '=[@Amount]' }
  data.cells['1:5'] = { ...createCell(1, 5, null), formula: '=[@Amount]' }
  return book
}

const remove = (book, start, count) => planWorkbookAxisStructureCommand(book, 'data', [
  { axis: 'column', kind: 'delete', start, count },
]).workbook

test('deleting worksheet columns updates A1 references and current structured headers together', () => {
  const source = fixture()
  const first = remove(source, 1, 1)
  assert.equal(first.sheets[1].cells['0:0'].formula, '=Data!B2+SUM(#REF!,Other[Amount])')
  assert.equal(first.sheets[0].cells['1:1'].formula, '=#REF!')
  assert.equal(first.sheets[0].cells['1:4'].formula, '=[@Amount]')
  const second = remove(first, 1, 1)
  assert.equal(second.sheets[1].cells['0:1'].formula, '=SUM(#REF!,Other[Tax])&"Orders[Tax]"')
  assert.equal(source.sheets[1].cells['0:0'].formula, '=Data!C2+SUM(Orders[Amount],Other[Amount])')
})

test('a deletion crossing two tables clips references independently without hijacking shifted implicit references', () => {
  const source = fixture()
  const partial = remove(source, 2, 3)
  assert.equal(partial.sheets[1].cells['0:0'].formula, '=Data!#REF!+SUM(Orders[Amount],#REF!)')
  assert.equal(partial.sheets[1].cells['0:1'].formula, '=SUM(#REF!,Other[Tax])&"Orders[Tax]"')
  const whole = remove(source, 0, 3)
  assert.equal(whole.sheets[1].cells['0:2'].formula, '=SUM(#REF!,Other)')
  assert.equal(whole.sheets[0].cells['1:2'].formula, '=[@Amount]')
})
