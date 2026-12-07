import assert from 'node:assert/strict'
import { afterAll, beforeAll, describe, test } from 'vitest'
import { createBlankSheet, createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { planWorkbookAxisStructureCommand } from '../src/features/sheet-workbench/sheet-axis-structure-command.ts'
import { transformSheetTableForAxisEdit } from '../src/features/sheet-workbench/sheet-axis-structure-resources.ts'
import { formatProtectionRange } from '../src/features/sheet-protection/range-protection.ts'
import { normalizeSheetTableTotalsRowSource } from '../src/features/sheet-tables/sheet-table-totals-source.ts'
import { sheetTableTotalsFormula } from '../src/features/sheet-tables/sheet-table-totals.ts'
import { planSheetTableDesignCommand } from '../src/features/sheet-tables/sheet-table-design.ts'

// Contract drafts only. Runtime execution belongs to unified verification.
const totalsFormula = '=C4+$C$4+C$4+$C4+SUM(Orders[Input])+SUM(Orders)+SUM(Orders [Input])'
const calculatedFormula = '=C4*2+SUM(Orders[Input])'
const unitId = 'axis-table-copy', sheetId = 'data'
function fixture() {
  const book = createBlankWorkbook(), sheet = createBlankSheet('Data'), report = createBlankSheet('Report')
  book.id = unitId; book.calculationMode = 'manual'; sheet.id = sheetId; report.id = 'report'
  sheet.rowCount = report.rowCount = 32; sheet.columnCount = report.columnCount = 24
  book.sheets = [sheet, report]; book.activeSheetId = sheet.id
  const table = { id: 'orders', name: 'Orders', sheetId, range: { startRow: 2, endRow: 4, startCol: 2, endCol: 4 },
    columns: [{ id: 'input', name: 'Input' }, { id: 'double', name: 'Double', formula: calculatedFormula,
      totalsRowFunction: 'custom', totalsRowFormula: totalsFormula, totalsRowFormulaIsArray: false }, { id: 'note', name: 'Note' }],
    showHeaderRow: true, showTotalsRow: false, styleName: 'table-default-0',
    sortInfo: { criteria: [{ columnId: 'double', direction: 'descending' }] } }
  for (const [index, label] of ['Input', 'Double', 'Note'].entries()) sheet.cells[`2:${index + 2}`] = createCell(2, index + 2, label)
  for (let row = 3; row <= 4; row++) {
    sheet.cells[`${row}:2`] = createCell(row, 2, row * 10)
    const cell = createCell(row, 3, row * 20); cell.formula = `=C${row + 1}*2+SUM(Orders[Input])`
    cell.metadata = { tableCalculatedColumn: { tableId: table.id, columnId: 'double', formula: cell.formula, formulaIsArray: false } }
    sheet.cells[cell.id] = cell
  }
  sheet.cells['12:2'] = createCell(12, 2, 'tail')
  const cell = createCell(5, 3, 140); cell.formula = totalsFormula
  table.totalsRowSource = { version: 1, columns: { double: { cell, columnFormula: totalsFormula, formulaIsArray: false } } }
  book.tables = [table]
  return { book, sheet, report, table }
}
function setTotals(state, formula) {
  const column = state.table.columns[1], saved = state.table.totalsRowSource.columns.double
  column.totalsRowFormula = formula; column.totalsRowFunction = formula ? 'custom' : 'none'; column.totalsRowFormulaIsArray = false
  saved.columnFormula = formula; saved.formulaIsArray = false; saved.cell.formula = formula
  return saved.cell
}
function plan(state, axis = 'row', destination = 10, start = 2, count = 3, kind = 'copy') {
  return planWorkbookAxisStructureCommand(state.book, sheetId, [{ axis, kind, start, count, ...(kind === 'copy' || kind === 'move' ? { destination } : {}) }]).workbook
}
const copiedTable = (book, source = 'orders') => book.tables.find(table => table.id !== source && table.sheetId === sheetId)
const savedTotals = table => table.totalsRowSource.columns[table.columns[1].id]
const mappedCell = (book, table, offset = 1) => book.sheets.find(sheet => sheet.id === table.sheetId).cells[`${table.range.startRow + offset}:${table.range.startCol + 1}`]
const maximum = axis => axis === 'row' ? 1_048_576 : 16_384
function nativeSource(table, nativeId = 17) {
  return { partName: `xl/tables/table${nativeId}.xml`, xml: `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="${nativeId}" name="${table.name}" displayName="${table.name}" ref="${formatProtectionRange(table.range)}" headerRowCount="1" totalsRowCount="0"><tableColumns count="3"><tableColumn id="7" name="Input"/><tableColumn id="8" name="Double"/><tableColumn id="9" name="Note"/></tableColumns><tableStyleInfo name="EdgeTheme" showRowStripes="1"/></table>` }
}
function edgeFixture(axis = 'column', endOffset = 0) {
  const state = fixture(), bound = maximum(axis)
  state.sheet.cells = {}
  delete state.table.totalsRowSource
  for (const [index, column] of state.table.columns.entries()) {
    delete column.formula; delete column.totalsRowFormula; delete column.totalsRowFunction; delete column.totalsRowFormulaIsArray
    column.officeColumnId = 7 + index
    column.publicSource = { dataType: 'none', meta: { author: { column: column.id } }, style: { font: { italic: true } } }
  }
  if (axis === 'row') {
    state.sheet.rowCount = bound; state.table.range.startRow = bound - endOffset - 3; state.table.range.endRow = bound - endOffset - 1
  } else {
    state.sheet.columnCount = bound; state.table.range.startCol = bound - endOffset - 3; state.table.range.endCol = bound - endOffset - 1
  }
  state.table.meta = { author: { text: 'sparse edge table', values: [false, null, 17] } }
  state.table.styleName = 'EdgeTheme'; state.table.styleDefinition = { name: 'EdgeTheme', wholeStyle: { fill: '#123456' }, headerRowStyle: { font: { bold: true } } }
  state.book.rangeThemes = { EdgeTheme: cloneModel(state.table.styleDefinition) }
  state.table.officeTableId = 17; state.table.officeSource = nativeSource(state.table)
  return state
}
function attachHiddenEdgeTotals(state) {
  const column = state.table.columns[1], cell = createCell(state.table.range.endRow + 1, state.table.range.startCol + 1, false)
  column.totalsRowFunction = 'none'; column.totalsRowFormula = null; column.totalsRowFormulaIsArray = false
  cell.dataType = 'boolean'; cell.display = 'FALSE'; cell.metadata = { author: { text: 'last retained footer' } }
  state.table.totalsRowSource = { version: 1, columns: { [column.id]: { cell, columnFormula: null, formulaIsArray: false } } }
  return cell
}

test('row copy translates hidden totals and column definitions and rebinds physical calculated cells once', () => {
  const state = fixture(), before = cloneModel(state.book), next = plan(state), copy = copiedTable(next), saved = savedTotals(copy)
  const expected = '=C12+$C$4+C$4+$C12+SUM(Orders_2[Input])+SUM(Orders_2)+SUM(Orders_2 [Input])'
  assert.deepEqual(copy.range, { startRow: 10, endRow: 12, startCol: 2, endCol: 4 })
  assert.equal(copy.columns[1].formula, '=C12*2+SUM(Orders_2[Input])')
  assert.equal(copy.columns[1].totalsRowFormula, expected); assert.equal(saved.cell.formula, expected); assert.equal(saved.columnFormula, expected)
  assert.deepEqual([saved.cell.row, saved.cell.col, saved.cell.id], [13, 3, '13:3'])
  const physical = mappedCell(next, copy)
  assert.equal(physical.formula, copy.columns[1].formula)
  assert.deepEqual(physical.metadata.tableCalculatedColumn, { tableId: copy.id, columnId: copy.columns[1].id, formula: physical.formula, formulaIsArray: false })
  assert.equal(next.sheets[0].cells['13:3'], undefined); assert.deepEqual(state.book, before)
})

test('copy before the source uses its insertion-shifted footprint and retains structurally moved absolutes', () => {
  const state = fixture(), next = plan(state, 'row', 0), copy = copiedTable(next), source = next.tables.find(table => table.id === 'orders')
  const expected = '=C2+$C$7+C$7+$C2+SUM(Orders_2[Input])+SUM(Orders_2)+SUM(Orders_2 [Input])'
  assert.deepEqual([source.range.startRow, copy.range.startRow], [5, 0])
  assert.equal(source.columns[1].formula, '=C7*2+SUM(Orders[Input])')
  assert.equal(copy.columns[1].formula, '=C2*2+SUM(Orders_2[Input])')
  assert.equal(savedTotals(copy).cell.formula, expected); assert.equal(mappedCell(next, copy).formula, copy.columns[1].formula)
  assert.deepEqual([savedTotals(source).cell.row, savedTotals(copy).cell.row], [8, 3])
})

test('a complete table inside a larger copied row block uses the table offset within that block', () => {
  const state = fixture(), next = plan(state, 'row', 10, 1, 5), copy = copiedTable(next)
  assert.deepEqual([copy.range.startRow, copy.range.endRow], [11, 13])
  assert.equal(copy.columns[1].formula, '=C13*2+SUM(Orders_2[Input])')
  assert.equal(savedTotals(copy).cell.formula, '=C13+$C$4+C$4+$C13+SUM(Orders_2[Input])+SUM(Orders_2)+SUM(Orders_2 [Input])')
})

test('column copy translates only relative columns and relocates hidden source by stable copied identity', () => {
  const state = fixture(), next = plan(state, 'column'), copy = copiedTable(next), saved = savedTotals(copy)
  assert.deepEqual([copy.range.startCol, copy.range.endCol], [10, 12])
  assert.equal(copy.columns[1].formula, '=K4*2+SUM(Orders_2[Input])')
  assert.equal(saved.cell.formula, '=K4+$C$4+K$4+$C4+SUM(Orders_2[Input])+SUM(Orders_2)+SUM(Orders_2 [Input])')
  assert.deepEqual([saved.cell.row, saved.cell.col, saved.cell.id], [5, 11, '5:11'])
  assert.notEqual(copy.columns[1].id, 'double'); assert.deepEqual(Object.keys(copy.totalsRowSource.columns), [copy.columns[1].id])
  assert.equal(mappedCell(next, copy).formula, copy.columns[1].formula)
})

test('column copy before the source subtracts the already inserted width exactly once', () => {
  const state = fixture(); state.table.totalsRowSource.columns.double.cell.metadata = { tableCalculatedColumn: {
    tableId: 'orders', columnId: 'double', formula: totalsFormula, formulaIsArray: false } }
  const next = plan(state, 'column', 0), copy = copiedTable(next), source = next.tables.find(table => table.id === 'orders')
  assert.deepEqual([source.range.startCol, copy.range.startCol], [5, 0])
  assert.equal(source.columns[1].formula, '=F4*2+SUM(Orders[Input])')
  assert.equal(copy.columns[1].formula, '=A4*2+SUM(Orders_2[Input])')
  assert.equal(savedTotals(copy).cell.formula, '=A4+$F$4+A$4+$F4+SUM(Orders_2[Input])+SUM(Orders_2)+SUM(Orders_2 [Input])')
  assert.equal(savedTotals(copy).cell.metadata.tableCalculatedColumn.tableId, copy.id)
  assert.equal(savedTotals(copy).cell.metadata.tableCalculatedColumn.columnId, copy.columns[1].id)
  assert.equal(mappedCell(next, copy).formula, copy.columns[1].formula)
})

test('all fully copied tables share one simultaneous source-name mapping and source tables retain their bindings', () => {
  const state = fixture(), peer = cloneModel(state.table); peer.id = 'peer'; peer.name = 'Orders_2'; peer.range.startCol = 6; peer.range.endCol = 8
  peer.columns = peer.columns.map((column, index) => ({ ...column, id: `peer-${index}` })); delete peer.totalsRowSource
  peer.columns[1].formula = '=SUM(Orders[Input])+SUM(Orders_2[Input])'; state.book.tables.push(peer)
  setTotals(state, '=SUM(Orders[Input])+SUM(Orders_2[Input])')
  const next = plan(state), ownCopy = next.tables.find(table => table.range.startRow === 10 && table.range.startCol === 2)
  const peerCopy = next.tables.find(table => table.range.startRow === 10 && table.range.startCol === 6)
  assert.equal(ownCopy.name, 'Orders_3'); assert.equal(peerCopy.name, 'Orders_2_2')
  assert.equal(ownCopy.sortInfo.criteria[0].columnId, ownCopy.columns[1].id)
  assert.deepEqual(peerCopy.sortInfo.criteria, [])
  const expected = '=SUM(Orders_3[Input])+SUM(Orders_2_2[Input])'
  assert.equal(savedTotals(ownCopy).cell.formula, expected); assert.equal(peerCopy.columns[1].formula, expected)
  assert.equal(next.tables.find(table => table.id === 'peer').columns[1].formula, '=SUM(Orders[Input])+SUM(Orders_2[Input])')
})

test('bare names resolve against the original owner scope while explicit structured tokens always rebind', () => {
  const state = fixture(); state.sheet.metadata = { localDefinedNames: [{ name: 'Orders', refersTo: '=1' }] }
  setTotals(state, '=Orders+SUM(Orders [Input])+Report!Orders+Report!Orders[Input]')
  const copy = copiedTable(plan(state))
  assert.equal(savedTotals(copy).cell.formula, '=Orders+SUM(Orders_2 [Input])+Report!Orders_2+Report!Orders_2[Input]')
})

test('global and explicitly qualified local names shadow copied bare table names independently', () => {
  const state = fixture(); state.book.metadata = { definedNames: [{ name: 'Orders', refersTo: '=1' }] }
  state.report.metadata = { localDefinedNames: [{ name: 'Orders', refersTo: '=2' }] }
  setTotals(state, '=Orders+Report!Orders+Data!Orders+SUM(Orders[Input])')
  assert.equal(savedTotals(copiedTable(plan(state))).cell.formula, '=Orders+Report!Orders+Data!Orders+SUM(Orders_2[Input])')
})

test('copy names avoid sheet names and all local or global defined names before rebinding formulas', () => {
  const state = fixture(); state.report.name = 'Orders_2'
  state.book.metadata = { definedNames: [{ name: 'Orders_3', refersTo: '=1' }] }
  state.sheet.metadata = { localDefinedNames: [{ name: 'Orders_4', refersTo: '=2' }] }
  const copy = copiedTable(plan(state))
  assert.equal(copy.name, 'Orders_5'); assert.ok(savedTotals(copy).cell.formula.includes('SUM(Orders_5[Input])'))
})

test('strings, implicit captions, function names and external structured references survive copy table rebinding', () => {
  const state = fixture()
  setTotals(state, '=SUM(Orders [Input])+[@Input]+"Orders[Input]"+Other[Orders]+Orders(1)+\'[Book.xlsx]Data\'!Orders[Input]+Data:Report!Orders[Input]')
  assert.equal(savedTotals(copiedTable(plan(state))).cell.formula,
    '=SUM(Orders_2 [Input])+[@Input]+"Orders[Input]"+Other[Orders]+Orders(1)+\'[Book.xlsx]Data\'!Orders[Input]+Data:Report!Orders[Input]')
})

test('single-cell CSE and source-calendar proofs follow the copied expression without changing their attributes', () => {
  const state = fixture(), source = state.table.totalsRowSource.columns.double
  state.table.columns[1].totalsRowFormulaIsArray = source.formulaIsArray = true
  source.cell.metadata = { nativeFormula: { type: 'array', formula: totalsFormula, attributes: { aca: '1' } },
    chartDependencyFormulaSource: { version: 1, formula: totalsFormula, date1904: true, dateResult: true, aliasSheetId: sheetId },
    chartDependencyDateSource: { version: 1, value: 1, date1904: true, targetValue: 1463, targetDate1904: false, targetFormula: totalsFormula } }
  source.cell.value = 1463; source.cell.display = '1463'
  const copy = copiedTable(plan(state, 'row', 0)), saved = savedTotals(copy), formula = copy.columns[1].totalsRowFormula
  assert.equal(saved.formulaIsArray, true); assert.equal(saved.cell.metadata.nativeFormula.formula, formula)
  assert.deepEqual(saved.cell.metadata.nativeFormula.attributes, { aca: '1' })
  assert.equal(saved.cell.metadata.chartDependencyFormulaSource.formula, formula)
  assert.equal(saved.cell.metadata.chartDependencyFormulaSource.aliasSheetId, sheetId)
  assert.equal(saved.cell.metadata.chartDependencyDateSource.targetFormula, formula)
  assert.equal(saved.cell.metadata.chartDependencyDateSource.date1904, true)
  assert.deepEqual(normalizeSheetTableTotalsRowSource(copy.totalsRowSource, copy), copy.totalsRowSource)
})

test('builtin subtotal definitions remain builtin while their captured formula binds the copied table', () => {
  const state = fixture(), column = state.table.columns[1], saved = state.table.totalsRowSource.columns.double
  column.totalsRowFunction = 'sum'; column.totalsRowFormula = null
  saved.cell.formula = saved.columnFormula = sheetTableTotalsFormula(state.table, column)
  const copy = copiedTable(plan(state))
  assert.equal(copy.columns[1].totalsRowFunction, 'sum'); assert.equal(copy.columns[1].totalsRowFormula, null)
  assert.equal(savedTotals(copy).cell.formula, '=SUBTOTAL(109,Orders_2[Double])')
  assert.equal(savedTotals(copy).columnFormula, '=SUBTOTAL(109,Orders_2[Double])')
})

test('typed rich hidden content and its named-style dependencies remain independently owned after copying', () => {
  const state = fixture(), cell = setTotals(state, null); cell.value = false; cell.display = 'FALSE'; cell.dataType = 'boolean'
  cell.richText = [{ text: 'rich', bold: true }]; cell.authoredStyleReference = 'Named'; cell.authoredStyle = { font: { italic: true } }
  state.book.styles = { Named: { fill: '#abcdef', font: { bold: true } } }
  state.table.totalsRowSource.columns.double.styles = cloneModel(state.book.styles)
  const next = plan(state), copy = copiedTable(next), original = next.tables.find(table => table.id === 'orders'), saved = savedTotals(copy)
  assert.equal(saved.cell.value, false); assert.equal(saved.cell.dataType, 'boolean'); assert.deepEqual(saved.cell.richText, cell.richText)
  assert.deepEqual(saved.styles, state.book.styles); assert.equal(saved.cell.authoredStyleReference, 'Named')
  saved.cell.richText[0].text = 'changed'; saved.styles.Named.fill = '#000000'
  assert.equal(savedTotals(original).cell.richText[0].text, 'rich'); assert.equal(savedTotals(original).styles.Named.fill, '#abcdef')
})

test('hidden inline images acquire copy identity and sparklines receive the same table and coordinate mapping', () => {
  const state = fixture(), cell = setTotals(state, null)
  cell.image = { id: 'inline-original', resource: { id: 'resource', name: 'pixel', mimeType: 'image/png',
    source: 'https://example.invalid/image.png', width: 1, height: 1, byteLength: 0 }, altText: 'footer', title: 'pixel' }
  cell.sparkline = { type: 'line', sourceRange: '=C4:C5+SUM(Orders[Input])' }
  const next = plan(state), copy = copiedTable(next), saved = savedTotals(copy)
  assert.notEqual(saved.cell.image.id, 'inline-original'); assert.equal(saved.cell.image.resource.id, 'resource')
  assert.equal(saved.cell.sparkline.sourceRange, '=C12:C13+SUM(Orders_2[Input])')
  assert.equal(savedTotals(next.tables.find(table => table.id === 'orders')).cell.image.id, 'inline-original')
})

test('copied filter positions and sort-column identities stay attached to the same newly copied table', () => {
  const state = fixture(); state.table.autoFilter = { range: { ...state.table.range }, columns: { 3: { kind: 'values', selectedItems: [80] } }, filteredRows: [4] }
  const copy = copiedTable(plan(state, 'column'))
  assert.deepEqual(copy.autoFilter.range, copy.range); assert.deepEqual(Object.keys(copy.autoFilter.columns), ['11'])
  assert.deepEqual(copy.autoFilter.filteredRows, [4]); assert.equal(copy.sortInfo.criteria[0].columnId, copy.columns[1].id)
})

test('an uncopied other-sheet owner receives structural A1 changes without copied table-name rebinding', () => {
  const state = fixture(), peerCell = createCell(2, 0, null), formula = '=SUM(Orders[Input])+Data!C12'
  peerCell.formula = formula
  const peer = { id: 'report-table', name: 'ReportTable', sheetId: 'report', range: { startRow: 0, endRow: 1, startCol: 0, endCol: 0 },
    columns: [{ id: 'report-column', name: 'Value', formula, totalsRowFunction: 'custom', totalsRowFormula: formula }],
    showHeaderRow: true, showTotalsRow: false, styleName: 'table-default-0',
    totalsRowSource: { version: 1, columns: { 'report-column': { cell: peerCell, columnFormula: formula, formulaIsArray: false } } } }
  state.book.tables.push(peer)
  const next = plan(state), after = next.tables.find(table => table.id === peer.id)
  assert.equal(after.columns[0].formula, '=SUM(Orders[Input])+Data!C15')
  assert.equal(after.totalsRowSource.columns['report-column'].cell.formula, '=SUM(Orders[Input])+Data!C15')
  assert.equal(after.name, 'ReportTable'); assert.deepEqual(after.range, peer.range)
})

test('ordinary insertion retains the original source identity and changes only structural references', () => {
  const state = fixture(), next = plan(state, 'row', 0, 0, 2, 'insert'), table = next.tables[0]
  assert.equal(next.tables.length, 1); assert.equal(table.id, 'orders'); assert.equal(table.name, 'Orders')
  assert.equal(table.columns[1].formula, '=C6*2+SUM(Orders[Input])')
  assert.equal(savedTotals(table).cell.formula, '=C6+$C$6+C$6+$C6+SUM(Orders[Input])+SUM(Orders)+SUM(Orders [Input])')
  assert.deepEqual(Object.keys(table.totalsRowSource.columns), ['double'])
})

test('ordinary full-table movement preserves the authored table name and stable hidden column keys', () => {
  const state = fixture(), next = plan(state, 'row', 10, 2, 3, 'move'), table = next.tables[0]
  assert.equal(next.tables.length, 1); assert.equal(table.id, 'orders'); assert.equal(table.name, 'Orders')
  assert.deepEqual([table.range.startRow, table.range.endRow], [7, 9]); assert.equal(table.columns[1].formula, '=C9*2+SUM(Orders[Input])')
  assert.equal(savedTotals(table).cell.row, 10); assert.deepEqual(Object.keys(table.totalsRowSource.columns), ['double'])
})

test('copying partial table axes or inserting the copy inside its footprint does not invent a second table', () => {
  for (const [start, count, destination] of [[3, 1, 10], [2, 3, 4]]) {
    const state = fixture(), next = plan(state, 'row', destination, start, count), table = next.tables[0]
    assert.equal(next.tables.length, 1); assert.equal(table.name, 'Orders'); assert.equal(table.id, 'orders')
    assert.deepEqual(Object.keys(table.totalsRowSource.columns), ['double'])
    assert.deepEqual(normalizeSheetTableTotalsRowSource(table.totalsRowSource, table), table.totalsRowSource)
  }
})

test('a stale copied footer proof rejects the detached plan without mutating the authoritative input', () => {
  const state = fixture(); state.table.totalsRowSource.columns.double.columnFormula = '=Stale()'
  const before = cloneModel(state.book)
  assert.throws(() => plan(state), /TABLE_TOTALS_SOURCE_STALE|TABLE_TOTALS_SOURCE_INVALID/)
  assert.deepEqual(state.book, before)
})

test('a copied hidden footer beyond the Office grid is rejected without publishing or materializing a virtual cell', () => {
  const state = fixture(); state.sheet.rowCount = 1_048_576
  const before = cloneModel(state.book)
  assert.throws(() => plan(state, 'row', 1_048_573), /TABLE_TOTALS_SOURCE_INVALID/)
  assert.deepEqual(state.book, before); assert.equal(state.sheet.cells['1048576:3'], undefined)
})

test('copied column public metadata is detached from the retained table before any later author edit', () => {
  const state = fixture(); state.table.columns[1].publicSource = { dataType: 'number', meta: { author: { label: 'original' } }, style: { font: { italic: true } } }
  const next = plan(state), copy = copiedTable(next), retained = next.tables.find(table => table.id === 'orders')
  copy.columns[1].publicSource.meta.author.label = 'copy'; copy.columns[1].publicSource.style.font.italic = false
  assert.equal(retained.columns[1].publicSource.meta.author.label, 'original')
  assert.equal(retained.columns[1].publicSource.style.font.italic, true)
  assert.equal(state.table.columns[1].publicSource.meta.author.label, 'original')
})

test('stale calculated-cell metadata cannot acquire a new table identity by copying its current expression', () => {
  const state = fixture(); state.sheet.cells['3:3'].metadata.tableCalculatedColumn.formula = '=Old()'
  const next = plan(state), copy = copiedTable(next), cell = mappedCell(next, copy)
  assert.equal(cell.formula, '=C12*2+SUM(Orders_2[Input])')
  assert.equal(cell.metadata.tableCalculatedColumn.formula, '=Old()'); assert.equal(cell.metadata.tableCalculatedColumn.tableId, 'orders')
})

test('copy suffix allocation respects the 255 UTF-16 limit without leaving a split surrogate', () => {
  const state = fixture(), name = 'A'.repeat(252) + '😀X'; state.table.name = name
  delete state.table.totalsRowSource; delete state.table.columns[1].formula; delete state.table.columns[1].totalsRowFormula
  const copy = copiedTable(plan(state))
  assert.equal(copy.name, 'A'.repeat(252) + '_2'); assert.ok(copy.name.length <= 255)
  assert.equal(/[\ud800-\udbff]$/.test(copy.name.slice(0, -2)), false)
})

test('newly copied conditional and validation rules rebind copied tables after their existing relative translation', () => {
  for (const [destination, address] of [[10, 'C12'], [0, 'C2']]) {
    const state = fixture()
    state.sheet.conditionalFormats = [{ id: 'original-cf', type: 'expression', formula1: '=C4+SUM(Orders[Input])>0',
      ranges: [{ ...state.table.range }], priority: 1, stopIfTrue: false, style: { fill: '#abcdef' } }]
    state.sheet.dataValidations = [{ id: 'original-dv', type: 'custom', formula1: '=C4+SUM(Orders)>0', ranges: [{ ...state.table.range }], allowBlank: true }]
    const next = plan(state, 'row', destination), sheet = next.sheets[0], copy = copiedTable(next)
    assert.equal(sheet.conditionalFormats.find(rule => rule.id !== 'original-cf').formula1, `=${address}+SUM(${copy.name}[Input])>0`)
    assert.equal(sheet.dataValidations.find(rule => rule.id !== 'original-dv').formula1, `=${address}+SUM(${copy.name})>0`)
    assert.ok(sheet.conditionalFormats.find(rule => rule.id === 'original-cf').formula1.includes('SUM(Orders[Input])'))
    assert.ok(sheet.dataValidations.find(rule => rule.id === 'original-dv').formula1.includes('SUM(Orders)'))
  }
})

test('copied rule formulas retain scope, threshold kinds, literal lists and checkbox labels', () => {
  const state = fixture(); state.sheet.metadata = { localDefinedNames: [{ name: 'Orders', refersTo: '=1' }] }
  state.sheet.conditionalFormats = [{ id: 'scale', type: 'colorScale', formula1: '', ranges: [{ ...state.table.range }],
    config: { min: { type: 'formula', value: '=SUM(Orders)+SUM(Orders[Input])' }, max: { type: 'num', value: 10 } }, priority: 1, stopIfTrue: false, style: {} }]
  state.sheet.dataValidations = [
    { id: 'expression', type: 'list', formula1: '=Orders+SUM(Orders[Input])', ranges: [{ ...state.table.range }], allowBlank: true },
    { id: 'literal', type: 'list', formula1: 'Orders[Input],Allowed', ranges: [{ ...state.table.range }], allowBlank: true },
    { id: 'checkbox', type: 'checkbox', formula1: 'Orders', formula2: 'Orders[Input]', ranges: [{ ...state.table.range }], allowBlank: true },
  ]
  const next = plan(state), sheet = next.sheets[0], oldIds = new Set(['expression', 'literal', 'checkbox'])
  const copiedRules = sheet.dataValidations.filter(rule => !oldIds.has(rule.id)), threshold = sheet.conditionalFormats.find(rule => rule.id !== 'scale')
  assert.equal(threshold.config.min.value, '=SUM(Orders)+SUM(Orders_2[Input])'); assert.deepEqual(threshold.config.max, { type: 'num', value: 10 })
  assert.ok(copiedRules.some(rule => rule.formula1 === '=Orders+SUM(Orders_2[Input])'))
  assert.ok(copiedRules.some(rule => rule.formula1 === 'Orders[Input],Allowed'))
  assert.ok(copiedRules.some(rule => rule.type === 'checkbox' && rule.formula1 === 'Orders' && rule.formula2 === 'Orders[Input]'))
})

test('row insertion refuses to clip sparse last-row table metadata when no tail cell exists', () => {
  const state = edgeFixture('row'), before = cloneModel(state.book)
  assert.deepEqual(state.sheet.cells, {})
  assert.throws(() => plan(state, 'row', 0, 0, 1, 'insert'), /TABLE_AXIS_LIMIT/)
  assert.deepEqual(state.book, before); assert.equal(state.table.range.endRow, 1_048_575)
})

test('column insertion inside a sparse edge table refuses partial clipping and preserves native and author styles', () => {
  const state = edgeFixture('column'), before = cloneModel(state.book), old = cloneModel(state.table)
  assert.throws(() => plan(state, 'column', 0, state.table.range.endCol - 1, 1, 'insert'), /TABLE_AXIS_LIMIT/)
  assert.deepEqual(state.table.officeSource, old.officeSource); assert.deepEqual(state.table.meta, old.meta)
  assert.deepEqual(state.table.columns.map(column => column.publicSource), old.columns.map(column => column.publicSource))
  assert.deepEqual(state.table.styleDefinition, old.styleDefinition); assert.deepEqual(state.book, before)
})

test('an insertion pushing the whole sparse table outside the grid rejects before the table can disappear', () => {
  for (const axis of ['row', 'column']) {
    const state = edgeFixture(axis), before = cloneModel(state.book)
    assert.throws(() => plan(state, axis, 0, 0, 4, 'insert'), /TABLE_AXIS_LIMIT/)
    assert.equal(state.book.tables.length, 1); assert.deepEqual(state.book, before)
  }
})

test('copying blank axes before or into an existing sparse edge table cannot discard its metadata', () => {
  for (const axis of ['row', 'column']) for (const destination of [0, maximum(axis) - 2]) {
    const state = edgeFixture(axis), before = cloneModel(state.book)
    assert.throws(() => plan(state, axis, destination, 0, 1), /TABLE_AXIS_LIMIT/)
    assert.deepEqual(state.book, before)
  }
})

test('copying an entire edge table to the front preserves the original table by refusing its overflowing insertion', () => {
  for (const axis of ['row', 'column']) {
    const state = edgeFixture(axis), before = cloneModel(state.book), first = axis === 'row' ? state.table.range.startRow : state.table.range.startCol
    assert.throws(() => plan(state, axis, 0, first, 3), /TABLE_AXIS_LIMIT/)
    assert.deepEqual(state.book, before); assert.equal(state.book.tables.length, 1)
  }
})

test('an insertion ending exactly at the last physical row or column retains every table source and style field', () => {
  for (const axis of ['row', 'column']) {
    const state = edgeFixture(axis, 1), before = cloneModel(state.book), next = plan(state, axis, 0, 0, 1, 'insert'), table = next.tables[0]
    const end = axis === 'row' ? table.range.endRow : table.range.endCol
    assert.equal(end, maximum(axis) - 1); assert.equal(table.id, state.table.id)
    assert.deepEqual(table.meta, state.table.meta); assert.deepEqual(table.officeSource, state.table.officeSource)
    assert.deepEqual(table.columns, state.table.columns); assert.deepEqual(table.styleDefinition, state.table.styleDefinition)
    assert.deepEqual(next.rangeThemes, state.book.rangeThemes); assert.deepEqual(state.book, before)
  }
})

test('insertion and copy after a near-edge table remain legal when their new interval fits the grid', () => {
  for (const axis of ['row', 'column']) for (const kind of ['insert', 'copy']) {
    const state = edgeFixture(axis, 1), before = cloneModel(state.book), destination = maximum(axis) - 1
    const next = plan(state, axis, destination, kind === 'insert' ? destination : 0, 1, kind)
    assert.equal(next.tables.length, 1); assert.deepEqual(cloneModel(next.tables[0]), state.table); assert.deepEqual(state.book, before)
  }
})

test('a later overflowing edit discards the entire detached multi-edit plan including its earlier legal deletion', () => {
  const state = edgeFixture('column'), before = cloneModel(state.book)
  assert.throws(() => planWorkbookAxisStructureCommand(state.book, sheetId, [
    { axis: 'column', kind: 'delete', start: 0, count: 1 }, { axis: 'column', kind: 'insert', start: 0, count: 2 },
  ]), /TABLE_AXIS_LIMIT/)
  assert.deepEqual(state.book, before)
})

test('the shared table resource entry also refuses an out-of-grid new copy independently of the outer axis command', () => {
  const state = fixture(), before = cloneModel(state.table)
  assert.throws(() => transformSheetTableForAxisEdit(state.table, { axis: 'row', kind: 'copy', start: 2, count: 3, destination: 1_048_574 }), /TABLE_AXIS_LIMIT/)
  assert.deepEqual(state.table, before)
})

test('ordinary insertion admits a hidden footer whose final virtual point is exactly the last Office row', () => {
  const state = edgeFixture('row', 2); attachHiddenEdgeTotals(state)
  const before = cloneModel(state.book), next = plan(state, 'row', 0, 0, 1, 'insert'), table = next.tables[0], saved = savedTotals(table)
  assert.equal(table.range.endRow, 1_048_574); assert.equal(saved.cell.row, 1_048_575)
  assert.equal(saved.cell.value, false); assert.equal(saved.cell.dataType, 'boolean')
  assert.deepEqual(normalizeSheetTableTotalsRowSource(table.totalsRowSource, table), table.totalsRowSource)
  assert.equal(next.sheets[0].cells['1048575:3'], undefined); assert.deepEqual(state.book, before)
})

test('a final virtual footer beyond the grid still rejects even when its physical table would exactly fit', () => {
  const state = edgeFixture('row', 1); attachHiddenEdgeTotals(state)
  const before = cloneModel(state.book)
  assert.throws(() => plan(state, 'row', 0, 0, 1, 'insert'), /TABLE_TOTALS_SOURCE_INVALID/)
  assert.deepEqual(state.book, before)
})

test('column insertion can move a hidden table onto XFD because footer virtuality adds a row rather than a column', () => {
  const state = edgeFixture('column', 1); attachHiddenEdgeTotals(state)
  const next = plan(state, 'column', 0, 0, 1, 'insert'), table = next.tables[0], saved = savedTotals(table)
  assert.equal(table.range.endCol, 16_383); assert.equal(saved.cell.col, 16_382); assert.equal(saved.cell.row, 5)
  assert.equal(saved.cell.value, false); assert.deepEqual(normalizeSheetTableTotalsRowSource(table.totalsRowSource, table), table.totalsRowSource)
})

test('owned hide and show finalizers still consume their temporary footer outside the grid at the Office last row', () => {
  const state = edgeFixture('row'), last = 1_048_575; state.table.showTotalsRow = true
  const key = `${last}:3`; state.sheet.cells[key] = createCell(last, 3, false); state.sheet.cells[key].metadata = { author: { retained: true } }
  const peer = cloneModel(state.table); peer.id = 'side-table'; peer.name = 'SideTable'; peer.range.startCol = 10; peer.range.endCol = 12
  peer.columns = peer.columns.map(column => ({ ...column, id: `side-${column.id}` })); peer.officeTableId = 18; peer.officeSource = nativeSource(peer, 18)
  state.book.tables.push(peer)
  const before = cloneModel(state.book), target = { unitId, sheetId, tableId: 'orders' }
  const hidden = planSheetTableDesignCommand(state.book, { ...target, showTotalsRow: false }, 'local-user').workbook
  assert.equal(hidden.tables[0].range.endRow, last - 1); assert.equal(savedTotals(hidden.tables[0]).cell.row, last)
  const shown = planSheetTableDesignCommand(hidden, { ...target, showTotalsRow: true }, 'local-user').workbook
  assert.equal(shown.tables[0].range.endRow, last); assert.equal(shown.tables[0].totalsRowSource, undefined)
  assert.equal(shown.sheets[0].cells[key].value, false); assert.deepEqual(shown.sheets[0].cells[key].metadata.author, { retained: true })
  assert.deepEqual(shown.tables.find(table => table.id === 'side-table'), peer)
  assert.ok(Object.values(shown.sheets[0].cells).every(cell => cell.row <= last)); assert.deepEqual(state.book, before)
})

describe('API boundary transactions', () => {
  let server, sdk
  beforeAll(async () => {
    const { createServer } = await import('vite')
    server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
    sdk = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
  }, 60_000)
  afterAll(async () => { await server?.close() })
  test('API boundary refusal and explicit command cancellation retain model identity, revision, history, selection and content events', async () => {
    let studio
    try {
      const state = edgeFixture('column')
      studio = new sdk.OfficeStudio({ workbook: state.book }); const api = sdk.FOffice.newAPI(studio), sheet = api.getActiveWorkbook().getActiveSheet()
      sheet.getRange('A1').activate()
      const current = studio.getWorkbookModel(unitId), before = cloneModel(current), selection = cloneModel(studio.getSelectionState())
      const depth = () => ({ revision: studio.getWorkbookRevision(unitId), savepoint: studio.editor.history.captureSavepoint(unitId),
        undo: studio.editor.history.units[unitId]?.undo.length ?? 0, redo: studio.editor.history.units[unitId]?.redo.length ?? 0 })
      const history = depth(), events = [], command = 'sheet.command.insert-col-before', input = { unitId, sheetId, index: 0, count: 1 }
      api.addEvent(api.Event.SheetStructureChanged, event => events.push(event)); api.addEvent(api.Event.SheetValueChanged, event => events.push(event))
      assert.throws(() => api.executeCommandSync(command, input), /TABLE_AXIS_LIMIT/)
      assert.equal(studio.getWorkbookModel(unitId), current); assert.deepEqual(current, before)
      assert.deepEqual(depth(), history); assert.deepEqual(studio.getSelectionState(), selection); assert.deepEqual(events, [])
      const veto = api.addEvent(api.Event.BeforeCommandExecute, event => { if (event.id === command) event.cancel = true })
      try { assert.equal(api.executeCommandSync(command, input), false) } finally { veto.dispose() }
      assert.equal(studio.getWorkbookModel(unitId), current); assert.deepEqual(current, before)
      assert.deepEqual(depth(), history); assert.deepEqual(studio.getSelectionState(), selection); assert.deepEqual(events, [])
    } finally { studio?.dispose() }
  })
})
