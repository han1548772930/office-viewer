import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankSheet, createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { normalizeSheetTableTotalsRowSource, reconcileSheetTableTotalsRowSources, hydrateSheetTableTotalsStyleDependencies } from '../src/features/sheet-tables/sheet-table-totals-source.ts'
import { workbookTableThemeExportContext } from '../src/features/sheet-tables/sheet-table-export-context.ts'
import { rewriteWorkbookWorksheetReferences } from '../src/features/sheet-workbench/sheet-worksheet-references.ts'
import { planSheetTableRowCommand } from '../src/features/sheet-tables/sheet-table-rows.ts'
import { applyWorkbookFormulaCalendarSource, normalizeWorkbookFormulaCalendarSource } from '../src/parser/workbookFormulaCalendar.ts'

// Deferred shared/model contracts, distinct from the Sheets API/UI drafts.
function fixture() {
  const book = createBlankWorkbook(); book.id = 'hidden-shared'; book.calculationMode = 'manual'
  const sheet = book.sheets[0]; sheet.id = book.activeSheetId = 'data'; sheet.name = 'Data'; sheet.rowCount = 20
  for (let row = 0; row < 4; row++) for (let col = 0; col < 2; col++) sheet.cells[`${row}:${col}`] = createCell(row, col, row ? row * 10 : col ? 'Amount' : 'Item')
  const formula = '=SUM(Data!A2:A4)', cell = createCell(4, 1, 60); cell.formula = formula; cell.authoredStyleReference = 'HiddenNamed'
  cell.metadata = { nativeFormula: { type: 'array', formula, attributes: { aca: '1' } },
    chartDependencyFormulaSource: { version: 1, formula, date1904: false, dateResult: false, aliasSheetId: sheet.id } }
  const table = { id: 'orders', name: 'Orders', sheetId: sheet.id, range: { startRow: 0, endRow: 3, startCol: 0, endCol: 1 },
    columns: [{ id: 'item', name: 'Item' }, { id: 'amount', name: 'Amount', totalsRowFunction: 'custom', totalsRowFormula: formula, totalsRowFormulaIsArray: true }],
    showHeaderRow: true, showTotalsRow: false, styleName: 'table-default-0',
    totalsRowSource: { version: 1, columns: { amount: { cell, columnFormula: formula, formulaIsArray: true, styles: { HiddenNamed: { fill: '#112233' } } } } } }
  book.tables = [table]; book.styles = { HiddenNamed: { fill: '#112233' } }
  return { book, sheet, table, source: table.totalsRowSource.columns.amount }
}

test('normalization preserves detached typed content, native attributes and the necessary named-style definition', () => {
  const { table, source } = fixture(), normalized = normalizeSheetTableTotalsRowSource(table.totalsRowSource, table)
  assert.deepEqual(normalized.columns.amount, source)
  normalized.columns.amount.cell.metadata.nativeFormula.attributes.aca = '0'
  normalized.columns.amount.styles.HiddenNamed.fill = '#FFFFFF'
  assert.equal(source.cell.metadata.nativeFormula.attributes.aca, '1'); assert.equal(source.styles.HiddenNamed.fill, '#112233')
})

test('invalid owner geometry, stale formula and array proofs, missing dependencies and byte overflow reject source admission', () => {
  const { table } = fixture()
  for (const change of [source => { source.cell.col = 0 }, source => { source.columnFormula = '=Old()' },
    source => { source.formulaIsArray = false }, source => { delete source.styles }, source => { source.cell.value = Infinity },
    source => { source.cell.metadata.oversized = 'x'.repeat(1024 * 1024) }]) {
    const value = cloneModel(table.totalsRowSource); change(value.columns.amount)
    assert.throws(() => normalizeSheetTableTotalsRowSource(value, table))
  }
})

test('controlled formula rewrites advance only matching provenance and relocate the virtual footer without publishing cells', () => {
  const { book } = fixture(), candidate = cloneModel(book), table = candidate.tables[0]
  table.range.endRow++; table.columns[1].totalsRowFormula = '=SUM(Data!A2:A5)'
  reconcileSheetTableTotalsRowSources(candidate, book)
  const saved = table.totalsRowSource.columns.amount
  assert.equal(saved.cell.id, '5:1'); assert.equal(saved.cell.formula, table.columns[1].totalsRowFormula)
  assert.equal(saved.cell.metadata.nativeFormula.formula, saved.cell.formula)
  assert.equal(saved.cell.metadata.chartDependencyFormulaSource.formula, saved.cell.formula)
  assert.equal(candidate.sheets[0].cells['5:1'], undefined); assert.equal(book.tables[0].range.endRow, 3)
})

test('a real table-row insertion rewrites hidden native/import owners and its authoritative total formula once', () => {
  const { book, table } = fixture(), before = cloneModel(book)
  const result = planSheetTableRowCommand(book, { unitId: book.id, tableId: table.id, sheetId: table.sheetId, index: 2 }, 'insert', 'local-user').workbook
  const next = result.tables[0], saved = next.totalsRowSource.columns.amount
  assert.equal(next.range.endRow, 4); assert.equal(next.columns[1].totalsRowFormula, '=SUM(Data!A2:A5)')
  assert.equal(saved.cell.formula, next.columns[1].totalsRowFormula); assert.equal(saved.columnFormula, saved.cell.formula)
  assert.equal(saved.cell.row, 5); assert.equal(saved.cell.metadata.nativeFormula.attributes.aca, '1')
  assert.deepEqual(book, before)
})

test('worksheet rename transforms hidden reference owners and authority together while source cells remain outside the grid', () => {
  const { book, sheet } = fixture(), candidate = cloneModel(book); candidate.sheets[0].name = 'Renamed'
  rewriteWorkbookWorksheetReferences(candidate, book, { sheetId: sheet.id, oldName: 'Data', newName: 'Renamed' })
  const next = candidate.tables[0], saved = next.totalsRowSource.columns.amount
  assert.ok(saved.cell.formula.includes("'Renamed'!")); assert.ok(!saved.cell.formula.includes('Data!'))
  assert.equal(saved.columnFormula, next.columns[1].totalsRowFormula); assert.equal(candidate.sheets[0].cells['4:1'], undefined)
})

test('Office style identity collisions allocate an independent binding while internal live edits are used by a detached export', () => {
  const { book, source } = fixture(); book.styles.HiddenNamed.fill = '#998877'
  const internal = cloneModel(book); hydrateSheetTableTotalsStyleDependencies(internal)
  assert.equal(internal.tables[0].totalsRowSource.columns.amount.styles.HiddenNamed.fill, '#998877')
  const external = cloneModel(book); hydrateSheetTableTotalsStyleDependencies(external, true)
  const restored = external.tables[0].totalsRowSource.columns.amount, alias = restored.cell.authoredStyleReference
  assert.notEqual(alias, 'HiddenNamed'); assert.equal(external.styles.HiddenNamed.fill, '#998877'); assert.equal(external.styles[alias].fill, '#112233')
  const context = workbookTableThemeExportContext(book)
  assert.equal(context.tables[0].totalsRowSource.columns.amount.styles.HiddenNamed.fill, '#998877')
  assert.equal(source.styles.HiddenNamed.fill, '#112233')
})

function calendarFixture() {
  const h = fixture(), helper = createBlankSheet('Calc'); helper.id = 'new-calc'; helper.visible = false; helper.metadata = { hiddenState: 'veryHidden' }
  h.book.sheets.push(helper); h.source.cell.metadata.chartDependencyFormulaSource.aliasSheetId = 'old-calc'
  const source = { version: 1, date1904: h.book.date1904, sheets: [{ name: h.sheet.name, sheetId: 'old-data', officeSheetId: 1, cells: [],
    import: { version: 1, formulaAliases: { sheets: { original: 'Data' }, names: {}, tables: {} } } }],
  helpers: [{ name: 'Calc', sheetId: 'old-calc', officeSheetId: 2, date1904: false, fingerprint: '0123456789abcdef', reclaim: true }], tables: [] }
  return { ...h, helper, calendar: normalizeWorkbookFormulaCalendarSource(source) }
}

test('hidden-only alias consumers restore current IDs and keep their admitted calculation family without changing the author formula', () => {
  const h = calendarFixture(), formula = h.source.cell.formula
  applyWorkbookFormulaCalendarSource(h.book, [], [], h.calendar)
  assert.equal(h.source.cell.metadata.chartDependencyFormulaSource.aliasSheetId, h.helper.id)
  assert.equal(h.source.cell.formula, formula); assert.equal(h.book.sheets.includes(h.helper), true)
  assert.equal(h.book.metadata.formulaCalendarImport.reclaimedSheets, 0)
  assert.equal(h.sheet.metadata.chartDependencyImport.formulaAliases.sheets.original, 'Data')
})

test('a missing live hidden alias refuses calendar adoption before source publication or helper reclamation', () => {
  const h = calendarFixture(); h.source.cell.metadata.chartDependencyFormulaSource.aliasSheetId = 'missing'
  const before = cloneModel(h.book)
  assert.throws(() => applyWorkbookFormulaCalendarSource(h.book, [], [], h.calendar), /hidden footer calculation alias owner is missing/)
  assert.deepEqual(h.book, before)
})

test('stale hidden formula provenance does not acquire a new alias identity or retain unused calculation helpers', () => {
  const h = calendarFixture(); h.source.cell.metadata.chartDependencyFormulaSource.formula = '=Old()'
  applyWorkbookFormulaCalendarSource(h.book, [], [], h.calendar)
  assert.equal(h.source.cell.metadata.chartDependencyFormulaSource.aliasSheetId, 'old-calc')
  assert.equal(h.book.sheets.includes(h.helper), false); assert.equal(h.source.cell.formula, h.table.columns[1].totalsRowFormula)
})

test('multiple hidden cells sharing one imported named style retain one alias binding after a collision', () => {
  const { book, source } = fixture(), peer = cloneModel(book.tables[0]); peer.id = 'peer'; peer.name = 'Peer'; peer.range.startRow = 6; peer.range.endRow = 9
  const cell = peer.totalsRowSource.columns.amount.cell; cell.id = '10:1'; cell.row = 10
  book.tables.push(peer); book.styles.HiddenNamed.fill = '#FFFFFF'; hydrateSheetTableTotalsStyleDependencies(book, true)
  const reference = source.cell.authoredStyleReference, peerReference = peer.totalsRowSource.columns.amount.cell.authoredStyleReference
  assert.equal(reference, peerReference); assert.notEqual(reference, 'HiddenNamed'); assert.equal(book.styles[reference].fill, '#112233')
  book.styles[reference].fill = '#445566'; hydrateSheetTableTotalsStyleDependencies(book)
  assert.equal(source.styles[reference].fill, '#445566'); assert.equal(peer.totalsRowSource.columns.amount.styles[reference].fill, '#445566')
})
