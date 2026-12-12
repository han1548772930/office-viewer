import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { absoluteSheetNameReference, applySheetDefinedName, listSheetDefinedNames } from '../src/features/sheet-workbench/sheet-defined-names.ts'

function fixture() {
  const book = createBlankWorkbook(), sheet = book.sheets[0]
  book.id = 'book'
  sheet.name = "O'Neil Data"
  const entry = { unitId: 'book', id: 'cost', name: 'Cost', formulaOrRefString: absoluteSheetNameReference(sheet.name, [
    { startRow: 0, endRow: 0, startCol: 1, endCol: 1 }, { startRow: 5, endRow: 7, startCol: 0, endCol: 1 },
  ]) }
  const access = { editSheet() {}, editCell() {}, view() {} }
  return { book, sheet, entry, access }
}

test('absolute multi-area references, scope, hidden state and comments survive metadata projection', () => {
  const { book, sheet, entry, access } = fixture()
  assert.equal(entry.formulaOrRefString, "'O''Neil Data'!$B$1,'O''Neil Data'!$A$6:$B$8")
  applySheetDefinedName(book, 'insert', entry, access)
  const updated = { ...entry, comment: '财务', hidden: true, localSheetId: sheet.id }
  applySheetDefinedName(book, 'set', updated, access)
  assert.deepEqual(listSheetDefinedNames(book, book.id, access.view), [updated])
  const denied = (_, range) => { if (range?.endRow === 7) throw new Error('denied') }
  assert.deepEqual(listSheetDefinedNames(book, book.id, denied), [])
  assert.throws(() => applySheetDefinedName(book, 'remove', updated, { ...access, view: denied }), /denied/)
  assert.equal(book.metadata.definedNames.length, 1)
})

test('renames update bound names and formulas without capturing strings, tables or lexical bindings', () => {
  const { book, sheet, entry, access } = fixture()
  sheet.metadata = { localDefinedNames: [{ name: entry.name, id: entry.id, refersTo: '=A1', vendor: 3 }] }
  book.metadata = { definedNames: [{ name: 'Alias', refersTo: '=Cost' }] }
  sheet.cells['0:2'] = { ...createCell(0, 2, null), formula: '=Cost+LET(Cost,1,Cost)+TableX[Cost]+"Cost"' }
  const next = { ...entry, name: 'Amount', localSheetId: sheet.id }
  applySheetDefinedName(book, 'set', next, access)
  assert.equal(sheet.cells['0:2'].formula, '=Amount+LET(Cost,1,Cost)+TableX[Cost]+"Cost"')
  assert.equal(book.metadata.definedNames[0].refersTo, '=Amount')
  assert.equal(book.metadata.definedNames[1].vendor, 3)
  assert.deepEqual(sheet.metadata.localDefinedNames, [])
  applySheetDefinedName(book, 'remove', next, access)
  assert.equal(sheet.cells['0:2'].formula, '=#REF!+LET(Cost,1,Cost)+TableX[Cost]+"Cost"')
  assert.equal(book.metadata.definedNames[0].refersTo, '=#REF!')
})

test('reject invalid, protected, ambiguous or reserved definitions before insertion', () => {
  const { book, entry, access } = fixture()
  for (const name of ['A1', 'SUM', '_xlnm.Print_Area', 'a b', 'R1C1', 'TRUE']) assert.throws(() => applySheetDefinedName(book, 'insert', { ...entry, name }, access))
  assert.throws(() => applySheetDefinedName(book, 'insert', { ...entry, localSheetId: 'missing' }, access))
  assert.throws(() => applySheetDefinedName(book, 'insert', entry, { ...access, customFunctions: [{ name: 'COST' }] }))
  applySheetDefinedName(book, 'insert', entry, access)
  assert.throws(() => applySheetDefinedName(book, 'insert', { ...entry, id: 'other', name: 'COST' }, access))
  assert.equal(book.metadata.definedNames.length, 1)
})


test('protected references follow aliases transitively and ignore shadowed LET identifiers', () => {
  const { book } = fixture()
  book.metadata = { definedNames: [{ name: 'Cost', refersTo: '=B2' }, { name: 'SubtotalValue', refersTo: '=Cost+1' },
    { name: 'Gross', refersTo: '=SUM(SubtotalValue,1)' }, { name: 'PublicValue', refersTo: '=LET(Cost,1,Cost)' }] }
  const result = listSheetDefinedNames(book, book.id, (_, range) => { if (range?.startCol === 1) throw new Error('protected') })
  assert.deepEqual(result.map(entry => entry.name), ['PublicValue'])
})
