import assert from 'node:assert/strict'
import { test } from 'vitest'
import { sheetNameDestinations } from '../src/features/sheet-workbench/sheet-name-destinations.ts'
import { parseSheetHyperlinkTarget } from '../src/features/sheet-workbench/sheet-hyperlink.ts'

function book(...definedNames) {
  const sheets = ['Local', "O'Neil Data"].map((name, index) => ({ id: `sheet-${index}`, name, rowCount: 30, columnCount: 20 }))
  return { activeSheetId: sheets[0].id, sheets, metadata: { definedNames } }
}
const shared = { name: 'Budget', id: 'book-id', formulaOrRefString: "='O''Neil Data'!$C$4:$B$2" }
const local = { name: 'Budget', id: 'local-id', localSheetId: 0, refersTo: '$E$7' }

test('typed names resolve in sheet scope while selected IDs and links retain workbook scope', () => {
  const model = book(shared, local, { name: 'LinkAlias', localSheetId: 'sheet-0', refersTo: '=Budget' })
  const catalog = sheetNameDestinations(model)
  assert.equal(catalog.typed(' budget ').sheetId, 'sheet-0')
  assert.equal(catalog.typed('LinkAlias').range.startRow, 6)
  assert.equal(catalog.list().length, 3)
  const range = { startRow: 1, endRow: 3, startCol: 1, endCol: 2 }
  assert.deepEqual(catalog.hyperlink('book-id').range, range)
  assert.deepEqual(parseSheetHyperlinkTarget('#rangeid=book-id', model).range, range)
  assert.equal(sheetNameDestinations(model, 'sheet-1').typed('Budget').sheetId, 'sheet-1')
  const oldKey = catalog.list()[1].key
  model.metadata.definedNames[1] = { ...local, refersTo: 'A2' }
  assert.notEqual(sheetNameDestinations(model).typed('Budget').key, oldKey)
})

test('unavailable local names never fall through to an unrelated global target', () => {
  for (const record of [{ ...local, hidden: true }, { ...local, refersTo: '=Budget' },
    { ...local, refersTo: 'A31' }, { ...local, refersTo: 'SUM(A1:B2)' }, { ...local, refersTo: 'Missing!Budget' }]) {
    const catalog = sheetNameDestinations(book(shared, record))
    assert.equal(catalog.typed('Budget'), undefined)
    assert.deepEqual(catalog.list().map(item => item.sheetId), ['sheet-1'])
  }
  const catalog = sheetNameDestinations(book(shared, local, { name: 'Alias', refersTo: '=Budget' }), 'sheet-0',
    (id, range) => id !== 'sheet-0' || !range)
  assert.equal(catalog.typed('Budget'), undefined)
  assert.equal(catalog.typed('Alias'), undefined)
  assert.equal(catalog.list().length, 1)
})

test('cycles, missing scopes, ambiguous identities and duplicate IDs fail closed', () => {
  const catalog = sheetNameDestinations(book({ name: 'Alpha', refersTo: 'Beta' }, { name: 'Beta', refersTo: 'Alpha' },
    { name: 'Orphan', localSheetId: 5, refersTo: 'Local!B2' }, local, { ...local, id: 'local-2' },
    shared, { name: 'Other', id: 'book-id', refersTo: 'F1' }))
  assert.deepEqual(catalog.list(), [])
  assert.equal(catalog.hyperlink('book-id'), undefined)
})


test('qualified unions navigate all areas in order or reject the entire selection', () => {
  const model = book({ name: 'AllCosts', refersTo: "='O,Neil'!$B$2,'O,Neil'!$C$4:$D$6" },
    { name: 'Mixed', refersTo: "Local!A1,'O,Neil'!B1" }, { name: 'Expression', refersTo: '=SUM(A1,B1)' })
  model.sheets[1].name = 'O,Neil'
  const catalog = sheetNameDestinations(model)
  assert.deepEqual(catalog.typed('AllCosts').ranges, [
    { startRow: 1, endRow: 1, startCol: 1, endCol: 1 }, { startRow: 3, endRow: 5, startCol: 2, endCol: 3 },
  ])
  assert.equal(catalog.hyperlink('AllCosts'), undefined)
  assert.equal(catalog.typed('Mixed').sheetId, 'sheet-0')
  assert.deepEqual(catalog.typed('Mixed').ranges, [{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }])
  assert.equal(catalog.hyperlink('Mixed'), undefined)
  assert.equal(catalog.typed('Expression'), undefined)
  assert.equal(sheetNameDestinations(model, 'sheet-0', (_, area) => area?.startCol !== 2).typed('AllCosts'), undefined)
})

test('cross-sheet names select all areas on their first sheet and verify even unselected destinations', () => {
  const model = book({ name: 'Regions', refersTo: "='O,Neil''s'!$B2,Local!C3,'O,Neil''s'!D$4" },
    { name: 'Alias', refersTo: '=Regions' }, { name: 'Bad', refersTo: "Local!A1,'O,Neil''s'!A35" })
  model.sheets[1].name = "O,Neil's"
  const catalog = sheetNameDestinations(model)
  const target = catalog.typed('Regions')
  assert.equal(target.sheetId, 'sheet-1')
  assert.deepEqual(target.ranges, [
    { startRow: 1, endRow: 1, startCol: 1, endCol: 1 }, { startRow: 3, endRow: 3, startCol: 3, endCol: 3 },
  ])
  assert.deepEqual(catalog.byIdentity(target.key), target)
  assert.deepEqual(catalog.typed('Alias').ranges, target.ranges)
  assert.equal(catalog.typed('Bad'), undefined)
  const denied = sheetNameDestinations(model, 'sheet-0', (_, range) => range?.startCol !== 2)
  assert.equal(denied.byIdentity(target.key), undefined)
  assert.equal(denied.typed('Alias'), undefined)
})
