import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { EXTERNAL_LINK_PATH_TYPE } from '../src/domain/sheet-external-links.ts'
import { mapExternalFormulaSlots } from '../src/features/formula/formula-external-slots.ts'
import { evaluateFormula } from '../src/features/formula/formula-engine.ts'
import { applyExternalWorkbookLinkChange } from '../src/features/sheet-workbench/sheet-external-link-service.ts'
import { captureSheetClipboard } from '../src/features/sheet-workbench/sheet-clipboard-data.ts'
import { createSheetClipboardPastePlan, applySheetClipboardPastePlan } from '../src/features/sheet-workbench/sheet-clipboard.ts'
import { parsePortableSheetClipboard, serializePortableSheetClipboard } from '../src/features/sheet-workbench/sheet-clipboard-portable.ts'

function book(id, ...values) {
  const workbook = { ...createBlankWorkbook(), id }
  workbook.externalLinks = { links: values.map(value => ({ relationshipId: 'rIdFile',
    relationships: [{ id: 'rIdFile', kind: EXTERNAL_LINK_PATH_TYPE, target: `../private/book-${value}.xlsx` }],
    sheetNames: ['Source'], definedNames: [], sheets: [{ sheetId: 0, cells: [{ row: 0, col: 0, kind: 'n', value: String(value) }] }] })) }
  return workbook
}
const location = book => ({ unitId: book.id, sheetId: book.sheets[0].id,
  range: { startRow: 0, endRow: 0, startCol: 0, endCol: 0 } })
const cell = (col, formula, value) => ({ ...createCell(0, col, value), formula, dataType: 'formula', cachedDataType: 'number' })

test('split static INDIRECT operands retain literal boundaries, escaped strings and non-address text', () => {
  const authored = `=_xlfn.INDIRECT( ("'[" & "1]") & "Source'!R1C1" , FALSE )+LEN("[1]Source!")`
  assert.equal(mapExternalFormulaSlots(authored, () => 12), authored.replace('"1]"', '"12]"'))
  const escaped = `=INDIRECT("'[12]O''Brien"&"'!A1")`
  assert.equal(mapExternalFormulaSlots(escaped, () => 1), escaped.replace('[12]', '[1]'))
  for (const untouched of ['=INDIRECT("[1]Source"&A1)', '=INDIRECT("["&A1&"]Source!A1")',
    '=Other!INDIRECT("[1]Source!A1")', '=MY_INDIRECT("[1]Source!A1")', '=LEN("INDIRECT(""[1]Source!A1"")")',
    `=SUM(Table1[Label'] INDIRECT("[1]Source!A1")])`]) {
    assert.equal(mapExternalFormulaSlots(untouched, () => assert.fail(untouched)), untouched)
  }
})

test('cross-book paste transports only the owned static slot and a portable copy cannot adopt a matching slot', () => {
  const source = book('src', 11), target = book('dst', 99)
  const formula = `=INDIRECT(("'[" & "1]") & "Source'!R1C1", FALSE)`
  source.sheets[0].cells['0:0'] = cell(0, formula, 11)
  const snapshot = captureSheetClipboard(source, location(source), { id: 'split-indirect' })
  assert.deepEqual(snapshot.externalFormulaLinks.map(item => item.slot), [1])
  assert.doesNotMatch(serializePortableSheetClipboard(snapshot), /private|book-11|externalFormulaLinks/)
  const detached = parsePortableSheetClipboard(JSON.stringify(snapshot), snapshot.id)
  const missing = createSheetClipboardPastePlan(target, location(target), detached, 'formulas', { userId: 'local-user' })
  assert.equal(missing.workbookResources, undefined)
  const lost = missing.sheetChanges[0].cells['0:0'].formula
  assert.doesNotMatch(lost, /Source|R1C1/)
  assert.deepEqual(evaluateFormula(lost, target, target.sheets[0].id), { kind: 'error', code: '#REF!' })
  const plan = createSheetClipboardPastePlan(target, location(target), snapshot, 'formulas', { userId: 'local-user' })
  assert.equal(target.externalLinks.links.length, 1)
  applySheetClipboardPastePlan(target, plan)
  const pasted = target.sheets[0].cells['0:0'].formula
  assert.equal(pasted, formula.replace('"1]"', '"2]"'))
  assert.equal(target.externalLinks.links.length, 2)
  assert.equal(evaluateFormula(pasted, target, target.sheets[0].id), 11)
  assert.equal(source.sheets[0].cells['0:0'].formula, formula)
})

test('breaking one slot freezes its folded INDIRECT and remaps the surviving slot once', () => {
  const workbook = book('live', 11, 22), sheet = workbook.sheets[0]
  const reference = n => `=INDIRECT("'["&"${n}]Source'!"&"R1C1",0)`
  sheet.cells['0:0'] = cell(0, reference(1), 11)
  sheet.cells['0:1'] = cell(1, reference(2), 22)
  applyExternalWorkbookLinkChange(workbook, { kind: 'break', slots: [1] }, 'local-user')
  assert.equal(sheet.cells['0:0'].formula, null)
  assert.equal(sheet.cells['0:0'].value, 11)
  assert.equal(sheet.cells['0:1'].formula, reference(1))
  assert.equal(evaluateFormula(reference(1), workbook, sheet.id), 22)
})


test('dynamic address suffixes keep their source prefix and expressions across slot remaps', () => {
  for (const formula of ['=INDIRECT("[1]Source!"&A1)', '=INDIRECT("[1]Source!"&ADDRESS(1,1))',
    `=INDIRECT(("'["&"1]Source'!")&("A"&ROW()))`, '=INDIRECT("[1]Source!R"&ROW()&"C1",0)']) {
    const seen = []
    const changed = mapExternalFormulaSlots(formula, slot => { seen.push(slot); return 12 })
    assert.deepEqual(seen, [1]); assert.match(changed, /12\]Source/)
    assert.equal(changed.slice(changed.lastIndexOf('&')), formula.slice(formula.lastIndexOf('&')))
    assert.doesNotMatch(mapExternalFormulaSlots(formula, () => null), /Source/)
  }
})

test('dynamic suffix copy transports the catalog once and portable paste does not bind the local slot', () => {
  const source = book('src', 11), target = book('dst', 99)
  const formula = `=LET(addr,"A1",INDIRECT("'[1]Source'!"&addr))`
  source.sheets[0].cells['0:0'] = cell(0, formula, 11)
  const snapshot = captureSheetClipboard(source, location(source), { id: 'dynamic-indirect' })
  assert.deepEqual(snapshot.externalFormulaLinks.map(item => item.slot), [1])
  const detached = parsePortableSheetClipboard(serializePortableSheetClipboard(snapshot), snapshot.id)
  const plan = data => createSheetClipboardPastePlan(target, location(target), data, 'formulas', { userId: 'local-user' })
  const lost = plan(detached).sheetChanges[0].cells['0:0'].formula
  assert.deepEqual(evaluateFormula(lost, target, target.sheets[0].id), { kind: 'error', code: '#REF!' })
  applySheetClipboardPastePlan(target, plan(snapshot))
  const rebound = target.sheets[0].cells['0:0'].formula
  assert.equal(rebound, formula.replace('[1]', '[2]'))
  assert.equal(evaluateFormula(rebound, target, target.sheets[0].id), 11)
  applyExternalWorkbookLinkChange(target, { kind: 'break', slots: [1] }, 'local-user')
  assert.equal(target.sheets[0].cells['0:0'].formula, formula)
})

test('numeric slot pieces include zeros and parenthesized constants without changing display strings', () => {
  for (const formula of ['=INDIRECT("[1"&0&"]Source!A1")', '=INDIRECT("["&((10))&"]Source!A1")',
    '=LET(digit,0,INDIRECT("[1"&digit&"]Source!A1"))']) {
    const seen = []
    const mapped = mapExternalFormulaSlots(formula, slot => { seen.push(slot); return 2 })
    assert.deepEqual(seen, [10])
    assert.match(mapped, /'\[2\]Source'!A1/)
    const target = book('numeric-slots', 33, 77)
    assert.equal(evaluateFormula(mapped, target, target.sheets[0].id), 77)
    assert.match(mapExternalFormulaSlots(formula, () => null), /#REF!/)
    assert.equal(mapExternalFormulaSlots(formula, () => undefined), formula)
  }
})

test('LET operands resolve only within their own lexical scope and preserve unrelated display text', () => {
  const source = book('src', 11), target = book('dst', 99)
  for (const formula of [
    '=LET(slot,1,INDIRECT("["&slot&"]Source!A1"))',
    '=LET(prefix,"[1]",tail,"Source!",INDIRECT(prefix&tail&"A1"))',
    '=LET(prefix,"[1]Source!",INDIRECT(prefix&ADDRESS(1,1)))',
    '=LET(addr,"[1]Source!A1",LET(addr,addr,INDIRECT(addr)))',
    '=LET(addr,"[1]Source!A1",IF(LEN(addr)>0,INDIRECT(addr),0))',
  ]) {
    source.sheets[0].cells['0:0'] = cell(0, formula, 11)
    const snapshot = captureSheetClipboard(source, location(source), { id: 'local-link' })
    assert.deepEqual(snapshot.externalFormulaLinks.map(item => item.slot), [1])
    const plan = createSheetClipboardPastePlan(target, location(target), snapshot, 'formulas', { userId: 'local-user' })
    applySheetClipboardPastePlan(target, plan)
    const rebound = target.sheets[0].cells['0:0'].formula
    assert.equal(evaluateFormula(rebound, target, target.sheets[0].id), 11, rebound)
    assert.equal(rebound.slice(0, rebound.indexOf('INDIRECT')), formula.slice(0, formula.indexOf('INDIRECT')))
    assert.equal(target.externalLinks.links.length, 2)
  }
  for (const formula of ['=LET(addr,"[1]Source!A1",LET(addr,"A1",INDIRECT(addr)))',
    '=LET(addr,"[1]Source!A1",LAMBDA(addr,INDIRECT(addr)))', '=LET(addr,"[1]Source",INDIRECT(addr&B1))']) {
    assert.equal(mapExternalFormulaSlots(formula, () => assert.fail(formula)), formula)
  }
})
