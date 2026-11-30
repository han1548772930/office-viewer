import assert from 'node:assert/strict'
import { test } from 'vitest'
import { normalizeWorkbook } from '../src/parser/workbookNormalizer.ts'
import { normalizeWorkbookNativeFormula } from '../src/parser/workbookNativeFormula.ts'
import { rewriteFormulaImportCell } from '../src/features/formula/formula-import-context.ts'
import { applyCellValue, cellFromApi } from '../src/api/model-utils.ts'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { planSheetCellInput } from '../src/features/sheet-workbench/sheet-cell-input-command.ts'

// Deferred source/type contracts; native ZIP and runtime UI verification are separate.
function sample(reference = 'B2', expression = '=SUM(A2:A2)') {
  return { row: 1, col: 1, formula: expression, value: 10, dataType: 'formula', cachedDataType: 'number',
    nativeFormula: { type: 'array', formula: expression, reference, attributes: { t: 'array', ref: reference, aca: '1' } } }
}
function decode(cell) {
  return normalizeWorkbook({ fileName: 'array.xlsx', format: 'xlsx', parserVersion: 'draft', payload: { data: {
    sheets: [{ name: 'Data', cells: [cell] }], tables: [] } } }).sheets[0].cells['1:1']
}

test('real single-cell CSE source keeps current text and native attributes through the workbook normalizer', () => {
  const source = sample(), cell = decode(source)
  assert.deepEqual(cell.metadata.nativeFormula, { type: 'array', formula: '=SUM(A2:A2)', attributes: { aca: '1' } })
  assert.equal(cell.formula, source.formula); assert.equal(cell.metadata.source.nativeFormula.reference, 'B2')
  cell.metadata.nativeFormula.attributes.aca = '0'; assert.equal(source.nativeFormula.attributes.aca, '1')
})

test('current Office edits become the formula source and an ordinary f does not resurrect an old CSE marker', () => {
  const edited = sample('B2', '=SUM(A3:A3)')
  assert.equal(decode(edited).metadata.nativeFormula.formula, '=SUM(A3:A3)')
  delete edited.nativeFormula
  assert.equal(decode(edited).metadata.nativeFormula, undefined)
})

test('multi-cell arrays retain their actual source without being converted into independent per-cell CSE anchors', () => {
  const cell = decode(sample('B2:C3'))
  assert.equal(cell.metadata.nativeFormula, undefined)
  assert.equal(cell.metadata.unresolvedNativeFormula.reference, 'B2:C3')
  assert.equal(cell.metadata.unresolvedNativeFormula.formula, cell.formula)
  rewriteFormulaImportCell(cell, '=SUM(A3:A3)')
  assert.equal(cell.metadata.unresolvedNativeFormula.formula, '=SUM(A3:A3)')
})

test('stale formula, wrong anchors, external references and malformed native attributes fail at the DTO boundary', () => {
  const source = sample()
  for (const invalid of [{ ...source.nativeFormula, formula: '=Old()' }, { ...source.nativeFormula, reference: 'C2', attributes: {} },
    { ...source.nativeFormula, reference: 'Other!B2', attributes: {} }, { ...source.nativeFormula, attributes: [] },
    { ...source.nativeFormula, attributes: { 'x:foreign': '1' } }, { ...source.nativeFormula, attributes: { ref: 'C2' } }]) {
    assert.throws(() => normalizeWorkbookNativeFormula(invalid, source))
  }
})

test('structural formula rewriting updates matching array proofs while ordinary value edits clear their type intent', () => {
  const cell = decode(sample())
  cell.metadata.tableCalculatedColumn = { tableId: 'orders', columnId: 'total', formulaIsArray: true, formula: cell.formula }
  rewriteFormulaImportCell(cell, '=SUM(A3:A3)')
  assert.equal(cell.metadata.nativeFormula.formula, cell.formula); assert.equal(cell.metadata.tableCalculatedColumn.formula, cell.formula)
  const stale = { ...cell, metadata: { nativeFormula: { type: 'array', formula: '=Old()' } } }
  rewriteFormulaImportCell(stale, '=SUM(A4:A4)'); assert.equal(stale.metadata.nativeFormula.formula, '=Old()')
  const edited = applyCellValue(cell, 1, 1, { f: '=SUM(A3:A3)', v: 10 })
  assert.equal(edited.metadata.nativeFormula, undefined); assert.equal(edited.metadata.tableCalculatedColumn, undefined)
  assert.equal(cellFromApi(1, 1, { f: '=SUM(A3:A3)', v: 10 }).metadata?.nativeFormula, undefined)
})

test('ordinary Canvas input cannot revive a previous CSE type when the user changes a formula and then types it back', () => {
  const book = createBlankWorkbook(), sheet = book.sheets[0], cell = decode(sample())
  book.id = 'cse-edit-boundary'
  book.calculationMode = 'manual'
  cell.metadata.tableCalculatedColumn = { tableId: 'orders', columnId: 'total', formulaIsArray: true, formula: cell.formula }
  sheet.cells['1:1'] = cell
  const before = structuredClone(book), defaults = { region: 'en-US', currentYear: 2026, userId: 'local-user' }
  const input = text => ({ unitId: book.id, sheetId: sheet.id, row: 1, column: 1, input: text })
  const changed = planSheetCellInput(book, input('=SUM(A3:A3)'), defaults)
  assert.equal(changed.result.accepted, true); assert.equal(changed.result.changed, true)
  assert.equal(changed.cell.formula, '=SUM(A3:A3)')
  const candidate = structuredClone(book)
  candidate.sheets[0].cells['1:1'] = changed.cell
  const restored = planSheetCellInput(candidate, input('=SUM(A2:A2)'), defaults)
  assert.equal(restored.result.accepted, true); assert.equal(restored.result.changed, true)
  assert.equal(restored.cell.formula, cell.formula)
  for (const result of [changed, restored]) for (const key of ['nativeFormula', 'tableCalculatedColumn', 'unresolvedNativeFormula']) {
    assert.equal(result.cell.metadata?.[key], undefined)
  }
  assert.deepEqual(book, before)
})
