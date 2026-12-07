import assert from 'node:assert/strict'
import { test } from 'vitest'
import { normalizeWorkbook } from '../src/parser/workbookNormalizer.ts'
import { normalizeWorkbookNativeFormula } from '../src/parser/workbookNativeFormula.ts'
import { rewriteFormulaImportCell } from '../src/features/formula/formula-import-context.ts'
import { applyCellValue, cellFromApi } from '../src/api/model-utils.ts'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { recalculateWorkbookFormulas } from '../src/features/formula/formula-engine.ts'
import { planSheetCellInputTransaction } from '../src/features/sheet-workbench/sheet-cell-input-transaction.ts'
import { assertFormulaSpillContentEdit } from '../src/features/sheet-workbench/sheet-formula-spill-protection.ts'
import { applySheetClipboardPastePlan, captureSheetClipboard, createSheetClipboardPastePlan } from '../src/features/sheet-workbench/sheet-clipboard.ts'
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

test('plain native CSE has one anchored rectangle; a metadata-bearing array is not guessed to be fixed', () => {
  const source = sample('B2:C3'), cell = decode(source)
  assert.deepEqual(cell.metadata.nativeFormula.fixed, { rows: 2, columns: 2 })
  assert.equal(cell.metadata.source.nativeFormula.reference, 'B2:C3')
  assert.equal(cell.metadata.unresolvedNativeFormula, undefined)
  rewriteFormulaImportCell(cell, '=SUM(A3:A3)')
  assert.equal(cell.metadata.nativeFormula.formula, '=SUM(A3:A3)')
  const uncertain = decode({ ...source, nativeFormula: { ...source.nativeFormula, cellMetadataIndex: 1 } })
  assert.equal(uncertain.metadata.nativeFormula, undefined)
  assert.equal(uncertain.metadata.unresolvedNativeFormula.reference, 'B2:C3')
})

const fixedRange = { startRow: 1, endRow: 2, startCol: 1, endCol: 2 }
const defaults = { region: 'en-US', currentYear: 2026, userId: 'local-user' }

function fixedWorkbook() {
  const book = createBlankWorkbook(), sheet = book.sheets[0]
  book.id = 'fixed-cse'
  sheet.cells['0:0'] = { ...createCell(0, 0, null), formula: '=C2+1', dataType: 'formula' }
  sheet.cells['0:4'] = { ...createCell(0, 4, null), formula: '=IFERROR(B2#,99)', dataType: 'formula' }
  sheet.cells['1:1'] = decode(sample('B2:C3', '=SEQUENCE(1,2,10,5)'))
  sheet.cells['1:2'] = createCell(1, 2, -5)
  return book
}

test('fixed children resolve through their anchor before that anchor is visited and never expose a spill operator', () => {
  const workbook = fixedWorkbook(), sheet = recalculateWorkbookFormulas(workbook).workbook.sheets[0]
  assert.deepEqual(['1:1', '1:2', '2:1', '2:2', '0:0', '0:4'].map(key => sheet.cells[key].value), [10, 15, '#N/A', '#N/A', 16, 99])
  assert.equal(sheet.cells['1:1'].metadata.formulaSpill, undefined)
  assert.equal(sheet.cells['1:2'].formula, null)
  assert.equal(sheet.cells['2:2'].metadata.formulaSpillOwner.row, 1)
  assert.throws(() => assertFormulaSpillContentEdit(workbook.sheets[0], [{ startRow: 2, endRow: 2, startCol: 2, endCol: 2 }]), /固定数组|无法修改数组公式的一部分/)
  assert.doesNotThrow(() => assertFormulaSpillContentEdit(sheet, [{ ...fixedRange, endRow: 1 }, { ...fixedRange, startRow: 2 }]))
})

test('shared input transaction replaces a fixed array as one candidate and never writes a partial rectangle', () => {
  const workbook = fixedWorkbook(), before = structuredClone(workbook), sheet = workbook.sheets[0]
  const transaction = arrayRange => planSheetCellInputTransaction(workbook,
    { unitId: workbook.id, sheetId: sheet.id, row: 1, column: 1, input: '=SEQUENCE(2,2)', arrayRange }, defaults)
  assert.throws(() => transaction({ ...fixedRange, endRow: 1 }), /固定数组|无法修改数组公式的一部分/)
  const plan = transaction(fixedRange)
  assert.equal(plan.result.accepted, true)
  assert.deepEqual(workbook, before)
  assert.ok(plan.affected[sheet.id].some(range => Object.keys(fixedRange).every(key => range[key] === fixedRange[key])))
  const calculated = recalculateWorkbookFormulas(plan.workbook).workbook.sheets[0]
  assert.equal(calculated.cells['2:2'].value, 4)
  assert.equal(calculated.cells['1:1'].metadata.nativeFormula.formula, '=SEQUENCE(2,2)')
})

test('whole-range formula paste preserves one fixed anchor and a partial copy only carries values', () => {
  const workbook = recalculateWorkbookFormulas(fixedWorkbook()).workbook, sheet = workbook.sheets[0]
  const location = range => ({ unitId: workbook.id, sheetId: sheet.id, range })
  const whole = captureSheetClipboard(workbook, location(fixedRange))
  const partial = captureSheetClipboard(workbook, location({ ...fixedRange, endRow: 1, endCol: 1 }))
  assert.equal(partial.cells['0:0'].formula, null)
  assert.equal(partial.cells['0:0'].value, 10)
  const result = createSheetClipboardPastePlan(workbook, location({ startRow: 5, endRow: 5, startCol: 3, endCol: 3 }), whole, 'formulas', defaults)
  applySheetClipboardPastePlan(workbook, result)
  assert.deepEqual(workbook.sheets[0].cells['5:3'].metadata.nativeFormula.fixed, { rows: 2, columns: 2 })
  assert.equal(recalculateWorkbookFormulas(workbook).workbook.sheets[0].cells['5:4'].value, 15)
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

test('confirmed dynamic arrays bind child caches, then recalculate to their actual size and expose spill references', () => {
  const raw = sample('B2:C3', '=_xlfn.SEQUENCE(1,2,10,5)')
  raw.nativeFormula = { ...raw.nativeFormula, cellMetadataIndex: 2, dynamicArray: { collapsed: true } }
  const workbook = normalizeWorkbook({ fileName: 'dynamic.xlsx', format: 'xlsx', parserVersion: 'test', payload: { data: { sheets: [{ name: 'Sheet1', cells: [
    raw, { row: 1, col: 2, value: 7, dataType: 'number' }, { row: 2, col: 2, value: 8, dataType: 'number' },
    { row: 0, col: 0, formula: '=SUM(B2#)', dataType: 'formula' },
  ] }] } } })
  const initial = workbook.sheets[0].cells
  assert.deepEqual(initial['1:1'].metadata.nativeFormula.dynamic, { collapsed: true })
  assert.equal(initial['1:1'].metadata.nativeFormula.fixed, undefined)
  assert.equal(initial['2:2'].metadata.formulaSpillOwner.row, 1)
  const next = recalculateWorkbookFormulas(workbook).workbook.sheets[0].cells
  assert.equal(next['0:0'].value, 25)
  assert.equal(next['1:2'].value, 15)
  assert.equal(next['2:2'].value, null)
  assert.deepEqual(next['1:1'].metadata.formulaSpill, { version: 1, rows: 1, columns: 2 })
})


test('an error in the first value of a dynamic array does not clear its other cells or the spill reference', () => {
  const book = createBlankWorkbook(), sheet = book.sheets[0]
  sheet.cells['1:1'] = { ...createCell(1, 1, null), formula: '=HSTACK(NA(),42)', dataType: 'formula' }
  sheet.cells['0:0'] = { ...createCell(0, 0, null), formula: '=INDEX(B2#,1,2)', dataType: 'formula' }
  const styles = recalculateWorkbookFormulas(book).workbook.sheets[0].cells
  assert.equal(styles['1:1'].value, '#N/A')
  assert.equal(styles['1:1'].cachedDataType, 'error')
  assert.equal(styles['1:2'].value, 42)
  assert.equal(styles['0:0'].value, 42)
})

test('an unimplemented native dynamic formula retains its typed children even with an error anchor', () => {
  const raw = sample('B2:C2', '=_xlfn.FutureArrayThatIsNotSupported()')
  raw.value = '#N/A'; raw.cachedDataType = 'error'
  raw.nativeFormula = { ...raw.nativeFormula, cellMetadataIndex: 1, dynamicArray: { collapsed: false } }
  const model = normalizeWorkbook({ fileName: 'cached-dynamic.xlsx', format: 'xlsx', parserVersion: 'test', payload: { data: { sheets: [{ name: 'Sheet1', cells: [
    raw, { row: 1, col: 2, value: 88, dataType: 'number' }, { row: 0, col: 0, formula: '=INDEX(B2#,1,2)', dataType: 'formula' },
  ] }] } } })
  const outcome = recalculateWorkbookFormulas(model), cells = outcome.workbook.sheets[0].cells
  assert.equal(cells['1:1'].value, '#N/A'); assert.equal(cells['1:2'].value, 88)
  assert.equal(cells['0:0'].value, 88)
  assert.ok(outcome.diagnostics.some(item => item.code === 'FORMULA_UNSUPPORTED_CACHE_PRESERVED'))
})
