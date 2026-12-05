import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { FormulaReadObserver } from '../src/features/formula/formula-read-observer.ts'
import { createFormulaRecalculationSession, evaluateFormula, evaluateFormulaArray, recalculateWorkbookFormulas } from '../src/features/formula/formula-engine.ts'
import { nativeFormulaValueOnly } from '../src/features/sheet-protection/sheet-native-capabilities.ts'

// Behavioral drafts for the unified validation phase; this file has not been run.
const error = code => ({ kind: 'error', code })
function sample(entries) {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  workbook.id = 'spill-dependencies'; sheet.id = 'data'; sheet.name = 'Data'; workbook.activeSheetId = sheet.id
  sheet.cells = {}
  for (const [row, col, formula] of entries) sheet.cells[`${row}:${col}`] = { ...createCell(row, col, null), formula, display: '' }
  return { workbook, sheet }
}

test('prospective array branches that finish as a scalar do not manufacture a cycle through a blank', () => {
  for (const entries of [
    [[0, 3, '=SUM(B1:B2)'], [0, 0, '=IF(D1=0,1,SEQUENCE(1,1))']],
    [[0, 0, '=IF(D1=0,1,SEQUENCE(1,1))'], [0, 3, '=SUM(B1:B2)']],
  ]) {
    const { workbook, sheet } = sample(entries), result = recalculateWorkbookFormulas(workbook)
    assert.equal(result.workbook.sheets[0].cells['0:0'].value, 1)
    assert.equal(result.workbook.sheets[0].cells['0:3'].value, 0)
    assert.equal(evaluateFormula('=SUM(B1:B2)', workbook, sheet.id), 0)
  }
})

test('a later real spill detects earlier blank reads on completed dependency paths in either author order', () => {
  for (const entries of [
    [[0, 3, '=SUM(B1:B2)'], [0, 0, '=IF(D1=0,SEQUENCE(1,2),1)']],
    [[0, 0, '=IF(D1=0,SEQUENCE(1,2),1)'], [0, 3, '=SUM(B1:B2)']],
  ]) {
    const { workbook, sheet } = sample(entries), calculated = recalculateWorkbookFormulas(workbook), result = calculated.workbook.sheets[0]
    assert.equal(result.cells['0:0'].value, 0)
    assert.equal(result.cells['0:3'].value, 0)
    assert.equal(result.cells['0:0'].metadata?.formulaSpill, undefined)
    assert.equal(result.cells['0:1']?.metadata?.formulaSpillOwner, undefined)
    assert.equal(evaluateFormulaArray(sheet.cells['0:0'].formula, workbook, sheet.id, { formulaCell: { row: 0, column: 0 } }), 0)
    assert.ok(calculated.diagnostics.some(item => item.code === 'FORMULA_CIRCULAR_CACHE_PRESERVED'))
  }
})

test('independent spills supply direct, sparse range and spill-operator reads before or after their anchors', () => {
  const { workbook, sheet } = sample([[0, 3, '=SUM(B1:B2)'], [0, 4, '=SUM(A1#)'], [0, 0, '=SEQUENCE(2,2)']])
  const result = recalculateWorkbookFormulas(workbook)
  assert.equal(result.workbook.sheets[0].cells['0:3'].value, 6)
  assert.equal(result.workbook.sheets[0].cells['0:4'].value, 10)
  assert.equal(evaluateFormula('=B2', workbook, sheet.id), 4)
  assert.ok(result.graph.dependents.get('data!0:0').has('data!0:3'))
})

test('blocked dynamic anchors retain their identity until the obstruction is removed', () => {
  const { workbook, sheet } = sample([[0, 0, '=SEQUENCE(1,2)'], [1, 0, '=A1']])
  sheet.cells['0:1'] = createCell(0, 1, 9)
  const blocked = recalculateWorkbookFormulas(workbook).workbook
  assert.equal(blocked.sheets[0].cells['0:0'].metadata.formulaSpillBlocked, '=SEQUENCE(1,2)')
  assert.equal(blocked.sheets[0].cells['0:0'].metadata.formulaSpill, undefined)
  const protectedView = nativeFormulaValueOnly(blocked.sheets[0].cells['0:0'])
  assert.equal(protectedView.formula, null)
  assert.equal(protectedView.metadata?.formulaSpillBlocked, undefined)
  assert.equal(protectedView.value, '#SPILL!')
  assert.equal(blocked.sheets[0].cells['1:0'].value, '#SPILL!')
  assert.equal(blocked.sheets[0].cells['1:0'].metadata.formulaSpillBlocked, undefined)

  delete blocked.sheets[0].cells['0:1']
  const unblocked = recalculateWorkbookFormulas(blocked).workbook.sheets[0].cells
  assert.equal(unblocked['0:0'].metadata.formulaSpillBlocked, undefined)
  assert.deepEqual(unblocked['0:0'].metadata.formulaSpill, { version: 1, rows: 1, columns: 2 })
  assert.equal(unblocked['0:1'].value, 2)
  assert.equal(unblocked['1:0'].value, 1)
})

test('recalculation and expression evaluation retain the same seed for a disabled IFERROR cycle', () => {
  const { workbook, sheet } = sample([[0, 0, '=IFERROR(C1,SEQUENCE(1,2))'], [0, 2, '=A1']])
  const calculated = recalculateWorkbookFormulas(workbook), result = calculated.workbook.sheets[0]
  assert.equal(result.cells['0:0'].value, 0)
  assert.equal(result.cells['0:2'].value, 0)
  assert.equal(result.cells['0:1']?.metadata?.formulaSpillOwner, undefined)
  assert.equal(evaluateFormula('=C1', workbook, sheet.id), 0)
  assert.ok(calculated.diagnostics.some(item => item.code === 'FORMULA_CIRCULAR_CACHE_PRESERVED'))
})

test('cumulative calculated-cell limits fail during evaluation before a second accepted array is retained', () => {
  const { workbook } = sample([[0, 0, '=SEQUENCE(2,2)'], [0, 4, '=SEQUENCE(2,2)']])
  const session = createFormulaRecalculationSession(workbook, undefined, { maxCalculatedCells: 6 })
  assert.equal(session.step(1), false)
  assert.throws(() => session.step(1), failure => failure.code === 'COMPUTE_MEMORY_LIMIT')
  assert.throws(() => session.finish(), failure => failure.code === 'COMPUTE_NOT_READY')
  assert.equal(workbook.sheets[0].cells['0:1'], undefined)
})

test('read observer retains completed direct dependencies without importing unrelated speculative reads', () => {
  const reads = new FormulaReadObserver(), footprint = { startRow: 0, endRow: 0, startCol: 0, endCol: 1 }
  reads.begin('parent'); reads.observe(['parent'], 'data', { startRow: 0, endRow: 0, startCol: 1, endCol: 1 })
  reads.begin('probe'); reads.observe(['parent', 'probe'], 'other', { startRow: 4, endRow: 4, startCol: 2, endCol: 2 })
  assert.equal(reads.intersects('parent', 'other', { startRow: 4, endRow: 4, startCol: 2, endCol: 2 }), false)
  reads.dependency('probe', 'parent')
  assert.deepEqual(new Set(reads.intersectionOwners('probe', 'data', footprint)), new Set(['parent', 'probe']))
  reads.discard('probe')
  assert.equal(reads.intersects('probe', 'data', footprint), false)
  assert.equal(reads.intersects('parent', 'data', footprint), true)
})
