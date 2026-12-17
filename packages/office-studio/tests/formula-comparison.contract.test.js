import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { evaluateFormula, evaluateFormulaArray } from '../src/features/formula/formula-engine.ts'
import { compareFormulaNumbers } from '../src/features/formula/formula-number-comparison.ts'

test('formula comparison preserves 15-digit boundaries and exact integer differences', () => {
  for (const [a, b, order] of [
    [1, 1 + Number.EPSILON, 0],
    [1, 1 + 1e-12, -1],
    [45000, 45000.000000001, -1],
    [45000.00000000499, 45000.000000005006, 0],
    [1.9405939900978316e-10, 1.940593990097835e-10, -1],
    [999999999999998, 999999999999999, -1],
    [1e16 + 2, 1e16, 0],
    [Number.MIN_VALUE, Number.MIN_VALUE * 2, -1],
  ]) {
    assert.equal(compareFormulaNumbers(a, b), order)
    assert.equal(compareFormulaNumbers(b, a), order === 0 ? 0 : -order)
    assert.equal(compareFormulaNumbers(-a, -b), order === 0 ? 0 : -order)
  }
})

test('scalar, array and criteria comparisons agree for decimal inputs and date-formatted cells', () => {
  const book = createBlankWorkbook(), sheet = book.sheets[0]
  const values = [45000.00000000499, 45000.000000005006, 45000.000000001]
  sheet.cells = Object.fromEntries(values.map((value, row) => [`${row}:0`, createCell(row, 0, value)]))
  sheet.cells['0:0'].style.numberFormat = 'yyyy-mm-dd'
  const scalar = expression => evaluateFormula(expression, book, sheet.id)
  assert.equal(scalar('=0.1+0.2=0.3'), true)
  assert.equal(scalar('=A1=A2'), true)
  assert.equal(scalar('=A3<A1'), true)
  assert.equal(scalar('=COUNTIF(A1:A3,A1)'), 2)
  assert.equal(scalar('=SUMPRODUCT(--(A1:A3=A1))'), 2)
  assert.deepEqual(evaluateFormulaArray('=TRANSPOSE(A1:A3=A1)', book, sheet.id).values, [true, true, false])
  assert.deepEqual(Object.values(sheet.cells).map(cell => cell.value), values)
})

test('comparison masks distinguish blanks, numeric zero, explicit text, boolean and error cells', () => {
  const book = createBlankWorkbook(), sheet = book.sheets[0]
  sheet.cells = {
    '0:0': createCell(0, 0, 0),
    '2:0': createCell(2, 0, ''),
    '3:0': createCell(3, 0, false),
    '4:0': { ...createCell(4, 0, '0'), dataType: 'force_string' },
    '5:0': { ...createCell(5, 0, '#N/A'), dataType: 'error' },
    '6:0': { ...createCell(6, 0, '#N/A'), dataType: 'force_string' },
  }
  const mask = expression => evaluateFormulaArray(expression, book, sheet.id).values
  assert.deepEqual(mask('=A1:A5=0'), [true, true, false, false, false])
  assert.deepEqual(mask('=A1:A5="0"'), [false, false, false, false, true])
  assert.deepEqual(mask('=A6:A7="#N/A"'), [{ kind: 'error', code: '#N/A' }, true])
  assert.equal(evaluateFormula('=COMPARE("#DIV/0!","other")', book, sheet.id), false)
  assert.equal(evaluateFormula('=COMPARE(A7,"#N/A")', book, sheet.id), true)
  assert.deepEqual(evaluateFormula('=COMPARE(A6,"#N/A")', book, sheet.id), { kind: 'error', code: '#N/A' })
})
