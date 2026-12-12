import assert from 'node:assert/strict'
import { test } from 'vitest'
import { conditionalOperand } from '../src/features/sheet-workbench/sheet-conditional-operand.ts'

const cell = { startRow: 3, endRow: 3, startColumn: 2, endColumn: 2, rangeType: 0 }

test('conditional edits keep the expression around a selected token and retain mixed absolute markers', () => {
  const slot = conditionalOperand('=$A1+B$2', 1, 4)
  assert.equal(slot.guides.length, 2)
  assert.equal(slot.replacing, slot.guides[0].source)
  assert.deepEqual(slot.replace(cell), { value: '=$C4+B$2', caret: 4 })
  assert.deepEqual(conditionalOperand('A1+B$2', 5, 5).replace(cell), { value: 'A1+C$4', caret: 6 })
  assert.deepEqual(conditionalOperand('=SUM()', 5, 5).replace({ ...cell, endColumn: 4 }), { value: '=SUM(C4:E4)', caret: 10 })
})

test('whole rows and columns can fill an empty operand without replacing a scalar or quoted text', () => {
  assert.deepEqual(conditionalOperand('', 0, 0).replace({ ...cell, rangeType: 1, endRow: 4 }), { value: '=4:5', caret: 4 })
  assert.deepEqual(conditionalOperand('=', 1, 1).replace({ ...cell, rangeType: 2, endColumn: 4 }), { value: '=C:E', caret: 4 })
  for (const [text, index] of [['="A1"', 3], ['10', 2], ['=Other!A1', 8], ['=Table1[Amount]', 9], ['={1,2}', 4]]) {
    assert.equal(conditionalOperand(text, index, index), undefined)
  }
  assert.equal(conditionalOperand('=A1+1', 1, 5), undefined)
})
