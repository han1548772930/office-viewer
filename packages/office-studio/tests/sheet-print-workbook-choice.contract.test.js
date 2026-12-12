import assert from 'node:assert/strict'
import { test } from 'vitest'
import { canRepeatPrintFreeze, choosePrintWorkbookTargets, printWorkbookChoices } from '../src/features/sheet-print/sheet-print-workbook-choice.ts'

const sheets = [{ id: 'c', name: 'First' }, { id: 'b', name: 'Hidden', visible: false }, { id: 'a', name: 'Last' }]
const range = row => ({ id: 'a', range: { startRow: row, startCol: 0, endRow: row, endCol: 1 } })

test('visible sheet choices follow workbook order and retain each explicit target of a checked sheet', () => {
  const original = [range(3), 'b', 'c', range(0)]
  const state = printWorkbookChoices(sheets, original)
  assert.deepEqual(state.selected, ['c', 'a']); assert.equal(state.excluded, true)
  assert.deepEqual(choosePrintWorkbookTargets(sheets, original, ['a']), [range(3), range(0)])
  assert.deepEqual(choosePrintWorkbookTargets(sheets, original, ['a', 'c']), ['c', range(3), range(0)])
  assert.deepEqual(original, [range(3), 'b', 'c', range(0)])
})

test('empty selection restores all visible sheets and does not expand existing range targets', () => {
  assert.equal(printWorkbookChoices(sheets, []).label, '所有工作表')
  assert.deepEqual(choosePrintWorkbookTargets(sheets, [range(5)], []), ['c', range(5)])
  assert.equal(printWorkbookChoices(sheets, [range(5), range(3)]).label, '1 张工作表')
  assert.equal(printWorkbookChoices(sheets, ['b']).excluded, true)
})

test('axis availability follows the active sheet freeze except when the entire workbook is selected', () => {
  const active = { ...sheets[0], freeze: { rows: 2, columns: 0 } }
  for (const area of ['CurrentSheet', 'CurrentSelection', 'AllSelection']) {
    assert.equal(canRepeatPrintFreeze(area, active, 'rows'), true)
    assert.equal(canRepeatPrintFreeze(area, active, 'columns'), false)
  }
  assert.equal(canRepeatPrintFreeze('Workbook', active, 'columns'), true)
})
