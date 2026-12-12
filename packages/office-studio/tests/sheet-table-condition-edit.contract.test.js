import assert from 'node:assert/strict'
import { test } from 'vitest'
import { selectTableHeaderCondition, tableHeaderComparisons, tableHeaderConditionPath, changeTableConditionComparison, sheetTableConditionDraft, sheetTableConditionInfoFromDraft,
  tableConditionComparison, tableNumberInput } from '../src/features/sheet-tables/sheet-table-condition-draft.ts'

test('number draft retains unfinished input outside the finite comparison value', () => {
  for (const raw of ['-', '1e', '1e-', 'Infinity']) assert.deepEqual(tableNumberInput(raw), { invalid: true })
  assert.deepEqual(tableNumberInput(' '), { invalid: false })
  assert.deepEqual(tableNumberInput('1.20e+2'), { invalid: false, value: '120' })
  const old = { ...sheetTableConditionDraft(), type: 'number', compare: 'between', first: '10', second: '20' }
  const single = changeTableConditionComparison(old, 'lessThan')
  assert.equal(single.first, '0'); assert.equal(single.second, '')
  const pair = changeTableConditionComparison(single, 'notBetween')
  assert.throws(() => sheetTableConditionInfoFromDraft(pair))
  assert.equal(old.second, '20')
})

test('date group choices round-trip concrete month or quarter and initialize local calendar ranges', () => {
  const saved = sheetTableConditionDraft({ conditionType: 'date', compareType: 'm12' })
  assert.equal(tableConditionComparison(saved.compare), 'month')
  const quarter = changeTableConditionComparison(saved, 'quarter')
  assert.deepEqual(sheetTableConditionInfoFromDraft(quarter), { conditionType: 'date', compareType: 'q1' })
  assert.equal(tableConditionComparison('q3'), 'quarter')
  assert.equal(changeTableConditionComparison(quarter, 'month').compare, 'm1')
  const range = changeTableConditionComparison(quarter, 'between', new Date(2028, 1, 29, 23, 45))
  assert.deepEqual([range.first, range.second], ['2028-02-29', '2028-02-29'])
  assert.equal(saved.compare, 'm12')
})


test('header comparison paths keep the fixed menu separate from advanced and imported conditions', () => {
  assert.deepEqual(Object.keys(tableHeaderComparisons), ['string', 'number', 'date'])
  for (const [type, items] of Object.entries(tableHeaderComparisons)) {
    for (const item of items) assert.deepEqual(tableHeaderConditionPath(selectTableHeaderCondition([type, item])), [type, item])
  }
  for (const path of [null, [], ['date'], ['number', 'month'], ['date', 'm1'], ['logic', 'and'], ['number', 'topN'], ['string', 'equal', 'x']]) {
    assert.equal(selectTableHeaderCondition(path), undefined)
  }
  assert.equal(tableHeaderConditionPath(sheetTableConditionDraft({ conditionType: 'number', compareType: 'topN', expectedValue: 3 })), undefined)
  assert.deepEqual(tableHeaderConditionPath(sheetTableConditionDraft({ conditionType: 'date', compareType: 'm12' })), ['date', 'month'])
})

test('header condition initializes one complete local interval without borrowing a prior operand', () => {
  const interval = selectTableHeaderCondition(['date', 'notBetween'], new Date(2028, 1, 29, 23, 45))
  assert.deepEqual(sheetTableConditionInfoFromDraft(interval), { conditionType: 'date', compareType: 'notBetween', expectedValue: ['2028-02-29', '2028-02-29'] })
  const numeric = selectTableHeaderCondition(['number', 'equal'])
  assert.equal(numeric.first, '0')
  assert.equal(numeric.second, '')
  assert.equal(selectTableHeaderCondition(['date', 'quarter']).compare, 'q1')
})
