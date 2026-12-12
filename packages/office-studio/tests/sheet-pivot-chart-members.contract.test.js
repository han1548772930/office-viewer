import assert from 'node:assert/strict'
import { test } from 'vitest'
import { pivotChartMemberList, togglePivotChartMembers } from '../src/features/sheet-workbench/sheet-pivot-chart-members.ts'

const items = ['North', '', 'South', '（空白）']
test('member selection distinguishes empty keys from the same literal label', () => {
  const view = pivotChartMemberList(items, ['North', ''], '空白')
  assert.equal(view.partial, true)
  assert.equal(view.all, false)
  assert.deepEqual(view.visible, ['', '（空白）'])
  assert.deepEqual(togglePivotChartMembers(items, ['North', ''], view.visible, true), ['North', '', '（空白）'])
  assert.deepEqual(togglePivotChartMembers(items, items, [''], false), ['North', 'South', '（空白）'])
})
test('select all operates on search results and preserves hidden keys in source order', () => {
  const view = pivotChartMemberList(items, items, ' sou ')
  assert.equal(view.all, true)
  assert.deepEqual(view.visible, ['South'])
  assert.deepEqual(togglePivotChartMembers(items, items, view.visible, false), ['North', '', '（空白）'])
  assert.deepEqual(togglePivotChartMembers(items, ['South'], ['North'], true), ['North', 'South'])
  assert.equal(pivotChartMemberList(items, [], '').partial, false)
  assert.equal(pivotChartMemberList(items, items, 'unknown').all, false)
  assert.deepEqual(togglePivotChartMembers(items, items, items, false), [])
})
