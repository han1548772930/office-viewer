import assert from 'node:assert/strict'
import { test } from 'vitest'
import { mapFormulaIdentifiers, visitFormulaIdentifiers } from '../src/features/formula/formula-identifiers.ts'

test('structured captions remain opaque while table and defined-name owners are remapped', () => {
  const formula = '=SUM(Sales[Value])+SUM(Sales[[#Headers],[Net Value]])+Rate+"Sales[Value]"'
  const visited = []
  visitFormulaIdentifiers(formula, item => { if (item.kind !== 'function') visited.push([item.kind, item.name]) })
  assert.deepEqual(visited, [['table', 'Sales'], ['table', 'Sales'], ['name', 'Rate']])
  assert.equal(mapFormulaIdentifiers(formula, item => item.kind === 'table' ? 'Sales_2' : item.kind === 'name' ? 'Rate_2' : undefined),
    '=SUM(Sales_2[Value])+SUM(Sales_2[[#Headers],[Net Value]])+Rate_2+"Sales[Value]"')
})

test('external sheet qualifiers and bare structured references retain their identities', () => {
  const visited = []
  visitFormulaIdentifiers('=[Book.xlsx]Sheet1!Rate+[@Value]+[[#This Row],[Value]]', item => visited.push(item))
  assert.deepEqual(visited.map(item => [item.name, item.external]), [['Rate', true]])
})
