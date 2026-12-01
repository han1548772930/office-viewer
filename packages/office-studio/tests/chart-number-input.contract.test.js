import assert from 'node:assert/strict'
import { test } from 'vitest'
import { chartNumberInput } from '../src/features/charts/chart-number-input.ts'

test('chart inputs preserve subnormal, tiny, large and signed finite values as ordinary decimal text', () => {
  for (const value of [Number.MIN_VALUE, -Number.MIN_VALUE, 1e-120, -2.5e-308, Number.MAX_VALUE, -Number.MAX_VALUE, 1.5e21, 0.05, 0, -0]) {
    const text = chartNumberInput(value)
    assert.match(text, /^-?\d+(?:\.\d+)?$/)
    assert.equal(Object.is(Number(text), value), true, String(value))
  }
  assert.equal(chartNumberInput(undefined), undefined)
  for (const value of [NaN, Infinity, -Infinity]) assert.throws(() => chartNumberInput(value), RangeError)
})
