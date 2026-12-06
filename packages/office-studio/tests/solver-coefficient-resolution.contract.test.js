import assert from 'node:assert/strict'
import { test } from 'vitest'
import { solverCoefficientResolved } from '../src/compute/solver-coefficient-resolution.ts'

test('rounded constants cannot hide a structurally varying objective or constraint', () => {
  const f = x => 1e20 + x, g = x => (1e20 + x) - 1e20
  for (const expression of [f, g]) assert.equal(solverCoefficientResolved(expression(0), expression(1), expression(2), true), false)
})

test('unrelated columns and structurally proven cancellation remain exact zeros', () => {
  assert.equal(solverCoefficientResolved(1e20, 1e20, 1e20, false), true)
  assert.equal(solverCoefficientResolved(0, 0, 0, false), true)
  assert.equal(solverCoefficientResolved(0, 1, 2, false), false)
})

test('resolved slopes retain sign and small-scale information', () => {
  for (const slope of [3, -3, 1e-20, -1e-20]) assert.equal(solverCoefficientResolved(0, slope, 2 * slope, true), true)
  assert.equal(solverCoefficientResolved(10, 13, 16, true), true)
  assert.equal(solverCoefficientResolved(1e308, -1e308, 0, true), false)
})
