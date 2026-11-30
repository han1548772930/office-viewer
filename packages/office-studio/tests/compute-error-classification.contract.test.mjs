import assert from 'node:assert/strict'
import { test } from 'vitest'
import { normalizeComputeError } from '../src/compute/errors.ts'

test('source validation keeps its diagnostic and cannot be reported as WASM memory exhaustion', () => {
  for (const cause of [new RangeError('第 1 个分类无法作为日期轴值：-1'), new TypeError('无效的系列字段')]) {
    const error = normalizeComputeError(cause)
    assert.equal(error.code, 'COMPUTE_INVALID_INPUT')
    assert.equal(error.message, cause.message)
  }
})

test('actual buffer allocation failures retain the boundary memory classification', () => {
  const error = normalizeComputeError(new RangeError('Array buffer allocation failed'))
  assert.equal(error.code, 'COMPUTE_MEMORY_LIMIT')
  assert.equal(error.details, 'Array buffer allocation failed')
})
