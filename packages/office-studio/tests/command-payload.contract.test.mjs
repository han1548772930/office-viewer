import assert from 'node:assert/strict'
import { test } from 'vitest'
import { reactive } from 'vue'
import { cloneCommandPayload } from '../src/platform/commands/command-payload.ts'

test('command observer copies retain explicit clears, typed dates and owned binary subviews', () => {
  const source = reactive({ range: undefined, dates: [new Date('2026-12-01T00:00:00Z')], bytes: new Uint8Array([1, 2, 3]).subarray(1), nested: { enabled: false } })
  const copied = cloneCommandPayload(source)
  assert.equal(Object.hasOwn(copied, 'range'), true)
  assert.equal(copied.range, undefined)
  assert.equal(copied.dates[0] instanceof Date, true)
  assert.equal(copied.dates[0].getTime(), source.dates[0].getTime())
  assert.deepEqual([...copied.bytes], [2, 3])
  copied.dates[0].setUTCFullYear(2000); copied.bytes[0] = 9; copied.nested.enabled = true
  assert.equal(source.dates[0].getUTCFullYear(), 2026)
  assert.equal(source.bytes[0], 2); assert.equal(source.nested.enabled, false)
})
