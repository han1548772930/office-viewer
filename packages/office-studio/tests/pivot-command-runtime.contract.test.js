import assert from 'node:assert/strict'
import { test } from 'vitest'
import { clonePivotCommandInput, pivotCommandParts } from '../src/api/pivot-command-runtime.ts'

// Runtime ownership drafts; no task, browser or WASM acceptance is implied.
test('Pivot cloning detaches persistent input while preserving the real cancellation owner', () => {
  const controller = new AbortController(), raw = { unitId: 'book', fields: { row: ['Region'] }, timeoutMs: 1000, signal: controller.signal }
  const clone = clonePivotCommandInput(raw), parts = pivotCommandParts(raw)
  assert.equal(clone.signal, controller.signal); assert.equal(parts.signal, controller.signal)
  assert.equal(Object.hasOwn(parts.dto, 'signal'), false); assert.equal(parts.dto.timeoutMs, 1000)
  clone.fields.row.push('Quarter'); assert.deepEqual(raw.fields.row, ['Region'])
  controller.abort(); assert.equal(clone.signal.aborted, true)
})

test('Pivot command DTO cloning retains explicit nested resets and detached typed values', () => {
  const raw = { unitId: 'book', range: undefined, patch: { caption: undefined, style: undefined, nested: { value: undefined } },
    values: [undefined, new Date('2026-01-01T00:00:00Z'), new Float64Array([1, 2])] }
  const clone = clonePivotCommandInput(raw)
  assert.ok(Object.hasOwn(clone, 'range')); assert.equal(clone.range, undefined)
  assert.deepEqual(Object.keys(clone.patch), ['caption', 'style', 'nested'])
  assert.ok(Object.hasOwn(clone.patch.nested, 'value')); assert.equal(clone.patch.nested.value, undefined)
  assert.equal(clone.values[0], undefined); assert.equal(clone.values[1].getTime(), raw.values[1].getTime())
  clone.values[1].setUTCFullYear(2027); clone.values[2][0] = 3; clone.patch.nested.value = 'Changed'
  assert.equal(raw.values[1].getUTCFullYear(), 2026); assert.equal(raw.values[2][0], 1); assert.equal(raw.patch.nested.value, undefined)
})

test('Pivot runtime signals require native branding and descriptors cannot execute user accessors', () => {
  let reads = 0
  const getter = Object.defineProperty({}, 'unitId', { enumerable: true, get() { reads++; return 'book' } })
  assert.throws(() => pivotCommandParts(getter), /普通数据字段/); assert.equal(reads, 0)
  for (const signal of [{ aborted: false }, Object.create(AbortSignal.prototype), { addEventListener() {}, aborted: true }])
    assert.throws(() => pivotCommandParts({ signal }), /取消信号/)
  assert.throws(() => pivotCommandParts(Object.create({ unitId: 'book' })), /普通数据对象/)
  assert.throws(() => pivotCommandParts({ [Symbol('runtime')]: true }), /普通数据对象/)
  const controller = new AbortController(), nonenumerable = Object.defineProperty({ unitId: 'book' }, 'signal', { value: controller.signal })
  assert.equal(clonePivotCommandInput(nonenumerable).signal, controller.signal)
})

test('Pivot runtime rejects invalid timeouts before cloning or launching a task', () => {
  for (const timeoutMs of [0, -1, NaN, Infinity, '1000', 2_147_483_648])
    assert.throws(() => clonePivotCommandInput({ timeoutMs }), /超时时间/)
  assert.equal(clonePivotCommandInput({ timeoutMs: 1 }).timeoutMs, 1)
})
