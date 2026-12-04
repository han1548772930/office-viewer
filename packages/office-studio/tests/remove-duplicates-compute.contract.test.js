import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'
import { validateTask, cloneTask, taskViews, transferTaskBuffers, estimateTaskMemory } from '../src/compute/tasks.ts'
import { readResult } from '../src/compute/guards.ts'
import { readRemoveDuplicatesOutput } from '../src/compute/remove-duplicates-protocol.ts'
import { calculateRemoveDuplicates } from '../src/compute/remove-duplicates.worker.ts'

// Unrun drafts. Fixtures model transport only; Rust tests own duplicate comparison.
const task = () => ({ kind: 'removeDuplicates', keys: new Uint32Array([0, 1, 0, 1, 1, 0]), params: { rowCount: 3, columnCount: 2 } })
test('keys are bounded, owned and transferred independently from their control dimensions', () => {
  const input = task(); validateTask(input)
  const copy = cloneTask(input); input.keys[0] = 99; assert.equal(copy.keys[0], 0)
  const moved = structuredClone(copy, { transfer: transferTaskBuffers(copy) })
  assert.equal(taskViews(copy)[0].byteLength, 0); validateTask(moved)
  assert.throws(() => validateTask(copy), error => error.code === 'COMPUTE_INVALID_INPUT')
  for (const bad of [{ ...task(), keys: new Uint32Array(5) }, { ...task(), params: { rowCount: 3, columnCount: 0 } },
    { ...task(), keys: new Uint32Array(7).subarray(1) }]) assert.throws(() => validateTask(bad))
  assert.throws(() => validateTask(task(), 1024), error => error.code === 'COMPUTE_MEMORY_LIMIT')
})
test('retained indices reject descending, duplicate, missing-first, detached and subview output', () => {
  const p = task().params
  assert.ok(readRemoveDuplicatesOutput({ kind: 'removeDuplicates', indices: new Uint32Array([0, 2]) }, p))
  for (const indices of [new Uint32Array([0, 0]), new Uint32Array([0, 2, 1]), new Uint32Array([1]), new Uint32Array([0, 3]),
    new Uint32Array([99, 0, 2]).subarray(1)]) assert.equal(readRemoveDuplicatesOutput({ kind: 'removeDuplicates', indices }, p), null)
  const indices = new Uint32Array(0); structuredClone(indices.buffer, { transfer: [indices.buffer] })
  assert.equal(readRemoveDuplicatesOutput({ kind: 'removeDuplicates', indices }, { rowCount: 0, columnCount: 1 }), null)
})
function binding(context, input, indices, onYield = () => {}) {
  const freed = { owner: 0, result: 0 }, memory = new WebAssembly.Memory({ initial: 1 }), bytes = indices.byteLength
  const transfer = { inputCopies: Number(input.keys.byteLength > 0), inputBytes: input.keys.byteLength,
    outputCopies: Number(bytes > 0), outputBytes: bytes, controlDtoConversions: 2, jsonConversions: 0, rustBufferClones: 0 }
  const result = { copy_indices: () => indices, metadata: () => ({ context, byteLength: bytes, transfer }), free: () => freed.result++ }
  const owner = { step: () => true, progress: () => 1, finish: () => result, free: () => freed.owner++ }
  return { freed, loaded: { memory, module: { create_remove_duplicates: () => owner, compute_yield: async () => { memory.grow(1); onYield() } } } }
}
for (const empty of [false, true]) test(`independent results validate metrics after input transfer; empty=${empty}`, async () => {
  const input = empty ? { kind: 'removeDuplicates', keys: new Uint32Array(), params: { rowCount: 0, columnCount: 1 } } : task()
  const context = createWasmTaskControl(input.kind, 'dedup', 'book', 2), memory = estimateTaskMemory(input)
  const moved = structuredClone(input, { transfer: transferTaskBuffers(input) }), indices = new Uint32Array(empty ? [] : [0, 2])
  const fixture = binding(context, moved, indices)
  const result = await calculateRemoveDuplicates(fixture.loaded, moved, context, () => {}, () => {})
  assert.deepEqual(fixture.freed, { owner: 1, result: 1 })
  const message = { type: 'result', context, engineVersion: 'fixture', output: result.output,
    metrics: { elapsedMs: 1, ...memory, boundary: result.boundary, transport: { inputTransfers: 1, inputBytes: memory.inputBytes,
      outputTransfers: 1, outputBytes: indices.byteLength, structuredResultMessages: 1 } } }
  const identity = { requestId: 'dedup', documentId: 'book', modelRevision: 2 }
  assert.ok(readResult(message, identity, context, input, memory, input.params.rowCount))
  assert.equal(readResult({ ...message, metrics: { ...message.metrics, boundary: { ...result.boundary, inputBytes: memory.inputBytes + 1 } } }, identity, context, input, memory, input.params.rowCount), null)
})
test('cancellation on a real yield and malformed finish release owners without publication', async () => {
  const input = task(), context = createWasmTaskControl(input.kind, 'cancel', 'book', 1)
  let cancelled = false
  const fixture = binding(context, input, new Uint32Array([0, 2]), () => { cancelled = true })
  await assert.rejects(() => calculateRemoveDuplicates(fixture.loaded, input, context, () => { if (cancelled) throw new Error('cancelled') }, () => {}), /cancelled/)
  assert.deepEqual(fixture.freed, { owner: 1, result: 0 })
  const invalid = binding(context, input, new Uint32Array([0, 0]))
  await assert.rejects(() => calculateRemoveDuplicates(invalid.loaded, input, context, () => {}, () => {}), error => error.code === 'COMPUTE_PROTOCOL_MISMATCH')
  assert.deepEqual(invalid.freed, { owner: 1, result: 1 })
})
