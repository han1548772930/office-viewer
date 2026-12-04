import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'
import { estimateTaskMemory, cloneTask, taskViews, transferTaskBuffers, validateTask } from '../src/compute/tasks.ts'
import { readResult } from '../src/compute/guards.ts'
import { readTextToColumnsOutput } from '../src/compute/text-to-columns-protocol.ts'
import { calculateTextToColumns } from '../src/compute/text-to-columns.worker.ts'

// Deferred protocol contracts. Fixtures supply boundary buffers, not a second
// delimiter engine; Rust tests cover parsing and real WASM owns copy semantics.
function task(text = [97, 44, 98]) {
  return { kind: 'textToColumns', text: new Uint32Array(text), offsets: new Uint32Array([0, text.length]),
    params: { sourceRows: 1, textUnits: text.length, delimiters: [44], qualifier: 34,
      collapse: false, maxColumns: 8, maxOutputCells: text.length + 1 } }
}
const output = (text = [97, 98], fields = [0, 1, 2]) => ({ kind: 'textToColumns', text: new Uint32Array(text),
  fields: new Uint32Array(fields), rows: new Uint32Array([0, fields.length - 1]) })
function fixture(input, value, context, onYield = () => {}) {
  const freed = { owner: 0, result: 0 }, memory = new WebAssembly.Memory({ initial: 1 })
  const views = [value.text, value.fields, value.rows], outputBytes = views.reduce((sum, view) => sum + view.byteLength, 0)
  const result = { copy_text: () => value.text, copy_fields: () => value.fields, copy_rows: () => value.rows,
    free: () => freed.result++, metadata: () => ({ context, byteLength: outputBytes,
      transfer: { inputCopies: Number(input.params.textUnits > 0) + 1, inputBytes: estimateTaskMemory(input).inputBytes,
        outputCopies: views.filter(view => view.byteLength).length, outputBytes,
        controlDtoConversions: 2, jsonConversions: 0, rustBufferClones: 0 } }) }
  const owner = { step: () => true, progress: () => 1, finish: () => result, free: () => freed.owner++ }
  return { freed, loaded: { memory, module: { create_text_to_columns: () => owner,
    compute_yield: async () => { memory.grow(1); onYield() } } } }
}

test('task validation rejects uncovered, descending or invalid UTF-16 data and column budgets', () => {
  validateTask(task())
  for (const input of [{ ...task(), offsets: new Uint32Array([1, 3]) }, { ...task(), offsets: new Uint32Array([0, 2]) },
    task([0x10000]), { ...task(), params: { ...task().params, qualifier: 96 } },
    { ...task(), params: { ...task().params, maxColumns: 16_385 } }]) {
    assert.throws(() => validateTask(input), error => error.code === 'COMPUTE_INVALID_INPUT')
  }
  assert.throws(() => validateTask(task(), 1), error => error.code === 'COMPUTE_MEMORY_LIMIT')
})

test('copy owns delimiter options and transferred input buffers detach without losing control dimensions', () => {
  const input = task(), copy = cloneTask(input)
  input.text[0] = 99; input.params.delimiters[0] = 59
  assert.equal(copy.text[0], 97); assert.deepEqual(copy.params.delimiters, [44])
  const transferred = structuredClone(copy, { transfer: transferTaskBuffers(copy) })
  assert.ok(taskViews(copy).every(view => view.byteLength === 0)); validateTask(transferred)
  assert.equal(copy.params.textUnits, 3)
})

test('result slices reject aliases, partial buffers, decreasing offsets and invalid code units', () => {
  const input = task(), valid = output()
  assert.ok(readTextToColumnsOutput(valid, input.params))
  const shared = new Uint32Array([0, 1])
  for (const invalid of [{ ...valid, fields: shared, rows: shared },
    { ...valid, text: new Uint32Array([0, 97, 98]).subarray(1) },
    { ...valid, fields: new Uint32Array([0, 2, 1, 2]) },
    { ...valid, rows: new Uint32Array([0, 0]) }, { ...valid, text: new Uint32Array([0x10000, 98]) }]) {
    assert.equal(readTextToColumnsOutput(invalid, input.params), null)
  }
  const empty = output([], [0, 0])
  structuredClone(empty.text.buffer, { transfer: [empty.text.buffer] })
  assert.equal(readTextToColumnsOutput(empty, task([]).params), null)
})

for (const [label, input, value] of [['normal', task(), output()], ['empty source', task([]), output([], [0, 0])],
  ['only delimiters', task([44, 44]), output([], [0, 0, 0, 0])]]) {
  test(`${label}: copy metrics remain valid after transfer and empty output survives owner release`, async () => {
    const context = createWasmTaskControl('textToColumns', label, 'book', 3), memory = estimateTaskMemory(input)
    const workerInput = structuredClone(input, { transfer: transferTaskBuffers(input) })
    const { loaded, freed } = fixture(workerInput, value, context)
    const result = await calculateTextToColumns(loaded, workerInput, context, () => {}, () => {})
    assert.deepEqual(freed, { owner: 1, result: 1 })
    assert.equal(result.buffers.length, 3)
    const bytes = result.buffers.reduce((sum, buffer) => sum + buffer.byteLength, 0)
    const message = { type: 'result', context, engineVersion: 'fixture', output: result.output,
      metrics: { elapsedMs: 1, ...memory, boundary: result.boundary, transport: { inputTransfers: 2,
        inputBytes: memory.inputBytes, outputTransfers: 3, outputBytes: bytes, structuredResultMessages: 1 } } }
    const application = { requestId: context.requestId, documentId: context.unitId, modelRevision: context.baseRevision }
    assert.ok(readResult(message, application, context, input, memory, input.params.textUnits))
    assert.equal(readResult({ ...message, context: { ...context, baseRevision: 4 } }, application, context, input, memory, input.params.textUnits), null)
    assert.equal(readResult({ ...message, metrics: { ...message.metrics, boundary: { ...result.boundary, outputCopies: 0 } } },
      application, context, input, memory, input.params.textUnits), null)
  })
}

test('cancelling after a WASM yield releases the stepper and publishes no result', async () => {
  const input = task(), context = createWasmTaskControl(input.kind, 'cancel', 'book', 2)
  let cancelled = false
  const { loaded, freed } = fixture(input, output(), context, () => { cancelled = true })
  await assert.rejects(() => calculateTextToColumns(loaded, input, context,
    () => { if (cancelled) throw new Error('cancelled') }, () => {}), /cancelled/)
  assert.deepEqual(freed, { owner: 1, result: 0 })
})

test('malformed output releases both owners without a partial result', async () => {
  const input = task(), context = createWasmTaskControl(input.kind, 'bad', 'book', 2)
  const { loaded, freed } = fixture(input, output([97], [0, 2]), context)
  await assert.rejects(() => calculateTextToColumns(loaded, input, context, () => {}, () => {}),
    error => error.code === 'COMPUTE_PROTOCOL_MISMATCH')
  assert.deepEqual(freed, { owner: 1, result: 1 })
})
