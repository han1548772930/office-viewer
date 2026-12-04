import assert from 'node:assert/strict'
import { test } from 'vitest'
import { estimateSparklineSamplesMemory, validateSparklineSamplesParams, validateSparklineSamplesTask } from '../src/compute/sparkline-samples-tasks.ts'
import { readSparklineSamplesOutput } from '../src/compute/sparkline-samples-results.ts'
import { sparklineSamplesTaskViews, sparklineSamplesOutputViews } from '../src/compute/sparkline-samples-protocol.ts'
import { readResult } from '../src/compute/guards.ts'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'
import { transferTaskBuffers } from '../src/compute/tasks.ts'

const policy = patch => ({ sourceCount: 3, type: 'line', emptyCells: 'gap', nonNumericCells: 'connect',
  containHiddenCells: false, dateAxis: false, maxPoints: 16, ...patch })
const params = patch => ({ series: [policy(patch)] })
const input = patch => ({ kind: 'sparklineSamples', values: Float64Array.from([2, -4, 9]), states: Uint8Array.from([1, 1, 1]),
  dates: new Float64Array(3), offsets: Uint32Array.from([0, 3]), params: params(), ...patch })
const output = patch => ({ kind: 'sparklineSamples', values: Float64Array.from([2, -4, 9]), x: Float64Array.from([0, .5, 1]),
  indices: Uint32Array.from([0, 1, 2]), flags: Uint8Array.from([8, 192, 48]), offsets: Uint32Array.from([0, 3]),
  summaries: [{ sampleCount: 3, numericCount: 3, min: -4, max: 9, dateAxis: false, minDate: null, maxDate: null, pieTotal: 15 }], ...patch })

test('all four typed series policies share explicit point and field budgets', () => {
  for (const type of ['line', 'column', 'winloss', 'pie']) {
    assert.doesNotThrow(() => validateSparklineSamplesParams(params({ type, maxPoints: 4 })))
    assert.doesNotThrow(() => validateSparklineSamplesParams(params({ type, maxPoints: 8192 })))
  }
  for (const patch of [{ maxPoints: 3 }, { maxPoints: 8193 }, { maxPoints: 4.5 }, { sourceCount: -1 },
    { sourceCount: 16_000_001 }, { type: 'area' }, { emptyCells: 'skip' }, { containHiddenCells: 1 }, { dateAxis: 'false' }, { future: true }]) {
    assert.throws(() => validateSparklineSamplesParams(params(patch)), error => error.code === 'COMPUTE_INVALID_INPUT')
  }
  assert.throws(() => validateSparklineSamplesParams({ series: Array.from({ length: 4097 }, () => policy({ sourceCount: 0 })) }))
  assert.throws(() => validateSparklineSamplesParams({ series: [policy({ sourceCount: 16_000_000 }), policy({ sourceCount: 1 })] }),
    error => error.code === 'COMPUTE_MEMORY_LIMIT')
})

test('the memory estimate accounts for all four inputs, all five outputs and bounded intermediate points', () => {
  const estimate = estimateSparklineSamplesMemory(params({ sourceCount: 20, maxPoints: 8 }))
  const inputBytes = 20 * 17 + 8, outputBytes = 8 * 21 + 8
  assert.deepEqual(estimate, { inputBytes, outputBytes, estimatedPeakBytes: inputBytes * 2 + outputBytes * 2 + 8 * 128 + 256 + 8 * 1024 * 1024 })
  const task = input(), result = output()
  assert.equal(sparklineSamplesTaskViews(task).reduce((total, view) => total + view.byteLength, 0), 3 * 17 + 8)
  assert.equal(sparklineSamplesOutputViews(result).reduce((total, view) => total + view.byteLength, 0), 3 * 21 + 8)
})

test('input segments must cover complete typed buffers without gaps or overlaps', () => {
  assert.doesNotThrow(() => validateSparklineSamplesTask(input()))
  for (const patch of [{ values: [2, -4, 9] }, { states: new Uint8Array(2) }, { dates: new Float64Array(2) },
    { offsets: Uint32Array.from([1, 3]) }, { offsets: Uint32Array.from([0, 2]) }, { offsets: Uint32Array.from([0, 3, 3]) }, { future: true }]) {
    assert.throws(() => validateSparklineSamplesTask(input(patch)), error => error.code === 'COMPUTE_INVALID_INPUT')
  }
  const segmented = input({ params: { series: [policy({ sourceCount: 1 }), policy({ sourceCount: 2 })] }, offsets: Uint32Array.from([0, 1, 3]) })
  assert.doesNotThrow(() => validateSparklineSamplesTask(segmented))
  segmented.offsets[1] = 2
  assert.throws(() => validateSparklineSamplesTask(segmented))
})

test('transferred input ownership and shared buffers cannot silently enter the ordinary Worker contract', () => {
  const task = input()
  structuredClone(task.values.buffer, { transfer: [task.values.buffer] })
  assert.throws(() => validateSparklineSamplesTask(task), error => error.code === 'COMPUTE_INVALID_INPUT')
  if (typeof SharedArrayBuffer !== 'undefined') {
    assert.throws(() => validateSparklineSamplesTask(input({ values: new Float64Array(new SharedArrayBuffer(24)) })),
      error => error.code === 'COMPUTE_INVALID_INPUT')
  }
})

test('valid output retains separate buffers, complete statistics and source marker identity', () => {
  const result = output()
  assert.equal(readSparklineSamplesOutput(result, params()), result)
  assert.deepEqual([...result.indices], [0, 1, 2])
  assert.deepEqual([...result.flags], [8, 192, 48])
  const dated = output({ x: Float64Array.from([0, 1, 1 / 3]), summaries: [{ ...result.summaries[0], dateAxis: true, minDate: 100, maxDate: 130 }] })
  assert.equal(readSparklineSamplesOutput(dated, params({ dateAxis: true })), dated)
})

test('malformed geometry, source order, marker flags and extrema reject the whole output', () => {
  const invalid = [output({ values: Float64Array.from([2, NaN, 9]) }), output({ x: Float64Array.from([0, Infinity, 1]) }),
    output({ x: Float64Array.from([0, -.1, 1]) }), output({ indices: Uint32Array.from([0, 0, 2]) }),
    output({ indices: Uint32Array.from([0, 1, 3]) }), output({ flags: Uint8Array.from([8, 3, 48]) }),
    output({ flags: Uint8Array.from([8, 9, 48]) }), output({ offsets: Uint32Array.from([0, 2]) }),
    output({ summaries: [{ ...output().summaries[0], numericCount: 4 }] }),
    output({ summaries: [{ ...output().summaries[0], min: 10, max: 9 }] }),
    output({ summaries: [{ ...output().summaries[0], minDate: 100, maxDate: 90 }] }),
    output({ summaries: [{ ...output().summaries[0], pieTotal: -1 }] }), output({ summaries: [] })]
  for (const result of invalid) assert.equal(readSparklineSamplesOutput(result, params()), undefined)
})

test('angular Pie output may repeat an original sector while retaining its palette identity', () => {
  const result = output({ values: Float64Array.from([.5, .5]), x: Float64Array.from([.25, .75]), indices: Uint32Array.from([11, 11]),
    flags: Uint8Array.from([12, 12]), offsets: Uint32Array.from([0, 2]),
    summaries: [{ sampleCount: 100, numericCount: 100, min: 1, max: 100, dateAxis: false, minDate: null, maxDate: null, pieTotal: 5050 }] })
  assert.equal(readSparklineSamplesOutput(result, params({ type: 'pie', sourceCount: 100, maxPoints: 8 })), result)
  assert.equal(readSparklineSamplesOutput(result, params({ sourceCount: 100, maxPoints: 8 })), undefined)
})

test('empty series have one complete offset sentinel and no fake zero extrema', () => {
  const result = output({ values: new Float64Array(), x: new Float64Array(), indices: new Uint32Array(), flags: new Uint8Array(),
    offsets: Uint32Array.from([0, 0]), summaries: [{ sampleCount: 0, numericCount: 0, min: null, max: null,
      dateAxis: false, minDate: null, maxDate: null, pieTotal: 0 }] })
  assert.equal(readSparklineSamplesOutput(result, params({ sourceCount: 0 })), result)
  result.summaries[0].min = 0
  assert.equal(readSparklineSamplesOutput(result, params({ sourceCount: 0 })), undefined)
})

// Deferred Worker result regressions: zero-byte buffers still transfer, but
// the bridge records copies only for buffers containing bytes.
for (const sourceCount of [0, 3]) test(`empty sparkline output accepts real copy counts after ${sourceCount} source samples transfer`, () => {
  const task = input({ values: new Float64Array(sourceCount), states: new Uint8Array(sourceCount).fill(16),
    dates: new Float64Array(sourceCount), offsets: Uint32Array.from([0, sourceCount]), params: params({ sourceCount }) })
  const result = output({ values: new Float64Array(), x: new Float64Array(), indices: new Uint32Array(), flags: new Uint8Array(),
    offsets: Uint32Array.from([0, 0]), summaries: [{ sampleCount: 0, numericCount: 0, min: null, max: null,
      dateAxis: false, minDate: null, maxDate: null, pieTotal: 0 }] })
  const memory = estimateSparklineSamplesMemory(task.params), context = createWasmTaskControl(task.kind, 'empty-sparkline', 'book', 7)
  const application = { requestId: context.requestId, documentId: context.unitId, modelRevision: context.baseRevision }
  structuredClone(task, { transfer: transferTaskBuffers(task) })
  assert.equal(task.offsets.byteLength, 0)
  const boundary = { inputCopies: sourceCount ? 4 : 1, inputBytes: memory.inputBytes, outputCopies: 1, outputBytes: 8,
    rustBufferClones: 0, jsonConversions: 0, controlDtoConversions: 2 }
  const message = { type: 'result', context, engineVersion: 'fixture', output: result, metrics: { ...memory, elapsedMs: 1,
    boundary, transport: { inputBytes: memory.inputBytes, inputTransfers: 4, outputBytes: 8, outputTransfers: 5, structuredResultMessages: 1 } } }
  assert.ok(readResult(message, application, context, task, memory, sourceCount))
  assert.equal(readResult({ ...message, metrics: { ...message.metrics, boundary: { ...boundary, outputCopies: 5 } } },
    application, context, task, memory, sourceCount), null)
})

test('result owners reject shared storage, partial buffers and detached empty views', () => {
  const result = output()
  assert.equal(readSparklineSamplesOutput({ ...result, x: result.values }, params()), undefined)
  assert.equal(readSparklineSamplesOutput({ ...result, values: new Float64Array([0, 2, -4, 9]).subarray(1) }, params()), undefined)
  const empty = output({ values: new Float64Array(), x: new Float64Array(), indices: new Uint32Array(), flags: new Uint8Array(),
    offsets: Uint32Array.from([0, 0]), summaries: [{ sampleCount: 0, numericCount: 0, min: null, max: null,
      dateAxis: false, minDate: null, maxDate: null, pieTotal: 0 }] })
  structuredClone(empty.values.buffer, { transfer: [empty.values.buffer] })
  assert.equal(readSparklineSamplesOutput(empty, params({ sourceCount: 0 })), undefined)
})
