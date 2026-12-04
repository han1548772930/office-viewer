import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createWasmTaskControl, isCompleteArrayBufferView, isLiveArrayBufferView, requireIndependentOutput } from '../src/platform/wasm/task-protocol.ts'
import { readFormulaNumericOutput } from '../src/compute/formula-numeric-results.ts'
import { readFormulaValueBuffer } from '../src/compute/formula-value-buffer.ts'
import { readPivotOutput } from '../src/compute/pivot-tasks.ts'
import { readDrawingMLEffectOutput } from '../src/compute/drawingml-effect-tasks.ts'
import { DRAWINGML_EFFECT_ENGINE } from '../src/compute/drawingml-effect-protocol.ts'
import { readResult } from '../src/compute/guards.ts'
import { estimateTaskMemory, taskViews, transferTaskBuffers, validateTask } from '../src/compute/tasks.ts'
import { normalizeComputeError } from '../src/compute/errors.ts'

// Not executed during implementation. These are host protocol regressions;
// the real browser WASM/transfer lifetime suites remain separate requirements.
const detach = view => structuredClone(view.buffer, { transfer: [view.buffer] })
const emptyValues = () => ({ values: new Float64Array(), states: new Uint8Array(),
  stringOffsets: new Uint32Array([0]), stringBytes: new Uint8Array() })

test('shared-memory input rejection keeps its actionable compute error category', () => {
  const error = normalizeComputeError({ ok: false, error: { code: 'WASM_INPUT_SHARED', message: 'Independent buffer required' } })
  assert.equal(error.code, 'COMPUTE_INVALID_INPUT')
  assert.equal(error.details, 'WASM_INPUT_SHARED')
})

test('complete ordinary views distinguish empty, detached, shared and unused backing bytes', () => {
  for (const Typed of [Uint8Array, Uint16Array, Uint32Array, Float64Array]) {
    const empty = new Typed()
    assert.equal(isCompleteArrayBufferView(empty), true)
    detach(empty)
    assert.equal(isCompleteArrayBufferView(empty), false)
    assert.equal(isCompleteArrayBufferView(new Typed(new ArrayBuffer(32), 0, 1)), false)
    if (typeof SharedArrayBuffer !== 'undefined') assert.equal(isCompleteArrayBufferView(new Typed(new SharedArrayBuffer(32))), false)
  }
})

test('resized out-of-bounds views cannot masquerade as empty outputs and recover only when in bounds', () => {
  assert.equal(typeof ArrayBuffer.prototype.resize, 'function', 'the unified suite must run on a host with resizable buffers')
  const memory = new WebAssembly.Memory({ initial: 1 })
  for (const Typed of [Uint8Array, Uint16Array, Uint32Array, Float64Array]) {
    const buffer = new ArrayBuffer(32, { maxByteLength: 64 }), fixed = new Typed(buffer, 0, 2), tracking = new Typed(buffer)
    assert.equal(isLiveArrayBufferView(fixed), true); assert.equal(isCompleteArrayBufferView(tracking), true)
    buffer.resize(0)
    assert.equal(fixed.length, 0); assert.equal(buffer.byteLength, 0)
    assert.equal(isLiveArrayBufferView(fixed), false); assert.equal(isCompleteArrayBufferView(fixed), false)
    assert.equal(isCompleteArrayBufferView(tracking), true, 'a length-tracking empty view is still valid')
    if (Typed !== Uint16Array) assert.throws(() => requireIndependentOutput(fixed, memory), error => error.code === 'WASM_BUFFER_OUT_OF_BOUNDS')
    buffer.resize(2 * Typed.BYTES_PER_ELEMENT)
    assert.equal(isCompleteArrayBufferView(fixed), true)
  }
  const buffer = new ArrayBuffer(16, { maxByteLength: 32 }), data = new DataView(buffer, 8, 8)
  buffer.resize(0); assert.equal(isLiveArrayBufferView(data), false)
  assert.equal(isCompleteArrayBufferView(data), false)
})

test('out-of-bounds numeric error results and zero-row task inputs are rejected before transfer', () => {
  const buffer = new ArrayBuffer(16, { maxByteLength: 32 }), fixed = new Float64Array(buffer, 0, 2)
  buffer.resize(0)
  assert.equal(readFormulaNumericOutput({ kind: 'formulaNumeric', values: fixed, status: 1 },
    { operation: 'inverse', rows: 2, columns: 2, rightColumns: 0, constant: false }), null)
  const task = { kind: 'sort', rowCount: 0, values: fixed, states: new Uint8Array(), directions: new Uint8Array([0]), nullsLast: true }
  assert.throws(() => validateTask(task), error => error.code === 'COMPUTE_INVALID_INPUT')
  assert.throws(() => transferTaskBuffers(task), error => error.code === 'COMPUTE_INVALID_INPUT')
  assert.equal(normalizeComputeError({ ok: false, error: { code: 'WASM_BUFFER_OUT_OF_BOUNDS', message: 'view no longer fits' } }).code, 'COMPUTE_INVALID_INPUT')
})

test('formula error outputs keep owned empty values but reject already transferred arrays', () => {
  const params = { operation: 'inverse', rows: 2, columns: 2, rightColumns: 0, constant: false }
  for (const status of [1, 2]) {
    const output = { kind: 'formulaNumeric', values: new Float64Array(), status }
    assert.notEqual(readFormulaNumericOutput(output, params), null)
    detach(output.values)
    assert.equal(readFormulaNumericOutput(output, params), null)
  }
})

test('empty formula RPC and pivot values cannot reuse detached buffers', () => {
  const task = { params: { snapshotBytes: 0, sourceCells: 0, maxOutputCells: 10, reports: [] } }
  for (const key of ['values', 'states', 'stringBytes']) {
    const data = emptyValues()
    const output = { kind: 'pivotReport', data, detailsBytes: new TextEncoder().encode('{}'),
      kernelCount: 0, queryCount: 0, visitedRows: 0, reportCount: 0 }
    assert.notEqual(readFormulaValueBuffer(data, 1024), null)
    assert.notEqual(readPivotOutput(output, task), null)
    detach(data[key])
    assert.equal(readFormulaValueBuffer(data, 1024), null)
    assert.equal(readPivotOutput(output, task), null)
  }
  const output = { kind: 'pivotReport', data: emptyValues(), detailsBytes: new Uint8Array(),
    kernelCount: 0, queryCount: 0, visitedRows: 0, reportCount: 0 }
  assert.notEqual(readPivotOutput(output, task), null)
  detach(output.detailsBytes)
  assert.equal(readPivotOutput(output, task), null)
})

test('DrawingML pixels must own exactly the transferable result extent', () => {
  const params = { width: 1, height: 1 }
  const result = pixels => ({ kind: 'drawingmlEffects', engineVersion: DRAWINGML_EFFECT_ENGINE, ...params, pixels })
  assert.notEqual(readDrawingMLEffectOutput(result(new Uint8Array(4)), params), null)
  assert.equal(readDrawingMLEffectOutput(result(new Uint8Array(new ArrayBuffer(12), 4, 4)), params), null)
  assert.equal(readDrawingMLEffectOutput(result(new Uint8Array(new ArrayBuffer(12), 0, 4)), params), null)
})

test('empty sort and filter responses reject detached result buffers at client acceptance', () => {
  for (const kind of ['sort', 'filter']) {
    const task = { kind, rowCount: 0, values: new Float64Array(), states: new Uint8Array(),
      ...(kind === 'sort' ? { directions: new Uint8Array([0]), nullsLast: true }
        : { operators: new Uint8Array([0]), lower: new Float64Array([0]), upper: new Float64Array([0]), match: 'all' }) }
    validateTask(task)
    const context = { requestId: 'empty-' + kind, documentId: 'book', modelRevision: 3 }
    const control = createWasmTaskControl(kind, context.requestId, context.documentId, context.modelRevision)
    const memory = estimateTaskMemory(task), indices = new Uint32Array()
    const result = { type: 'result', context: control, engineVersion: '2', output: { kind, indices }, metrics: {
      ...memory, elapsedMs: 0, boundary: { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0,
        rustBufferClones: 0, controlDtoConversions: 2, jsonConversions: 0 },
      transport: { inputTransfers: taskViews(task).length, inputBytes: memory.inputBytes, outputTransfers: 1, outputBytes: 0, structuredResultMessages: 0 },
    } }
    assert.notEqual(readResult(result, context, control, task, memory, 0), null)
    detach(indices)
    assert.equal(readResult(result, context, control, task, memory, 0), null)
  }
})
