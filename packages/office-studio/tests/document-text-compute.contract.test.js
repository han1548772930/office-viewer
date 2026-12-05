import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'
import { estimateTaskMemory, cloneTask, taskViews, transferTaskBuffers, validateTask } from '../src/compute/tasks.ts'
import { readResult } from '../src/compute/guards.ts'
import { documentTextOutputBytes, documentTextOutputViews, readDocumentBidiOutput, readDocumentShapingOutput } from '../src/compute/document-text-results.ts'
import { calculateDocumentText, validateDocumentTextOutput } from '../src/compute/document-text.worker.ts'

// Ownership / protocol drafts. Rust UAX9 and real-font shaping semantics have
// separate kernel and browser fixtures; these adapters do not emulate them.
const bidi = () => ({ kind: 'documentBidi', text: new Uint16Array([97, 0x05d0, 0x05d1]), paragraphs: new Uint32Array([0, 3]),
  directions: new Uint8Array([1]), params: { unicodeVersion: '17.0.0', textUnits: 3, paragraphCount: 1 } })
const bidiOutput = () => ({ kind: 'documentBidi', unicodeVersion: '17.0.0', levels: new Uint8Array([0, 1, 1]),
  baseLevels: new Uint8Array([0, 0, 0]), paragraphLevels: new Uint8Array([0]) })
const shaping = () => ({ kind: 'documentShaping', text: new Uint16Array([97]), segments: new Uint32Array([0, 1, 0]),
  fontBytes: new Uint8Array([0, 1]), params: { textUnits: 1, segmentCount: 1, fontBytesLength: 2, faceIndex: 0, fontSizePx: 16,
    features: ['kern=1'], variations: [{ tag: 'wght', value: 400 }] } })
const shapingOutput = () => ({ kind: 'documentShaping', engineVersion: 'harfrust-0.16.2',
  glyphs: new Uint32Array([3, 0, 1, 0, 0]), positions: new Float64Array([8, 0, 0, 0]), pathOffsets: new Uint32Array([0, 3]),
  pathCommands: new Uint8Array([0, 1, 4]), pathCoordinates: new Float64Array([0, 0, 0, 0, 0, 0, 8, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]),
  glyphCount: 1, pathCount: 1, commandCount: 3, missingGlyphs: 0, missingOutlines: 0, ascender: 12, descender: 4, lineGap: 0 })

function fixture(task, output, context, onCopy = () => {}) {
  const freed = { stepper: 0, result: 0 }, memory = new WebAssembly.Memory({ initial: 1 })
  const result = { free: () => freed.result++,
    metadata: () => ({ ...output, context, textUnits: task.params.textUnits, paragraphCount: task.params.paragraphCount,
      byteLength: documentTextOutputBytes(output), transfer: { inputCopies: taskViews(task).filter(view => view.byteLength).length,
        inputBytes: estimateTaskMemory(task).inputBytes, outputCopies: documentTextOutputViews(output).filter(view => view.byteLength).length,
        outputBytes: documentTextOutputBytes(output), rustBufferClones: 0, jsonConversions: 0, controlDtoConversions: 2 } }) }
  const names = output.kind === 'documentBidi' ? [['copy_levels', 'levels'], ['copy_base_levels', 'baseLevels'], ['copy_paragraph_levels', 'paragraphLevels']]
    : [['copy_glyphs', 'glyphs'], ['copy_positions', 'positions'], ['copy_path_offsets', 'pathOffsets'], ['copy_path_commands', 'pathCommands'], ['copy_path_coordinates', 'pathCoordinates']]
  for (const [getter, field] of names) result[getter] = () => { onCopy(); return output[field] }
  const stepper = { step: () => true, progress: () => 1, finish: () => result, free: () => freed.stepper++ }
  const module = { compute_yield: async () => { memory.grow(1) }, create_document_bidi: () => stepper, create_document_shaping: () => stepper }
  return { loaded: { module, memory }, freed }
}

test('paragraph coverage, Unicode version, directions and surrogate boundaries reject malformed tasks', () => {
  validateTask(bidi())
  for (const task of [{ ...bidi(), params: { ...bidi().params, unicodeVersion: '16.0.0' } },
    { ...bidi(), paragraphs: new Uint32Array([1, 2]) }, { ...bidi(), directions: new Uint8Array([3]) },
    { ...bidi(), text: new Uint16Array([0xd83d, 0xde00, 97]), paragraphs: new Uint32Array([0, 1, 1, 2]), directions: new Uint8Array([0, 0]),
      params: { unicodeVersion: '17.0.0', textUnits: 3, paragraphCount: 2 } }]) {
    assert.throws(() => validateTask(task), error => error.code === 'COMPUTE_INVALID_INPUT')
  }
  assert.throws(() => validateTask(bidi(), 1), error => error.code === 'COMPUTE_MEMORY_LIMIT')
})

test('shaping rejects overlapping segments, invalid font dimensions and variation tags', () => {
  validateTask(shaping())
  for (const task of [{ ...shaping(), params: { ...shaping().params, fontBytesLength: 3 } },
    { ...shaping(), params: { ...shaping().params, variations: [{ tag: 'bad', value: 1 }] } },
    { ...shaping(), segments: new Uint32Array([0, 1, 0, 0, 1, 1]), params: { ...shaping().params, segmentCount: 2 } }]) {
    assert.throws(() => validateTask(task), error => error.code === 'COMPUTE_INVALID_INPUT')
  }
})

test('independent shaping contexts are ordered, do not split UTF-16, and advertise their full byte length', async () => {
  const task = { ...shaping(), text: new Uint16Array([65, 0xD83D, 0xDE00, 0, 0x0628]),
    segments: new Uint32Array([1, 2, 0, 0, 3, 4, 1, 1, 4, 5]),
    params: { ...shaping().params, isolatedContexts: true, textUnits: 5, segmentCount: 2 } }
  validateTask(task)
  assert.equal(estimateTaskMemory(task).inputBytes, 52)
  for (const values of [[1, 2, 0, 2, 3, 4, 1, 1, 4, 5], [1, 2, 0, 0, 5, 4, 1, 1, 4, 5]]) {
    assert.throws(() => validateTask({ ...task, segments: new Uint32Array(values) }), error => error.code === 'COMPUTE_INVALID_INPUT')
  }
  const context = createWasmTaskControl(task.kind, 'shape-batch', 'doc', 3)
  const output = { ...shapingOutput(), glyphs: new Uint32Array([3, 4, 5, 1, 0]) }
  const { loaded } = fixture(task, output, context)
  await assert.rejects(() => calculateDocumentText(loaded, task, context, () => {}), error => error.code === 'COMPUTE_WASM_API_MISSING')
  loaded.module.create_document_shaping_batch = loaded.module.create_document_shaping
  assert.equal((await calculateDocumentText(loaded, task, context, () => {})).boundary.inputBytes, 52)
})

test('copy isolates all typed inputs and custom font options; transfer consumes exclusive buffers', () => {
  const source = shaping(), copy = cloneTask(source)
  source.text[0] = 98; source.params.features[0] = 'kern=0'; source.params.variations[0].value = 900
  assert.equal(copy.text[0], 97); assert.deepEqual(copy.params.features, ['kern=1']); assert.equal(copy.params.variations[0].value, 400)
  const buffers = transferTaskBuffers(copy), transferred = structuredClone(copy, { transfer: buffers })
  assert.equal(copy.text.buffer.byteLength, 0); validateTask(transferred)
  assert.throws(() => validateTask(copy), error => error.code === 'COMPUTE_INVALID_INPUT')
})

test('bidi output preserves real base levels and both steppers release owners across memory growth', async () => {
  for (const [task, output] of [[bidi(), bidiOutput()], [shaping(), shapingOutput()]]) {
    const context = createWasmTaskControl(task.kind, 'text-1', 'doc', 3), { loaded, freed } = fixture(task, output, context)
    const result = await calculateDocumentText(loaded, task, context, () => {})
    assert.equal(result.buffers.length, task.kind === 'documentBidi' ? 3 : 5)
    assert.deepEqual(freed, { stepper: 1, result: 1 })
    assert.equal(result.boundary.outputBytes, documentTextOutputBytes(output))
    for (const buffer of result.buffers) assert.notEqual(buffer, loaded.memory.buffer)
    if (task.kind === 'documentBidi') assert.deepEqual([...result.output.baseLevels], [0, 0, 0])
  }
})

test('cancellation during bounded output validation releases result and stepper', async () => {
  const task = shaping(), output = shapingOutput(), context = createWasmTaskControl(task.kind, 'cancel-1', 'doc', 3)
  let cancelled = false
  const { loaded, freed } = fixture(task, output, context, () => { cancelled = true })
  await assert.rejects(() => calculateDocumentText(loaded, task, context, () => { if (cancelled) throw new Error('cancelled') }), /cancelled/)
  assert.deepEqual(freed, { stepper: 1, result: 1 })
})

test('worker validation rejects stale clusters, path sentinels and nonfinite glyph positions', async () => {
  const task = shaping()
  for (const output of [{ ...shapingOutput(), glyphs: new Uint32Array([3, 0, 2, 0, 0]) },
    { ...shapingOutput(), pathOffsets: new Uint32Array([0, 2]) }, { ...shapingOutput(), positions: new Float64Array([NaN, 0, 0, 0]) }]) {
    await assert.rejects(() => validateDocumentTextOutput(output, task, async () => {}), error => error.code === 'COMPUTE_PROTOCOL_MISMATCH')
  }
  assert.equal(readDocumentBidiOutput({ ...bidiOutput(), baseLevels: new Uint8Array([0, 2, 0]) }, bidi().params, true), null)
  assert.equal(readDocumentShapingOutput({ ...shapingOutput(), engineVersion: 'old' }, task.params), null)
})

test('main-thread result contract rejects forged boundary metrics and cross-request results', async () => {
  const task = bidi(), output = bidiOutput(), context = createWasmTaskControl(task.kind, 'metric-1', 'doc', 3)
  const { loaded } = fixture(task, output, context), result = await calculateDocumentText(loaded, task, context, () => {})
  const memory = estimateTaskMemory(task), message = { type: 'result', context, engineVersion: 'fixture', output: result.output,
    metrics: { elapsedMs: 1, ...memory, boundary: result.boundary,
      transport: { inputTransfers: 3, inputBytes: memory.inputBytes, outputTransfers: 3, outputBytes: documentTextOutputBytes(output), structuredResultMessages: 1 } } }
  const application = { requestId: context.requestId, documentId: context.unitId, modelRevision: context.baseRevision }
  assert.ok(readResult(message, application, context, task, memory, task.params.textUnits))
  assert.equal(readResult({ ...message, context: { ...context, requestId: 'other' } }, application, context, task, memory, task.params.textUnits), null)
  assert.equal(readResult({ ...message, metrics: { ...message.metrics, boundary: { ...result.boundary, outputBytes: 1 } } }, application, context, task, memory, task.params.textUnits), null)
})

test('main-thread accepts bidi and shaping results after transferring input ownership', async () => {
  for (const [task, output] of [[bidi(), bidiOutput()], [shaping(), shapingOutput()]]) {
    const context = createWasmTaskControl(task.kind, 'transferred-text', 'doc', 4)
    const memory = estimateTaskMemory(task)
    const workerTask = structuredClone(task, { transfer: transferTaskBuffers(task) })
    assert.ok(taskViews(task).every(view => view.byteLength === 0))
    const { loaded } = fixture(workerTask, output, context)
    const result = await calculateDocumentText(loaded, workerTask, context, () => {})
    const message = { type: 'result', context, engineVersion: 'fixture', output: result.output,
      metrics: { elapsedMs: 1, ...memory, boundary: result.boundary,
        transport: { inputTransfers: 3, inputBytes: memory.inputBytes,
          outputTransfers: result.buffers.length, outputBytes: documentTextOutputBytes(output), structuredResultMessages: 1 } } }
    const application = { requestId: context.requestId, documentId: context.unitId, modelRevision: context.baseRevision }
    assert.ok(readResult(message, application, context, task, memory, task.params.textUnits))
    for (const inputCopies of [0, 2, 4]) {
      const forged = { ...message, metrics: { ...message.metrics, boundary: { ...result.boundary, inputCopies } } }
      assert.equal(readResult(forged, application, context, task, memory, task.params.textUnits), null)
    }
  }
})
