// Deferred real parser/transport contracts; execute in the shared final queue.
import assert from 'node:assert/strict'
import { onTestFinished, test, vi } from 'vitest'
import { DocumentChartDataPreparation } from '../src/features/document/charts/document-chart-data-client.ts'
import { executeDocumentChartDataPacket } from '../src/features/document/charts/document-chart-data-packet.ts'
import { parseDocumentChartUiTableText } from '../src/features/document/charts/document-chart-ui.ts'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'

class Transport {
  terminated = false
  packet
  postMessage(packet, transfer) {
    this.input = packet.bytes
    this.packet = structuredClone(packet, { transfer })
  }
  complete(change = value => value) {
    const result = change(executeDocumentChartDataPacket(this.packet))
    this.output = result.bytes
    this.onmessage?.({ data: structuredClone(result, { transfer: result.bytes instanceof ArrayBuffer ? [result.bytes] : [] }) })
  }
  terminate() { this.terminated = true }
}
function fixture(configure = () => {}) {
  let worker, ready
  const workers = []
  const created = new Promise(resolve => { ready = resolve })
  const client = new DocumentChartDataPreparation(() => { worker = new Transport(); configure(worker); workers.push(worker); ready(worker); return worker })
  onTestFinished(() => client.dispose())
  return { client, created, workers, worker: () => worker }
}

test('large matrix preparation retains quoted CSV, formula commas, UTF-16 and the existing normalized model', async () => {
  const state = fixture(), source = 'Name,Value,Comment\r\n"甲😀",=SUM(2,3),"quoted, field"\r\nB,true,"a""b"\r\n,,\r\nC,4',
    expected = parseDocumentChartUiTableText(source), pending = state.client.prepare(source, 'document-chart', 7, { assertCurrent() {} }), worker = await state.created
  assert.equal(worker.input.byteLength, 0)
  worker.complete()
  const result = await pending
  assert.equal(worker.output.byteLength, 0); assert.equal(worker.terminated, true)
  assert.deepEqual(result.data, expected); assert.equal(result.task.context.baseRevision, 7)
  assert.equal(result.task.metrics.boundary.jsonConversions, 6)
  assert.deepEqual(result.task.metrics.boundary, { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0,
    rustBufferClones: 0, controlDtoConversions: 0, jsonConversions: 6 })
  assert.equal(result.task.metrics.transport.inputTransfers, 1); assert.equal(result.task.metrics.transport.outputTransfers, 1)
  assert.equal(result.task.metrics.transport.structuredResultMessages, 0); assert.equal(result.task.metrics.encoding.utf8Conversions, 6)
  assert.equal(result.task.metrics.encoding.utf8Bytes,
    result.task.metrics.transport.inputBytes * 2 + result.task.metrics.transport.outputBytes * 4)
})

for (const change of ['protocol', 'revision', 'unit', 'budget', 'counts', 'encoding']) {
  test(`a mismatched ${change} result is rejected and retires the transport`, async () => {
    const state = fixture(), pending = state.client.prepare('Label\tValue\nA\t12', 'document-chart', 3, { assertCurrent() {} }), worker = await state.created
    worker.complete(result => {
      if (change === 'protocol') result.context.protocolVersion = 1
      if (change === 'revision') result.context.baseRevision++
      if (change === 'unit') result.context.unitId = 'other-unit'
      if (change === 'budget') result.context.budget.maxOutputBytes--
      if (change === 'counts') result.metrics.transport.outputBytes++
      if (change === 'encoding') result.metrics.encoding.utf8Conversions--
      return result
    })
    await assert.rejects(pending, { code: 'WASM_PROTOCOL_MISMATCH' }); assert.equal(worker.terminated, true)
  })
}

test('invalid matrix dimensions cannot publish even with a valid transport identity', async () => {
  const state = fixture(), pending = state.client.prepare('Label\tValue\nA\t12', 'document-chart', 3, { assertCurrent() {} }), worker = await state.created
  worker.complete(result => {
    const bytes = new TextEncoder().encode(JSON.stringify({ fields: ['A'], records: [[1, 2]] }))
    result.bytes = bytes.buffer; result.metrics.transport.outputBytes = bytes.byteLength
    result.metrics.encoding.utf8Bytes = result.metrics.transport.inputBytes + bytes.byteLength * 2
    return result
  })
  await assert.rejects(pending, /标量/); assert.equal(worker.terminated, true)
})

for (const change of ['cancel', 'signal', 'owner', 'dispose']) test(`${change} retires pending preparation without publishing its data`, async () => {
  const state = fixture(), abort = new AbortController(); let current = true
  const pending = state.client.prepare('Label\tValue\nA\t12', 'document-chart', 3,
    { signal: abort.signal, assertCurrent() { if (!current) throw new Error('Document owner changed') } }), worker = await state.created
  if (change === 'cancel') state.client.cancel()
  if (change === 'signal') abort.abort()
  if (change === 'dispose') state.client.dispose()
  if (change === 'owner') { current = false; worker.complete() }
  await assert.rejects(pending); assert.equal(worker.terminated, true)
})

test('canceling before allocation creates no Worker and permits a fresh task', async () => {
  const state = fixture(), canceled = state.client.prepare('Label\tValue\nA\t12', 'document-chart', 3, { assertCurrent() {} })
  state.client.cancel(); await assert.rejects(canceled, { name: 'AbortError' }); assert.equal(state.worker(), undefined)
  const pending = state.client.prepare('Label\tValue\nB\t18', 'document-chart', 4, { assertCurrent() {} }), worker = await state.created
  worker.complete(); assert.equal((await pending).data.records[0][0], 'B')
})

for (const timeoutMs of [10, undefined]) test(`${timeoutMs ?? 'default 120000'}ms preparation deadline retires the task and permits a fresh result`, async () => {
  vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] }); onTestFinished(() => vi.useRealTimers())
  const state = fixture(), pending = state.client.prepare('Label\tValue\nA\t12', 'document-chart', 3,
    { assertCurrent() {}, ...(timeoutMs === undefined ? {} : { timeoutMs }) })
  const rejected = assert.rejects(pending, { code: 'PARSE_TIMEOUT' })
  await vi.advanceTimersByTimeAsync(0)
  const worker = state.worker(), late = worker.onmessage, deadline = timeoutMs ?? 120_000
  assert.ok(worker)
  await vi.advanceTimersByTimeAsync(deadline - 1); assert.equal(worker.terminated, false)
  await vi.advanceTimersByTimeAsync(1); await rejected
  assert.equal(worker.terminated, true); assert.equal(worker.onmessage, null)
  assert.equal(worker.onerror, null); assert.equal(worker.onmessageerror, null)
  const fresh = state.client.prepare('Label\tValue\nB\t18', 'document-chart', 4, { assertCurrent() {} })
  await vi.advanceTimersByTimeAsync(0)
  late({ data: executeDocumentChartDataPacket(worker.packet) })
  const replacement = state.worker(); assert.notEqual(replacement, worker); replacement.complete()
  assert.equal((await fresh).data.records[0][0], 'B')
  await vi.advanceTimersByTimeAsync(120_000); assert.equal(replacement.terminated, true)
})

test('a newer preparation terminates the previous Worker and ignores its already queued callback', async () => {
  vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] }); onTestFinished(() => vi.useRealTimers())
  const state = fixture(), previous = state.client.prepare('Label\tValue\nA\t12', 'document-chart', 3, { assertCurrent() {} })
  const rejected = assert.rejects(previous, { name: 'AbortError' })
  await vi.advanceTimersByTimeAsync(0)
  const retired = state.worker(), late = retired.onmessage
  const pending = state.client.prepare('Label\tValue\nB\t18', 'document-chart', 4, { assertCurrent() {} })
  await rejected; assert.equal(retired.terminated, true)
  await vi.advanceTimersByTimeAsync(0)
  const current = state.worker(); assert.notEqual(current, retired)
  late({ data: executeDocumentChartDataPacket(retired.packet) })
  assert.equal(current.terminated, false); current.complete()
  const result = await pending
  assert.deepEqual(result.data.records, [['B', 18]]); assert.equal(result.task.context.baseRevision, 4)
  assert.equal(state.workers.length, 2)
})

for (const failure of ['crash', 'message', 'workerError', 'invalidError']) test(`${failure} preserves the explicit failure and clears the transport handlers`, async () => {
  const state = fixture(), pending = state.client.prepare('Label\tValue\nA\t12', 'document-chart', 3, { assertCurrent() {} })
  const code = failure === 'crash' ? 'WORKER_FAILED' : failure === 'message' ? 'WORKER_MESSAGE_FAILED'
    : failure === 'workerError' ? 'WASM_MEMORY_LIMIT' : 'WASM_PROTOCOL_MISMATCH'
  const rejected = assert.rejects(pending, { code }), worker = await state.created
  if (failure === 'crash') worker.onerror({ message: 'Native Worker crashed' })
  else if (failure === 'message') worker.onmessageerror({})
  else worker.onmessage({ data: { type: 'error', context: worker.packet.context,
    error: failure === 'workerError' ? { code, message: 'Budget exceeded', details: 'Explicit native Worker budget failure' } : { code: '' } } })
  await rejected
  assert.equal(worker.terminated, true); assert.equal(worker.onmessage, null)
  assert.equal(worker.onerror, null); assert.equal(worker.onmessageerror, null)
})

test('a failed transfer retires its Worker and a later preparation remains usable', async () => {
  let throws = true
  const state = fixture(worker => { if (throws) worker.postMessage = () => { throw new Error('Transfer rejected') } })
  const failed = state.client.prepare('Label\tValue\nA\t12', 'document-chart', 3, { assertCurrent() {} })
  await assert.rejects(failed, /Transfer rejected/)
  const retired = state.worker(); assert.equal(retired.terminated, true); throws = false
  const fresh = state.client.prepare('Label\tValue\nB\t18', 'document-chart', 4, { assertCurrent() {} })
  await new Promise(resolve => setTimeout(resolve, 0))
  const worker = state.worker(); assert.notEqual(worker, retired); worker.complete()
  assert.equal((await fresh).data.records[0][0], 'B')
})

test('a Worker factory failure publishes no data and does not poison a new task', async () => {
  let throws = true, worker
  const client = new DocumentChartDataPreparation(() => { if (throws) throw new Error('Worker unavailable'); return worker = new Transport() })
  onTestFinished(() => client.dispose())
  await assert.rejects(client.prepare('Label\tValue\nA\t12', 'document-chart', 3, { assertCurrent() {} }), /Worker unavailable/)
  throws = false
  const pending = client.prepare('Label\tValue\nB\t18', 'document-chart', 4, { assertCurrent() {} })
  await new Promise(resolve => setTimeout(resolve, 0)); worker.complete()
  assert.equal((await pending).data.records[0][0], 'B')
})

for (const timeoutMs of [0, -1, Number.NaN, Number.POSITIVE_INFINITY, 2_147_483_648]) {
  test(`invalid timeout ${timeoutMs} fails before creating a Worker`, async () => {
    const state = fixture()
    await assert.rejects(state.client.prepare('Label\tValue\nA\t12', 'document-chart', 3, { assertCurrent() {}, timeoutMs }), /超时/)
    assert.equal(state.worker(), undefined)
  })
}

test('invalid UTF-16 and exhausted input budgets fail before creating a transport', async () => {
  const state = fixture()
  await assert.rejects(state.client.prepare('Label\tValue\n\uD800\t12', 'document-chart', 3, { assertCurrent() {} }), /UTF-16/)
  await assert.rejects(state.client.prepare('Label\tValue\nA\t12', 'document-chart', 3,
    { assertCurrent() {}, budget: { maxInputBytes: 1 } }), { code: 'WASM_MEMORY_LIMIT' })
  assert.equal(state.worker(), undefined)
})

test('packet budgets bound input and output while preserving the accepted field limit', () => {
  const packet = (text, budget = {}) => ({ type: 'prepare-document-chart-data',
    context: createWasmTaskControl('parse', 'chart-data-packet', 'document-chart', 1, budget), bytes: new TextEncoder().encode(text).buffer })
  assert.throws(() => executeDocumentChartDataPacket(packet('Label\tValue\nA\t12', { maxInputBytes: 1 })), { code: 'WASM_MEMORY_LIMIT' })
  assert.throws(() => executeDocumentChartDataPacket(packet('Label\tValue\nA\t12', { maxOutputBytes: 1 })), { code: 'WASM_MEMORY_LIMIT' })
  assert.throws(() => executeDocumentChartDataPacket(packet('Label\tValue\nA\t12', { maxWorkingBytes: 1 })), { code: 'WASM_MEMORY_LIMIT' })
  assert.throws(() => parseDocumentChartUiTableText(Array.from({ length: 1001 }, (_, index) => `F${index}`).join('\t')), /预算/)
  assert.deepEqual(parseDocumentChartUiTableText('A\tB\n1\t2\n\t\t\n3').fields, ['A', 'B', ''])
})
