import assert from 'node:assert/strict'
import { test } from 'vitest'
import { reactive } from 'vue'
import { createBlankDocument } from '../src/domain/model.ts'
import { createParagraph, createTable } from '../src/features/document/model/document-model.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { createDocumentPaginationWorker } from '../src/features/document/layout/document-pagination.worker.ts'
import { DocumentPaginationClient } from '../src/features/document/layout/document-pagination-client.ts'
import { captureDocumentGraph } from '../src/features/document/layout/document-pagination-graph.ts'
import { assertDocumentPaginationRequest, assertDocumentPaginationMetrics } from '../src/features/document/layout/document-pagination-protocol.ts'

// Protocol drafts use the real complete engine with actual structuredClone
// transfers. They do not establish real-browser timing or WASM acceptance.
class Transport {
  listeners = new Map()
  terminated = 0
  received = []
  responses = []
  owner = createDocumentPaginationWorker((response, buffers) => {
    const copy = structuredClone(response, { transfer: buffers }); this.responses.push(copy)
    queueMicrotask(() => { if (!this.terminated) for (const listener of this.listeners.get('message') ?? []) listener({ data: copy }) })
  })
  addEventListener(type, listener) { if (!this.listeners.has(type)) this.listeners.set(type, new Set()); this.listeners.get(type).add(listener) }
  removeEventListener(type, listener) { this.listeners.get(type)?.delete(listener) }
  postMessage(request, buffers = []) {
    const copy = structuredClone(request, { transfer: buffers }); this.received.push(copy)
    queueMicrotask(() => { if (!this.terminated) this.owner.handle(copy) })
  }
  terminate() { this.terminated++; this.owner.dispose() }
}
const measurer = { measure: text => [...text].reduce((width, character) => width + (character.codePointAt(0) > 127 ? 11 : 6), 0) }
function fixture() {
  const model = createBlankDocument(); model.id = 'pagination-worker'
  model.page = { width: 280, height: 230, marginTop: 20, marginBottom: 20, marginLeft: 20, marginRight: 20 }
  model.blocks = Array.from({ length: 8 }, (_, index) => { const block = createParagraph(('中文 e\u0301 😀 mixed line ' + index + ' ').repeat(4)); block.id = 'p-' + index; return block })
  const table = createParagraph(); table.id = 'table'; table.type = 'table'; table.runs = []; table.metadata.table = createTable(8, 2)
  table.metadata.table.headerRowCount = 1
  for (const [rowIndex, row] of table.metadata.table.rows.entries()) for (const [column, cell] of row.cells.entries()) cell.blocks = [createParagraph('Cell ' + rowIndex + ':' + column)]
  model.blocks.splice(2, 0, table)
  return model
}
function client(model, options = {}, transport = new Transport()) {
  const pagination = new DocumentPaginationClient({ documentId: model.id, modelRevision: 4, ...options }, () => transport)
  return { pagination, transport }
}

test('complete Worker geometry agrees with the shared engine and retains its model and real measurements between runs', async () => {
  const model = fixture(), before = structuredClone(model), { pagination, transport } = client(model)
  try {
    await pagination.begin(reactive(model), measurer)
    const first = await pagination.layout(measurer, () => false), requests = transport.received.filter(message => message.type === 'answers').length
    assert.deepEqual(first.layout, layoutDocument(model, measurer)); assert.ok(first.layout.pages.length > 1)
    assertDocumentPaginationMetrics(first.metrics)
    const second = await pagination.layout(measurer, () => false)
    assert.deepEqual(second.layout, first.layout)
    assert.equal(transport.received.filter(message => message.type === 'answers').length, requests)
    assert.equal(transport.received.filter(message => message.type === 'begin').length, 1)
    assert.ok(second.metrics.passes > first.metrics.passes); assert.deepEqual(model, before)
  } finally { pagination.dispose() }
  assert.equal(transport.terminated, 1); assert.ok([...transport.listeners.values()].every(listeners => listeners.size === 0))
})

test('optional pending text input never publishes discovery geometry and is refreshed in the next outer pass', async () => {
  const model = fixture(); let ready = false
  const prepared = { ...measurer, bidi: text => ready ? { text, levels: new Uint8Array(text.length), baseLevels: new Uint8Array(text.length), paragraphLevel: 0 } : undefined }
  const { pagination, transport } = client(model)
  try {
    await pagination.begin(model, prepared)
    assert.deepEqual(await pagination.layout(prepared, () => !ready), {})
    assert.equal(transport.responses.filter(response => response.type === 'result').length, 0)
    ready = true
    const result = await pagination.layout(prepared, () => false)
    assert.deepEqual(result.layout, layoutDocument(model, prepared))
    assert.equal(transport.responses.filter(response => response.type === 'result').length, 1)
    assert.ok(result.metrics.measurementRequests > 0)
  } finally { pagination.dispose() }
})

test('a standalone model without a persisted ID uses its compute owner and preserves the complete author graph', async () => {
  const model = fixture(); delete model.id
  const before = structuredClone(model), { pagination, transport } = client(model, { documentId: 'standalone-layout-owner' })
  try {
    await pagination.begin(model, measurer)
    assertDocumentPaginationRequest(transport.received[0])
    assert.equal(transport.received[0].model.id, 'standalone-layout-owner')
    const result = await pagination.layout(measurer, () => false)
    assert.deepEqual(result.layout, layoutDocument(model, measurer))
    assert.deepEqual(model, before)
    assert.equal(Object.hasOwn(model, 'id'), false)
  } finally { pagination.dispose() }
})

test('graph capture preserves aliasing, cycles, sparse arrays and overlapping typed views without detaching their owner', async () => {
  const buffer = new ArrayBuffer(96), whole = new Float64Array(buffer), bytes = new Uint8Array(buffer, 8, 8), node = { whole, bytes }
  whole[1] = 42; node.self = node
  const sparse = new Array(3); sparse[2] = node
  const source = { node, alias: node, sparse, map: new Map([[node, new Set([node])]]) }
  const captured = await captureDocumentGraph(source, { maximumBytes: 64_000, checkCurrent() {} })
  const value = structuredClone(captured.value, { transfer: captured.buffers })
  assert.equal(value.node, value.alias); assert.equal(value.node.self, value.node)
  assert.equal(value.map.get(value.node).has(value.node), true); assert.equal(0 in value.sparse, false)
  assert.equal(value.node.whole.buffer, value.node.bytes.buffer); assert.equal(value.node.bytes.byteOffset, 8)
  assert.equal(value.node.whole[1], 42); assert.equal(buffer.byteLength, 96)
  assert.equal(captured.metrics.bufferBytes, 96); assert.equal(captured.metrics.bufferCopies, 1)
  assert.equal(captured.buffers[0].byteLength, 0)
})

test('untrusted graph accessors and classes are rejected before they can execute, and slices check cancellation', async () => {
  let reads = 0
  const accessor = Object.defineProperty({}, 'value', { enumerable: true, get() { reads++; return 1 } })
  await assert.rejects(() => captureDocumentGraph(accessor, { maximumBytes: 1000, checkCurrent() {} }), error => error.code === 'DOC_PAGINATION_INVALID_INPUT')
  assert.equal(reads, 0)
  class TypedSubclass extends Uint8Array {}
  await assert.rejects(() => captureDocumentGraph(new TypedSubclass(8), { maximumBytes: 1000, checkCurrent() {} }))
  await assert.rejects(() => captureDocumentGraph(new Uint8Array(1001), { maximumBytes: 1000, checkCurrent() {} }), error => error.code === 'DOC_PAGINATION_MEMORY_LIMIT')
  let checks = 0
  await assert.rejects(() => captureDocumentGraph({ text: 'x' }, { maximumBytes: 1000, checkCurrent() { if (++checks > 1) throw new Error('cancelled') } }), /cancelled/)
})

test('native view and collection fields cannot run overridden getters before graph admission', async () => {
  let reads = 0
  const trap = () => { reads++; throw new Error('custom getter executed') }
  class TypedSubclass extends Uint8Array { get buffer() { return trap() } }
  class ViewSubclass extends DataView { get buffer() { return trap() } }
  class MapSubclass extends Map { get size() { return trap() } }
  class SetSubclass extends Set { get size() { return trap() } }
  class DateSubclass extends Date { getTime() { return trap() } }
  const values = [new TypedSubclass(8), new ViewSubclass(new ArrayBuffer(8)), new MapSubclass(), new SetSubclass(), new DateSubclass()]
  for (const [value, field] of [[new Uint8Array(8), 'buffer'], [new DataView(new ArrayBuffer(8)), 'byteLength'],
    [new Map(), 'size'], [new Set(), 'values'], [new Date(), 'getTime'], [new ArrayBuffer(8), 'byteLength']]) {
    Object.defineProperty(value, field, { get: trap }); values.push(value)
  }
  for (const value of values) await assert.rejects(() => captureDocumentGraph(value, { maximumBytes: 1000, checkCurrent() {} }),
    error => error.code === 'DOC_PAGINATION_INVALID_INPUT')
  assert.equal(reads, 0)
})

test('worker and client reject malformed contexts, meter values, revisions and unavailable result budgets', async () => {
  const model = fixture(), context = { protocol: 2, ownerId: 'owner', documentId: model.id, modelRevision: 0, requestId: 1 }
  const metrics = { estimatedBytes: 0, controlBytes: 0, bufferBytes: 0, bufferCopies: 0 }
  const begin = { ...context, type: 'begin', model, input: metrics, maximumBytes: 10000, capabilities: ['measure'] }
  for (const input of [{ ...begin, modelRevision: -1 }, { ...begin, input: { ...metrics, estimatedBytes: NaN } },
    { ...begin, capabilities: ['measure', 'measure'] }, { ...begin, model: { ...model, id: 'other' } },
    { ...context, type: 'answers', epoch: 1, batch: 1, answers: [], externalPending: false, metrics }]) assert.throws(() => assertDocumentPaginationRequest(input))
  const responses = []; let closed = 0
  const worker = createDocumentPaginationWorker(response => responses.push(response), () => closed++)
  worker.handle(null); assert.equal(responses[0].type, 'error'); assert.equal(responses[0].code, 'DOC_PAGINATION_PROTOCOL'); assert.equal(closed, 1)
  const { pagination, transport } = client(model, { maximumPaginationBytes: 64 })
  await assert.rejects(() => pagination.begin(model, measurer), error => error.code === 'DOC_PAGINATION_MEMORY_LIMIT')
  assert.equal(transport.terminated, 1)
})

test('abort, stale ownership and timeout terminate the real owner and clear all message listeners', async () => {
  for (const reason of ['abort', 'stale', 'timeout']) {
    const model = fixture(), signal = new AbortController(); let current = true
    const { pagination, transport } = client(model, { signal: signal.signal, isCurrent: () => current,
      ...(reason === 'timeout' ? { deadline: performance.now() + 1 } : {}) })
    if (reason === 'abort') signal.abort()
    if (reason === 'stale') current = false
    if (reason === 'timeout') await new Promise(resolve => setTimeout(resolve, 5))
    await assert.rejects(() => pagination.begin(model, measurer), error => error.code === (reason === 'stale' ? 'DOC_TEXT_STALE' : reason === 'timeout' ? 'DOC_TEXT_TIMEOUT' : 'DOC_TEXT_CANCELLED'))
    assert.equal(transport.terminated, 1); assert.ok([...transport.listeners.values()].every(listeners => listeners.size === 0))
  }
})
