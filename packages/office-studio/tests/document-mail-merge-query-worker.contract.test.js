import assert from 'node:assert/strict'
import { test } from 'vitest'
import { queryDocumentMailMergeDataInWorker } from '../src/features/document/services/document-mail-merge-query-worker.ts'
import { executeMailMergeRustPacket as executeDocumentMailMergeQueryPacket, loadMailMergeQueryRust } from './helpers/document-mail-merge-rust.js'
import { executeDocumentMailMergeQueryPacket as executePacket } from '../src/features/document/services/document-mail-merge-query-packet.ts'
import { encodeFormulaValues } from '../src/compute/formula-value-buffer.ts'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'
import { parseDocumentMailMergeQuery, normalizeDocumentMailMergeQuery } from '../src/features/document/services/document-mail-merge-query.ts'

// Deferred drafts: this transport double exercises the production packet
// decoder and transfer ownership. Actual browser Worker scheduling is separate.
function port(execute = executeDocumentMailMergeQueryPacket) {
  const state = { closed: 0, sent: 0, detached: false }
  const worker = {
    onmessage: null, onerror: null, onmessageerror: null,
    terminate() { state.closed++ },
    postMessage(packet, transfer) {
      state.sent++
      const received = structuredClone(packet, { transfer })
      state.detached = transfer.every(buffer => buffer.byteLength === 0)
      void execute(received, () => {}).then(result => {
        const value = structuredClone(result, { transfer: [result.indices.buffer] })
        worker.onmessage?.({ data: value })
      }, error => worker.onmessage?.({ data: { type: 'error', context: received.context,
        error: { code: 'MAIL_MERGE_QUERY_FAILED', message: error.message } } }))
    },
  }
  return { worker, state }
}
const data = { version: 1, fields: ['Name', 'Amount'], records: [['A', 2], ['B', 9], ['C', null], ['D', 9]] }
const query = parseDocumentMailMergeQuery('SELECT * FROM source WHERE Amount IS NOT NULL ORDER BY Amount DESC')

test('native query transfers packed values and resolves indices to untouched source rows', async () => {
  const { worker, state } = port(), before = structuredClone(data), measured = []
  const result = await queryDocumentMailMergeDataInWorker(data, query, { unitId: 'template', baseRevision: 4,
    assertCurrent() {}, workerFactory: () => worker, onMetrics: value => measured.push(value) })
  assert.deepEqual(result.records, [data.records[1], data.records[3], data.records[0]])
  assert.equal(result.records[0], data.records[1], 'the Worker returns source identities, not a second authoritative dataset')
  assert.deepEqual(data, before)
  assert.equal(state.sent, 1); assert.equal(state.detached, true); assert.equal(state.closed, 1)
  assert.equal(worker.onmessage, null)
  assert.equal(measured[0].transport.inputTransfers, 4)
  assert.equal(measured[0].transport.outputBytes, 12)
  assert.equal(measured[0].boundary.inputCopies, 6)
  assert.ok(measured[0].boundary.inputBytes > 0, 'prepared arrays are copied into retained Rust buffers')
  assert.equal(measured[0].boundary.outputCopies, 1)
  assert.equal(measured[0].boundary.outputBytes, 12)
  assert.equal(measured[0].boundary.rustBufferClones, 0)
})

test('a cancelled native query terminates its Worker and never publishes results', async () => {
  let release
  const { worker, state } = port(async (packet, check) => {
    await new Promise(resolve => { release = resolve })
    return executeDocumentMailMergeQueryPacket(packet, check)
  })
  const controller = new AbortController()
  const pending = queryDocumentMailMergeDataInWorker(data, query, { unitId: 'template', baseRevision: 4,
    signal: controller.signal, assertCurrent() {}, workerFactory: () => worker })
  while (!state.sent) await new Promise(resolve => setTimeout(resolve, 0))
  controller.abort(new Error('cancel native query'))
  await assert.rejects(pending, /cancel native query/)
  assert.equal(state.closed, 1); assert.equal(worker.onmessage, null)
  release()
})

test('mismatched revisions and duplicate output rows are rejected', async () => {
  for (const corrupt of [result => { result.context.baseRevision++ }, result => { result.indices = new Uint32Array([0, 0, 1]) }]) {
    const { worker, state } = port(async (packet, check) => { const result = await executeDocumentMailMergeQueryPacket(packet, check); corrupt(result); return result })
    await assert.rejects(queryDocumentMailMergeDataInWorker(data, query, { unitId: 'template', baseRevision: 4,
      assertCurrent() {}, workerFactory: () => worker }), /版本不匹配|重复记录/)
    assert.equal(state.closed, 1)
  }
})

test('hand-built query trees cannot bypass grammar, depth, literal or list budgets', () => {
  assert.throws(() => normalizeDocumentMailMergeQuery({ table: 'source', order: [], where: {
    kind: 'compare', left: { column: 'Name' }, operator: 'EXEC', right: { value: 'ignored' },
  } }), /比较符/)
  const cycle = { kind: 'not' }; cycle.child = cycle
  assert.throws(() => normalizeDocumentMailMergeQuery({ table: 'source', order: [], where: cycle }), /条件树/)
  assert.throws(() => normalizeDocumentMailMergeQuery({ table: 'source', order: [], where: {
    kind: 'in', left: { column: 'Name' }, negate: false, values: Array.from({ length: 513 }, () => ({ value: 1 })),
  } }), /条件/)
  assert.throws(() => normalizeDocumentMailMergeQuery({ table: 'source', order: [], where: {
    kind: 'compare', left: { column: 'Name' }, operator: '=', right: { value: 'x'.repeat(32769) },
  } }), /预算/)
})

test('cancellation after a Rust slice frees the retained owner and publishes no result', async () => {
  const loaded = await loadMailMergeQueryRust(), numbers = Array.from({ length: 12_000 }, (_, index) => index)
  const values = await encodeFormulaValues(numbers, 64 * 1024 * 1024, () => {}, async () => {})
  const context = createWasmTaskControl('filter', 'cancel-retained-query', 'document', 1,
    { maxInputBytes: 64 * 1024 * 1024, maxOutputBytes: numbers.length * 4, maxWorkingBytes: 64 * 1024 * 1024 })
  let created = false, freed = 0, slices = 0
  const module = { ...loaded.module, create_mail_merge_query(...args) {
    created = true
    const owner = loaded.module.create_mail_merge_query(...args)
    return { step(budget) { slices++; return owner.step(budget) }, progress: () => owner.progress(), finish: () => owner.finish(),
      free() { freed++; owner.free() } }
  } }
  await assert.rejects(executePacket({ operation: 'mailMergeQuery', context, fields: ['Amount'], rowCount: numbers.length, values,
    query: parseDocumentMailMergeQuery('SELECT * FROM source ORDER BY Amount DESC') }, () => {
    if (created && slices) throw new Error('cancel after Rust slice')
  }, { ...loaded, module }), /cancel after Rust slice/)
  assert.equal(slices, 1, 'cancellation is observed between bounded Rust steps')
  assert.equal(freed, 1, 'the failure path releases the retained arrays')
})
