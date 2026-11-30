import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'

// Drafts only; the complete implementation enters one later validation phase.
let server, matcher, protocol, engine, service, task
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  matcher = await server.ssrLoadModule('/packages/office-studio/src/features/document/compute/document-text-matcher.ts')
  protocol = await server.ssrLoadModule('/packages/office-studio/src/features/document/compute/document-text-search-protocol.ts')
  engine = await server.ssrLoadModule('/packages/office-studio/src/features/document/compute/document-text-search-engine.ts')
  service = await server.ssrLoadModule('/packages/office-studio/src/features/document/compute/document-text-search-service.ts')
  task = await server.ssrLoadModule('/packages/office-studio/src/platform/wasm/task-protocol.ts')
})
afterAll(() => server?.close())
const scope = (text, from = 0, to = text.length) => ({ text, from, to })
function request(scopes, query, options = {}, maxResults = 100) {
  const context = task.createWasmTaskControl('documentSearch', 'search-request', 'search-unit', 7)
  const prepared = protocol.prepareDocumentTextSearchBuffers(scopes, context, maxResults)
  return { type: 'document-text-search', context, text: prepared.text, scopes: prepared.scopes, query, options, maxResults, deadline: Date.now() + 10000 }
}
function fakeWorkerFactory({ delay = 0, response = value => value } = {}) {
  const workers = []
  const factory = () => {
    const worker = { terminated: false, onmessage: null, onerror: null, onmessageerror: null,
      terminate() { this.terminated = true },
      postMessage(value, transfer) {
        const input = structuredClone(value, { transfer })
        setTimeout(() => {
          if (this.terminated) return
          try {
            const result = engine.executeDocumentTextSearchBatch(protocol.requireDocumentTextSearchRequest(input))
            const output = response(structuredClone({ type: 'success', context: input.context, ...result }, { transfer: [result.ranges.buffer] }))
            this.onmessage?.({ data: output })
          } catch (error) { this.onmessage?.({ data: { type: 'error', context: input.context, error: { code: 'TEST_WORKER_FAILED', message: error.message } } }) }
        }, delay)
      },
    }
    workers.push(worker); return worker
  }
  return { factory, workers }
}

test('UTF-16 batch transfer preserves supplementary and unpaired code units and scoped offsets', () => {
  const sources = [scope('A😀B\ud800C'), scope('alpha alpha', 6)]
  const input = request(sources, 'alpha'), moved = structuredClone(input, { transfer: [input.text.buffer, input.scopes.buffer] })
  assert.equal(input.text.byteLength, 0); assert.equal(input.scopes.byteLength, 0)
  assert.equal(protocol.documentTextSearchString(moved.text, 0, sources[0].text.length), sources[0].text)
  assert.deepEqual([...engine.executeDocumentTextSearchBatch(protocol.requireDocumentTextSearchRequest(moved)).ranges], [1, 6, 11])
})

test('literal punctuation, Unicode case folding and whole-word segmentation share the synchronous matcher', () => {
  const cases = [
    { text: 'a.b aXb A.B', query: 'a.b', options: {} },
    { text: 'Kelvin Kelvin kelvins', query: 'kelvin', options: { wholeWord: true, locale: 'en-US' } },
    { text: '😀x😀', query: '😀', options: { caseSensitive: true } },
    { text: '中文文字 中文', query: '中文', options: { wholeWord: true, locale: 'zh-CN' } },
  ]
  for (const sample of cases) {
    const output = engine.executeDocumentTextSearchBatch(request([scope(sample.text)], sample.query, sample.options)).ranges
    const expected = [...matcher.createDocumentTextSearcher(sample.query, sample.options)(sample.text)].flatMap(range => [0, range.start, range.end])
    assert.deepEqual([...output], expected)
  }
})

test('whole-word mode accepts one complete segment and does not join adjacent words into a match', () => {
  const text = 'red blue red-blue red'
  const options = { wholeWord: true, locale: 'en-US' }
  assert.deepEqual([...matcher.createDocumentTextSearcher('red blue', options)(text)], [])
  assert.deepEqual([...engine.executeDocumentTextSearchBatch(request([scope(text)], 'red blue', options)).ranges], [])
  assert.deepEqual([...engine.executeDocumentTextSearchBatch(request([scope(text)], 'red', options)).ranges], [0, 0, 3, 0, 9, 12, 0, 18, 21])
  assert.deepEqual([...matcher.createDocumentTextSearcher('red blue')(text)], [{ start: 0, end: 8 }])
})

test('invalid surrogate selections and altered task identity or descriptor gaps are rejected', () => {
  assert.throws(() => request([scope('😀', 1)], 'x'), /UTF-16/)
  const input = request([scope('alpha')], 'alpha')
  assert.throws(() => protocol.requireDocumentTextSearchRequest({ ...input, context: { ...input.context, kind: 'sort' } }), /协议|计算域/)
  input.scopes[0] = 1
  assert.throws(() => protocol.requireDocumentTextSearchRequest(input), /索引/)
})

test('input, output and working budgets admit before allocating a batch and limits do not truncate results', () => {
  const context = task.createWasmTaskControl('documentSearch', 'budget-request', 'unit', 0, { maxInputBytes: 4 })
  assert.throws(() => protocol.prepareDocumentTextSearchBuffers([scope('alpha')], context, 10), /内存预算/)
  assert.throws(() => engine.executeDocumentTextSearchBatch(request([scope('x x x')], 'x', {}, 2)), /结果超过/)
})

test('deadline failure never returns a partial range buffer', () => {
  const input = request([scope('alpha')], 'alpha'); input.deadline = Date.now() - 1
  assert.throws(() => engine.executeDocumentTextSearchBatch(input), /截止/)
})

test('Worker metrics distinguish source preparation, string decode, transfers and result assembly from WASM copies', () => {
  const input = request([scope('alpha alpha')], 'alpha'), output = engine.executeDocumentTextSearchBatch(input)
  assert.equal(output.metrics.preparation.textBufferCopyBytes, 22)
  assert.equal(output.metrics.preparation.descriptorBufferCopyBytes, 16)
  assert.equal(output.metrics.worker.decodedTextCopyBytes, 22)
  assert.equal(output.metrics.worker.resultAssemblyCopyBytes, 24)
  assert.equal(output.metrics.transport.inputBytes, 38)
  assert.equal(output.metrics.transport.outputBytes, 24)
  assert.ok(Object.values(output.metrics.boundary).every(value => value === 0))
})

test('compute service checks transferred result identity and preserves result order without leaking a Worker', async () => {
  const fake = fakeWorkerFactory(), compute = new service.DocumentTextSearchComputeService(fake.factory)
  try {
    const output = await compute.run([scope('alpha'), scope('x alpha')], 'alpha', { unitId: 'unit', revision: 4 })
    assert.deepEqual([...output.ranges], [0, 0, 5, 1, 2, 7]); assert.equal(fake.workers[0].terminated, true)
  } finally { compute.dispose() }
})

test('a stale owner rejects an otherwise valid response and always releases its Worker', async () => {
  const fake = fakeWorkerFactory({ delay: 5 }), compute = new service.DocumentTextSearchComputeService(fake.factory)
  let current = true
  const pending = compute.run([scope('alpha')], 'alpha', { unitId: 'unit', assertCurrent: () => { if (!current) throw new DOMException('stale owner', 'AbortError') } })
  current = false
  await assert.rejects(pending, /stale owner/); assert.equal(fake.workers[0].terminated, true); compute.dispose()
})

test('cancel and dispose affect only the owning task while another owner completes', async () => {
  const first = fakeWorkerFactory({ delay: 20 }), second = fakeWorkerFactory({ delay: 5 })
  const one = new service.DocumentTextSearchComputeService(first.factory), two = new service.DocumentTextSearchComputeService(second.factory)
  const abort = new AbortController()
  const a = one.run([scope('alpha')], 'alpha', { unitId: 'same-id', signal: abort.signal })
  const b = two.run([scope('alpha')], 'alpha', { unitId: 'same-id' })
  abort.abort(); await assert.rejects(a, error => error.name === 'AbortError')
  assert.deepEqual([...(await b).ranges], [0, 0, 5]); assert.equal(first.workers[0].terminated, true)
  one.dispose(); two.dispose()
})

test('altered context, duplicate ranges and invented copy metrics reject atomically', async () => {
  const changes = [
    value => ({ ...value, context: { ...value.context, baseRevision: 100 } }),
    value => ({ ...value, ranges: new Uint32Array([0, 0, 5, 0, 0, 5]) }),
    value => ({ ...value, metrics: { ...value.metrics, boundary: { ...value.metrics.boundary, inputCopies: 1 } } }),
  ]
  for (const response of changes) {
    const fake = fakeWorkerFactory({ response }), compute = new service.DocumentTextSearchComputeService(fake.factory)
    await assert.rejects(compute.run([scope('alpha')], 'alpha', { unitId: 'unit' }))
    assert.equal(fake.workers[0].terminated, true); compute.dispose()
  }
})

test('queue admission rejects a third simultaneous task and disposal rejects all outstanding work', async () => {
  const fake = fakeWorkerFactory({ delay: 100 }), compute = new service.DocumentTextSearchComputeService(fake.factory)
  const pending = [compute.run([scope('alpha')], 'alpha', { unitId: 'one' }), compute.run([scope('alpha')], 'alpha', { unitId: 'two' })]
  await assert.rejects(compute.run([scope('alpha')], 'alpha', { unitId: 'three' }), /超过两个/)
  compute.dispose(); await Promise.all(pending.map(value => assert.rejects(value, error => error.name === 'AbortError')))
  assert.ok(fake.workers.every(value => value.terminated))
})
