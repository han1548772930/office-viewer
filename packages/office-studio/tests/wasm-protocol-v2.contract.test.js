import assert from 'node:assert/strict'
import { afterEach, beforeEach, test, vi } from 'vitest'
import { createWasmTaskControl, isWasmTaskControl, isWasmTaskMetrics, matchesWasmTaskControl, requireIndependentOutput, serializeWasmError } from '../src/platform/wasm/task-protocol.ts'
import { initializeParserWasm, initializeWriterWasm } from '../src/parser/wasm-modules.ts'
import { initializeComputeWasm } from '../src/compute/wasm.worker.ts'
import { OfficeComputeClient } from '../src/compute/client.ts'
import { parseOfficeFile, resetParser, createOfficeParserClient } from '../src/services/wasmAdapter.ts'
import { exportOfficeModel, resetOfficeWriter, createOfficeWriterClient } from '../src/services/exportService.ts'
import { OfficeConversionService } from '../src/api/office-conversion.ts'
import { needsNativeWriterSnapshot } from '../src/parser/export-contracts.ts'
import { estimateTaskMemory } from '../src/compute/tasks.ts'
import { createBlankDocument, createBlankWorkbook } from '../src/domain/model.ts'

// Protocol/client drafts. Test execution is deferred until implementation completes.
const workers = []
class WorkerPort {
  onmessage = null
  onerror = null
  onmessageerror = null
  terminated = false
  messages = []
  constructor() { workers.push(this) }
  postMessage(message, transfer = []) { this.messages.push(structuredClone(message, { transfer })) }
  terminate() { this.terminated = true }
  send(data, transfer) { this.onmessage?.({ data: transfer === undefined ? data : structuredClone(data, { transfer }) }) }
}
const copies = extra => ({ inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0,
  rustBufferClones: 0, controlDtoConversions: 2, jsonConversions: 0, ...extra })
const transport = extra => ({ inputTransfers: 0, inputBytes: 0, outputTransfers: 0, outputBytes: 0, structuredResultMessages: 0, ...extra })
const memory = () => new WebAssembly.Memory({ initial: 1 })

test('UTF-8 preparation is counted independently of buffer copies and transfers', () => {
  const metrics = { elapsedMs: 0, boundary: copies({ inputCopies: 1, inputBytes: 10 }), transport: transport(),
    encoding: { utf8Conversions: 1, utf8Bytes: 10 } }
  assert.equal(isWasmTaskMetrics(metrics), true)
  for (const encoding of [null, { utf8Conversions: -1, utf8Bytes: 10 }, { utf8Conversions: 1, utf8Bytes: NaN },
    { utf8Conversions: 1, utf8Bytes: 10, unknown: 0 }]) assert.equal(isWasmTaskMetrics({ ...metrics, encoding }), false)
  const { encoding: _encoding, ...otherTask } = metrics
  assert.equal(isWasmTaskMetrics(otherTask), true)
})
const task = () => ({ kind: 'aggregate', values: new Float64Array([4, 7, 9]), states: new Uint8Array([1, 1, 1]) })
const statistics = { numericCount: 3, nonEmptyCount: 3, emptyCount: 0, errorCount: 0, invalidNumericCount: 0,
  sum: 20, mean: 20 / 3, min: 4, max: 9, populationVariance: 38 / 9, sampleVariance: 19 / 3,
  sampleStandardDeviation: Math.sqrt(19 / 3), overflowed: false }
const flush = async () => { await Promise.resolve(); await Promise.resolve(); await Promise.resolve() }
function deferred() {
  let resolve, reject
  const promise = new Promise((yes, no) => { resolve = yes; reject = no })
  return { promise, resolve, reject }
}
function aggregateResult(request) {
  const measured = estimateTaskMemory(request.task)
  return { type: 'result', context: request.context, engineVersion: '2.0.0', output: { kind: 'aggregate', statistics },
    metrics: { elapsedMs: 1, ...measured, boundary: copies({ inputCopies: 2, inputBytes: 27 }),
      transport: transport({ inputTransfers: 2, inputBytes: 27, structuredResultMessages: 1 }) } }
}
function chartTask() {
  return { kind: 'chartStatistics', values: new Float64Array([4, 7, 9]), states: new Uint8Array([1, 1, 1]),
    categoryIds: new Uint32Array([0, 1, 2]), params: { rowCount: 3, columnCount: 1, categoryCount: 3,
      series: [{ field: 7, seriesPosition: 0, column: 0 }], jobs: [
        { kind: 'histogram', seriesIndex: 0, slot: 2, binning: { mode: 'count', count: 2 } },
        { kind: 'boxplot', seriesIndex: 0, slot: 5, quartileMethod: 'inclusive', whiskerMultiplier: 1.5 },
      ] } }
}
function chartResult(request) {
  const measured = estimateTaskMemory(request.task)
  const output = { kind: 'chartStatistics', values: new Float64Array([4, 6.5, 6.5, 9, 4, 5.5, 7, 8, 9]),
    indices: new Uint32Array([1, 1, 1, 2]), segments: [
      { kind: 'histogram', jobIndex: 0, field: 7, seriesPosition: 0, slot: 2, valueOffset: 0, valueLength: 4,
        indexOffset: 0, indexLength: 4, validSampleCount: 3, available: true },
      { kind: 'boxplot', jobIndex: 1, field: 7, seriesPosition: 0, slot: 5, valueOffset: 4, valueLength: 5,
        indexOffset: 4, indexLength: 0, validSampleCount: 3, available: true },
    ] }
  return { type: 'result', context: request.context, engineVersion: '2.0.0', output,
    metrics: { elapsedMs: 1, ...measured, boundary: copies({ inputCopies: 3, inputBytes: 39, outputCopies: 2, outputBytes: 88 }),
      transport: transport({ inputTransfers: 3, inputBytes: 39, outputTransfers: 2, outputBytes: 88, structuredResultMessages: 1 }) } }
}
function ready(worker) { worker.send({ type: 'ready', protocolVersion: 2, engineVersion: '2.0.0' }) }

beforeEach(() => {
  workers.length = 0
  vi.stubGlobal('Worker', WorkerPort)
  vi.stubGlobal('window', { location: { href: 'https://office.test/' } })
})
afterEach(() => { resetParser(); resetOfficeWriter(); vi.useRealTimers(); vi.unstubAllGlobals() })

test('controls reject old versions, unknown keys, unsafe revisions and altered budgets', () => {
  const context = createWasmTaskControl('parse', 'parse-1', 'document-1', 7)
  assert.equal(isWasmTaskControl(context), true)
  for (const value of [{ ...context, protocolVersion: 1 }, { ...context, baseRevision: Number.MAX_SAFE_INTEGER + 1 },
    { ...context, oldRequestId: 'parse-1' }, { ...context, budget: { ...context.budget, extra: 1 } }]) assert.equal(isWasmTaskControl(value), false)
  assert.equal(matchesWasmTaskControl({ ...context, budget: { ...context.budget, maxInputBytes: 1 } }, context), false)
  const oldError = JSON.stringify({ ok: false, error: { code: 'OLD_ERROR', message: 'old result' } })
  assert.equal(serializeWasmError(oldError, { code: 'NEW_FAILURE', message: 'failed' }).code, 'NEW_FAILURE')
})

test('module initializers require protocol 2 interfaces and a real memory handle', async () => {
  await assert.rejects(() => initializeParserWasm({ default: async () => ({}), parse_office: () => '{}' }), error => error.code === 'WASM_API_MISSING')
  await assert.rejects(() => initializeWriterWasm({ default: async () => ({}), write_office: () => ({ bytes: [] }) }), error => error.code === 'WASM_API_MISSING')
  const writer = { default: async () => ({ memory: memory() }), writer_protocol_version: () => 2,
    writer_formats: () => ['xlsx', 'csv', 'tsv', 'docx', 'pdf'], write_office_utf8: async () => ({}),
    create_pdf_writer_utf8() { throw new Error('Unused PDF fixture entry') },
    inspect_package_signatures_with_references() {}, inspect_signature_certificates() {}, inspect_signature_crl() {}, inspect_signature_ocsp() {},
    create_signature_ocsp_query() {}, inspect_signature_timestamp() {},
    prepare_package_signature() {}, prepare_package_archive_timestamp_with_references() {}, remove_package_signatures() {},
    decode_signature_private_key() {}, decode_signature_pkcs12() {} }
  assert.equal((await initializeWriterWasm(writer)).module, writer)
  const { decode_signature_private_key: _key, ...missingKey } = writer
  await assert.rejects(() => initializeWriterWasm(missingKey), error => error.code === 'WASM_API_MISSING')
  const { inspect_signature_crl: _crl, ...missingCrl } = writer
  await assert.rejects(() => initializeWriterWasm(missingCrl), error => error.code === 'WASM_API_MISSING')
  const { inspect_signature_ocsp: _ocsp, ...missingOcsp } = writer
  await assert.rejects(() => initializeWriterWasm(missingOcsp), error => error.code === 'WASM_API_MISSING')
  const { create_signature_ocsp_query: _query, ...missingOcspQuery } = writer
  await assert.rejects(() => initializeWriterWasm(missingOcspQuery), error => error.code === 'WASM_API_MISSING')
  const { inspect_signature_timestamp: _timestamp, ...missingTimestamp } = writer
  await assert.rejects(() => initializeWriterWasm(missingTimestamp), error => error.code === 'WASM_API_MISSING')
  const { prepare_package_archive_timestamp_with_references: _archive, ...missingArchive } = writer
  await assert.rejects(() => initializeWriterWasm(missingArchive), error => error.code === 'WASM_API_MISSING')
  const { inspect_package_signatures_with_references: _references, ...staleSignatureReader } = writer
  await assert.rejects(() => initializeWriterWasm({ ...staleSignatureReader, inspect_package_signatures() {} }), error => error.code === 'WASM_API_MISSING')
  const { write_office_utf8: _utf8, ...oldStringWriter } = writer
  await assert.rejects(() => initializeWriterWasm({ ...oldStringWriter, write_office: async () => ({}) }), error => error.code === 'WASM_API_MISSING')
  await assert.rejects(() => initializeWriterWasm({ ...writer, writer_protocol_version: () => 1 }), error => error.code === 'WASM_PROTOCOL_MISMATCH')
  const { writer_formats: _formats, ...staleWriter } = writer
  await assert.rejects(() => initializeWriterWasm(staleWriter), error => error.code === 'WASM_API_MISSING')
  await assert.rejects(() => initializeWriterWasm({ ...writer, writer_formats: () => ['xlsx', 'docx'] }), error => error.code === 'WASM_API_MISSING')
  const { create_pdf_writer_utf8: _pdf, ...missingPdf } = writer
  await assert.rejects(initializeWriterWasm({ ...missingPdf, create_pdf_writer() {} }), error => error.code === 'WASM_API_MISSING')
  await assert.rejects(() => initializeWriterWasm(missingPdf), error => error.code === 'WASM_API_MISSING')
  await assert.rejects(() => initializeWriterWasm({ ...writer, writer_formats: () => ['xlsx', 'csv', 'tsv', 'docx'] }), error => error.code === 'WASM_API_MISSING')
  const parser = { default: async () => ({ memory: memory() }), parser_protocol_version: () => 1, parse_office: async () => ({}), normalize_document_snapshot: async () => ({}) }
  await assert.rejects(() => initializeParserWasm(parser), error => error.code === 'WASM_PROTOCOL_MISMATCH')
  const compute = { default: async () => ({ memory: memory() }), compute_protocol_version: () => 1, compute_version: () => '1.0.0',
    compute_yield: async () => {}, create_numeric_aggregate() {}, create_numeric_sort() {}, create_numeric_filter() {}, create_chart_statistics() {}, create_slicer_members() {},
    create_office_password() { throw new Error('Unused Office password fixture entry') },
    create_checkbox_cells() { throw new Error('Unused checkbox fixture entry') },
    create_validation_list_query() { throw new Error('Unused list-query fixture entry') },
    create_mail_merge_query() { throw new Error('Unused mail-merge query fixture entry') },
    create_document_grammar() { throw new Error('Unused document-grammar fixture entry') },
    create_formula_numeric() { throw new Error('Unused formula-numeric fixture entry') },
    create_linear_program() { throw new Error('Unused linear program fixture entry') },
    create_goal_seek() { throw new Error('Unused goal-seek fixture entry') },
    create_sheet_range_cursor() { throw new Error('Unused sheet-range fixture entry') },
    project_sheet_cell_metadata() { throw new Error('Unused cell metadata fixture entry') },
    create_pivot_aggregate_table() { throw new Error('Unused pivot fixture entry') },
    create_sparkline_samples() { throw new Error('Unused sparkline fixture entry') },
    create_text_to_columns() { throw new Error('Unused text-to-columns fixture entry') },
    create_remove_duplicates() { throw new Error('Unused remove-duplicates fixture entry') },
    create_drawingml_effects() { throw new Error('Unused DrawingML fixture entry') },
    create_document_bidi() { throw new Error('Unused document-bidi fixture entry') },
    create_document_shaping() { throw new Error('Unused document-shaping fixture entry') } }
  await assert.rejects(() => initializeComputeWasm(compute), error => error.code === 'COMPUTE_PROTOCOL_MISMATCH')
  const { create_chart_statistics: _chart, ...incompleteCompute } = compute
  await assert.rejects(() => initializeComputeWasm({ ...incompleteCompute, compute_protocol_version: () => 2 }),
    error => error.code === 'COMPUTE_WASM_API_MISSING')
  const { create_validation_list_query: _listQuery, ...missingQuery } = compute
  await assert.rejects(() => initializeComputeWasm({ ...missingQuery, compute_protocol_version: () => 2 }),
    error => error.code === 'COMPUTE_WASM_API_MISSING')
  for (const binding of ['create_document_grammar', 'create_mail_merge_query', 'create_office_password', 'create_linear_program', 'create_goal_seek', 'create_formula_numeric', 'create_sheet_range_cursor', 'project_sheet_cell_metadata', 'create_pivot_aggregate_table', 'create_sparkline_samples', 'create_text_to_columns', 'create_remove_duplicates',
    'create_drawingml_effects', 'create_document_bidi', 'create_document_shaping']) {
    const incomplete = { ...compute, compute_protocol_version: () => 2 }; delete incomplete[binding]
    await assert.rejects(() => initializeComputeWasm(incomplete), error => error.code === 'COMPUTE_WASM_API_MISSING')
  }
  await assert.rejects(() => initializeParserWasm({ ...parser, parser_protocol_version: () => 2, default: async () => ({ memory: new ArrayBuffer(8) }) }), error => error.code === 'WASM_API_MISSING')
})

test('bulk outputs reject linear memory, subviews and shared buffers', () => {
  const wasmMemory = memory()
  assert.throws(() => requireIndependentOutput(new Uint8Array(wasmMemory.buffer), wasmMemory), error => error.code === 'WASM_OUTPUT_ALIAS')
  assert.throws(() => requireIndependentOutput(new Uint8Array(new ArrayBuffer(8), 2, 4), wasmMemory), error => error.code === 'WASM_OUTPUT_ALIAS')
  const owned = new Uint32Array([1, 2])
  assert.equal(requireIndependentOutput(owned, wasmMemory), owned.buffer)
  for (const Typed of [Uint8Array, Uint32Array, Float64Array]) {
    const empty = new Typed()
    assert.equal(requireIndependentOutput(empty, wasmMemory), empty.buffer)
    structuredClone(empty.buffer, { transfer: [empty.buffer] })
    assert.throws(() => requireIndependentOutput(empty, wasmMemory), error => error.code === 'WASM_BUFFER_DETACHED')
  }
  if (typeof SharedArrayBuffer !== 'undefined') {
    assert.throws(() => requireIndependentOutput(new Uint8Array(new SharedArrayBuffer(8)), wasmMemory), error => error.code === 'WASM_OUTPUT_ALIAS')
  }
})

test('compute clients send nested contexts and reject mismatched results', async () => {
  const client = new OfficeComputeClient({ workerFactory: () => new WorkerPort(), wasmModuleUrl: 'https://office.test/compute.js' })
  try {
    const job = client.submit(task(), { documentId: 'book', modelRevision: 7, ownership: 'copy' })
    const rejection = assert.rejects(job.promise, error => error.code === 'COMPUTE_PROTOCOL_MISMATCH')
    const worker = workers[0]; ready(worker)
    const request = worker.messages.at(-1)
    assert.equal(request.context.unitId, 'book')
    assert.equal(request.context.baseRevision, 7)
    assert.equal(request.context.protocolVersion, 2)
    assert.equal(Object.hasOwn(request, 'documentId'), false)
    worker.send({ ...aggregateResult(request), context: { ...request.context, baseRevision: 8 } })
    await rejection
    assert.equal(worker.terminated, true)
  } finally { client.dispose() }
})

test('late completed-task events cannot settle a later calculation', async () => {
  const client = new OfficeComputeClient({ workerFactory: () => new WorkerPort(), wasmModuleUrl: 'https://office.test/compute.js' })
  try {
    const first = client.submit(task(), { documentId: 'book', modelRevision: 1, ownership: 'copy' })
    const worker = workers[0]; ready(worker)
    const oldRequest = worker.messages.at(-1)
    worker.send(aggregateResult(oldRequest)); await first.promise
    const second = client.submit(task(), { documentId: 'book', modelRevision: 1, ownership: 'copy' })
    const request = worker.messages.at(-1)
    worker.send(aggregateResult(oldRequest))
    worker.send(aggregateResult(request))
    assert.equal((await second.promise).requestId, second.requestId)
  } finally { client.dispose() }
})

test('chart tasks transfer three owned inputs and return two independent bulk outputs with authored descriptors', async () => {
  const client = new OfficeComputeClient({ workerFactory: () => new WorkerPort(), wasmModuleUrl: 'https://office.test/compute.js' })
  try {
    const input = chartTask(), progress = []
    const job = client.submit(input, { documentId: 'chart-book', modelRevision: 11, ownership: 'transfer', onProgress: value => progress.push(value) })
    for (const view of [input.values, input.states, input.categoryIds]) assert.equal(view.byteLength, 0)
    const worker = workers[0]; ready(worker)
    const request = worker.messages.at(-1)
    assert.equal(request.context.kind, 'chartStatistics')
    assert.deepEqual(request.task.params, input.params)
    worker.send({ type: 'progress', context: request.context, phase: 'computing', processed: 1, total: 2, ratio: 0.5, unit: 'jobs' })
    const response = chartResult(request)
    worker.send(response, [response.output.values.buffer, response.output.indices.buffer])
    assert.equal(response.output.values.byteLength, 0)
    assert.equal(response.output.indices.byteLength, 0)
    const result = await job.promise
    assert.deepEqual(Array.from(result.output.values), [4, 6.5, 6.5, 9, 4, 5.5, 7, 8, 9])
    assert.deepEqual(Array.from(result.output.indices), [1, 1, 1, 2])
    assert.deepEqual(result.output.segments.map(segment => [segment.kind, segment.field, segment.slot]), [['histogram', 7, 2], ['boxplot', 7, 5]])
    assert.equal(result.output.values.buffer === result.output.indices.buffer, false)
    assert.deepEqual(progress.map(value => [value.unit, value.total, value.processed]), [['jobs', 2, 1]])
    assert.deepEqual(Object.keys(progress[0]).sort(), ['documentId', 'modelRevision', 'phase', 'processed', 'ratio', 'requestId', 'total', 'type', 'unit'].sort())
    assert.deepEqual(Object.keys(result).sort(), ['context', 'documentId', 'engineVersion', 'metrics', 'modelRevision', 'output', 'requestId', 'type'].sort())
    assert.deepEqual(structuredClone(progress), progress)
    assert.deepEqual(structuredClone(result), result)
    assert.equal(result.metrics.preparedInputCopies, 0)
    assert.equal(result.metrics.ownershipTransfers, 3)
    assert.equal(result.metrics.boundary.inputBytes, 39)
    assert.equal(result.metrics.transport.outputBytes, 88)
    client.dispose()
    assert.equal(result.output.values[0], 4)
  } finally { client.dispose() }
})

test('chart copy ownership preserves the caller inputs and records the three preparation copies', async () => {
  const client = new OfficeComputeClient({ workerFactory: () => new WorkerPort(), wasmModuleUrl: 'https://office.test/compute.js' })
  try {
    const input = chartTask(), job = client.submit(input, { documentId: 'chart-book', modelRevision: 11, ownership: 'copy' })
    const worker = workers[0]; ready(worker)
    assert.deepEqual(Array.from(input.values), [4, 7, 9])
    input.values[0] = 999
    const request = worker.messages.at(-1)
    assert.equal(request.task.values[0], 4)
    worker.send(chartResult(request))
    const result = await job.promise
    assert.equal(result.metrics.preparedInputCopies, 3)
    assert.equal(result.metrics.preparedInputBytes, 39)
    assert.equal(result.metrics.ownershipTransfers, 0)
    assert.equal(input.values[0], 999)
  } finally { client.dispose() }
})

for (const [name, mutate] of [
  ['field identity', result => { result.output.segments[0].field = 8 }],
  ['series position', result => { result.output.segments[0].seriesPosition = 1 }],
  ['authored slot', result => { result.output.segments[1].slot = 6 }],
  ['job order', result => { result.output.segments.reverse() }],
  ['overlapping output', result => { result.output.segments[1].valueOffset = 3 }],
  ['missing descriptor', result => { result.output.segments.pop() }],
  ['subview ownership', result => { result.output.values = new Float64Array([0, ...result.output.values, 0]).subarray(1, 10) }],
  ['copied byte count', result => { result.metrics.boundary.outputBytes = 87 }],
  ['inbound transfers', result => { result.metrics.transport.inputTransfers = 2 }],
  ['structured descriptors', result => { result.metrics.transport.structuredResultMessages = 0 }],
]) test(`chart results reject invalid ${name} and release their Worker`, async () => {
  const client = new OfficeComputeClient({ workerFactory: () => new WorkerPort(), wasmModuleUrl: 'https://office.test/compute.js' })
  try {
    const job = client.submit(chartTask(), { documentId: 'chart-book', modelRevision: 11, ownership: 'transfer' })
    const rejection = assert.rejects(job.promise, error => error.code === 'COMPUTE_PROTOCOL_MISMATCH')
    const worker = workers[0]; ready(worker)
    const response = chartResult(worker.messages.at(-1)); mutate(response); worker.send(response)
    await rejection; assert.equal(worker.terminated, true)
  } finally { client.dispose() }
})

test('chart revision invalidation rejects the old result while a replacement chart can reuse the Worker', async () => {
  const client = new OfficeComputeClient({ workerFactory: () => new WorkerPort(), wasmModuleUrl: 'https://office.test/compute.js' })
  try {
    const first = client.submit(chartTask(), { documentId: 'chart-book', modelRevision: 11, ownership: 'transfer' })
    const rejection = assert.rejects(first.promise, error => error.code === 'COMPUTE_STALE_RESULT')
    const worker = workers[0]; ready(worker)
    const oldRequest = worker.messages.at(-1)
    client.setDocumentRevision('chart-book', 12); await rejection
    const replacement = client.submit(chartTask(), { documentId: 'chart-book', modelRevision: 12, ownership: 'transfer' })
    worker.send({ type: 'cancelled', context: oldRequest.context })
    const newRequest = worker.messages.at(-1)
    worker.send(chartResult(oldRequest))
    worker.send(chartResult(newRequest))
    assert.equal((await replacement.promise).modelRevision, 12)
    assert.equal(worker.terminated, false)
  } finally { client.dispose() }
})

test('cancelling a chart releases its active slot after acknowledgement and permits the queued numeric task', async () => {
  const client = new OfficeComputeClient({ workerFactory: () => new WorkerPort(), wasmModuleUrl: 'https://office.test/compute.js' })
  try {
    const first = client.submit(chartTask(), { documentId: 'chart-book', modelRevision: 11, ownership: 'transfer' })
    const rejection = assert.rejects(first.promise, error => error.code === 'COMPUTE_CANCELLED')
    const worker = workers[0]; ready(worker)
    const oldRequest = worker.messages.at(-1)
    const second = client.submit(task(), { documentId: 'numeric-book', modelRevision: 1, ownership: 'copy' })
    first.cancel(); await rejection
    worker.send({ type: 'cancelled', context: oldRequest.context })
    const request = worker.messages.at(-1)
    worker.send(chartResult(oldRequest))
    worker.send(aggregateResult(request))
    assert.equal((await second.promise).output.kind, 'aggregate')
    assert.equal(workers.length, 1)
  } finally { client.dispose() }
})

test('unresponsive cancellation kills the old worker and recreates it for queued work', async () => {
  vi.useFakeTimers()
  const client = new OfficeComputeClient({ workerFactory: () => new WorkerPort(), wasmModuleUrl: 'https://office.test/compute.js', cancellationGraceMs: 20 })
  try {
    const first = client.submit(task(), { documentId: 'book', modelRevision: 1, ownership: 'copy' })
    const worker = workers[0]; ready(worker)
    const oldRequest = worker.messages.at(-1), lateHandler = worker.onmessage
    const second = client.submit(task(), { documentId: 'other', modelRevision: 1, ownership: 'copy' })
    const rejection = assert.rejects(first.promise, error => error.code === 'COMPUTE_CANCELLED')
    first.cancel(); await rejection
    assert.equal(worker.messages.at(-1).type, 'cancel')
    assert.deepEqual(worker.messages.at(-1).context, oldRequest.context)
    await vi.advanceTimersByTimeAsync(20)
    assert.equal(worker.terminated, true)
    assert.equal(workers.length, 2)
    lateHandler({ data: aggregateResult(oldRequest) })
    const replacement = workers[1]; ready(replacement)
    replacement.send(aggregateResult(replacement.messages.at(-1)))
    assert.equal((await second.promise).documentId, 'other')
  } finally { client.dispose() }
})

test('parse cancellation covers file reading before a Worker exists', async () => {
  const reading = deferred(), controller = new AbortController()
  const promise = parseOfficeFile({ name: 'slow.docx', size: 4, arrayBuffer: () => reading.promise }, { signal: controller.signal })
  const rejection = assert.rejects(promise, error => error.code === 'CANCELLED')
  controller.abort(); await rejection
  reading.resolve(new ArrayBuffer(4)); await flush()
  assert.equal(workers.length, 0)
})

test('parse deadlines include file reading and ignore late file data', async () => {
  vi.useFakeTimers()
  const reading = deferred()
  const promise = parseOfficeFile({ name: 'late.docx', size: 4, arrayBuffer: () => reading.promise }, { timeoutMs: 25 })
  const rejection = assert.rejects(promise, error => error.code === 'PARSE_TIMEOUT')
  await vi.advanceTimersByTimeAsync(25); await rejection
  reading.resolve(new ArrayBuffer(4)); await flush()
  assert.equal(workers.length, 0)
})

test('parse rejects results from a different unit and releases the Worker', async () => {
  const promise = parseOfficeFile({ name: 'file.docx', size: 4, arrayBuffer: async () => new ArrayBuffer(4) }, { unitId: 'expected' })
  const rejection = assert.rejects(promise, error => error.code === 'WASM_PROTOCOL_MISMATCH')
  await flush()
  const worker = workers[0], context = worker.messages[0].context
  worker.send({ type: 'error', context: { ...context, unitId: 'different' }, error: { code: 'INVALID_FILE', message: 'failed' } })
  await rejection
  assert.equal(worker.terminated, true)
})

function remoteConversion() {
  return new OfficeConversionService({ currentUserId: 'remote-reader', isDisposed: false,
    createParserClient: createOfficeParserClient,
    events: { addEvent: () => ({ dispose() {} }) } })
}

test('remote imports transfer assembled bytes directly and exclude backing data outside each view', async () => {
  const chunks = [new Uint8Array([255, 65, 44, 255]).subarray(1, 3), new Uint8Array([66, 10])]
  vi.stubGlobal('fetch', async () => new Response(new ReadableStream({ start(controller) {
    for (const chunk of chunks) controller.enqueue(chunk)
    controller.close()
  } }), { headers: { 'content-type': 'text/csv' } }))
  const service = remoteConversion()
  try {
    const result = service.importSheetToSnapshot('https://office.test/no-extension')
    for (let attempt = 0; attempt < 20 && !workers[0]?.messages.length; attempt++) await new Promise(setImmediate)
    const worker = workers[0], request = worker.messages[0]
    assert.equal(request.fileName, 'import.csv')
    assert.deepEqual(new Uint8Array(request.bytes), new Uint8Array([65, 44, 66, 10]))
    const model = { ...createBlankWorkbook(), id: request.context.unitId }
    worker.send({ type: 'success', context: request.context, result: { kind: 'workbook', model, format: 'csv',
      fileName: request.fileName, size: 4, parserVersion: '2.0.0', diagnostics: [], stats: {}, capabilities: [] }, metrics: {
      elapsedMs: 1, boundary: copies({ inputCopies: 1, inputBytes: 4 }),
      transport: transport({ inputTransfers: 1, inputBytes: 4, structuredResultMessages: 1 }),
    } })
    assert.equal((await result).id, model.id)
  } finally { service.dispose() }
})

test('a complete single remote chunk keeps ownership until the parser transfer', async () => {
  const chunk = new Uint8Array([1, 2, 3, 4])
  vi.stubGlobal('fetch', async () => new Response(new ReadableStream({ start(controller) {
    controller.enqueue(chunk); controller.close()
  } })))
  const service = remoteConversion(), abort = new AbortController()
  try {
    const result = service.importDocToSnapshot('https://office.test/a.docx', { signal: abort.signal })
    const rejection = assert.rejects(result, error => error.code === 'CANCELLED')
    for (let attempt = 0; attempt < 20 && !workers[0]?.messages.length; attempt++) await new Promise(setImmediate)
    assert.equal(workers[0].messages[0].bytes.byteLength, 4)
    assert.equal(chunk.buffer.byteLength, 0)
    abort.abort(); await rejection
    assert.equal(workers[0].terminated, true)
  } finally { service.dispose() }
})

test('a remote response that exceeds the working budget cancels its reader before creating a parser Worker', async () => {
  let cancelled = false
  vi.stubGlobal('fetch', async () => new Response(new ReadableStream({
    start(controller) { controller.enqueue(new Uint8Array(8)) },
    cancel() { cancelled = true },
  })))
  const service = remoteConversion()
  try {
    await assert.rejects(service.importSheetToSnapshot('https://office.test/a.xlsx', { budget: { maxWorkingBytes: 4 } }),
      error => error.code === 'WASM_MEMORY_LIMIT')
    assert.equal(cancelled, true)
    assert.equal(workers.length, 0)
  } finally { service.dispose() }
})

test('the export request only schedules native preparation for the supported format and author data', () => {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0], document = createBlankDocument()
  assert.equal(needsNativeWriterSnapshot(workbook, 'xlsx'), false)
  assert.equal(needsNativeWriterSnapshot(document, 'docx'), false)
  workbook.charts = [{ id: 'ordinary-chart' }]
  assert.equal(needsNativeWriterSnapshot(workbook, 'xlsx'), false)
  workbook.charts = [{ ownedPivot: {} }]
  assert.equal(needsNativeWriterSnapshot(workbook, 'xlsx'), true)
  assert.equal(needsNativeWriterSnapshot(workbook, 'csv'), false)
  workbook.charts = [{ pivotTableId: 'report' }]
  assert.equal(needsNativeWriterSnapshot(workbook, 'xlsx'), true)
  workbook.charts = []
  sheet.images = [{}]
  assert.equal(needsNativeWriterSnapshot(workbook, 'xlsx'), true)
  sheet.images = []
  sheet.shapes = [{}]
  assert.equal(needsNativeWriterSnapshot(workbook, 'xlsx'), true)
  document.shapes = [{}]
  assert.equal(needsNativeWriterSnapshot(document, 'docx'), true)
  assert.equal(needsNativeWriterSnapshot(document, 'pdf'), false)
})

test('export rejects an invalidated model revision even when the Worker succeeds', async () => {
  const model = { ...createBlankDocument(), id: 'export-document' }
  let current = true
  const promise = exportOfficeModel('document', model, { modelRevision: 8, isCurrent: () => current })
  const rejection = assert.rejects(promise, error => error.code === 'EXPORT_STALE_RESULT')
  for (let attempt = 0; attempt < 20 && !workers[0]?.messages.length; attempt++) await new Promise(setImmediate)
  const worker = workers[0], request = worker.messages[0]
  assert.equal(request.context.baseRevision, 8)
  assert.equal(request.prepareNativeSnapshot, false)
  current = false
  worker.send({ type: 'success', context: request.context, bytes: new Uint8Array([1]), warnings: [], metrics: {
    elapsedMs: 1, boundary: copies({ outputCopies: 1, outputBytes: 1, jsonConversions: 1 }),
    transport: transport({ outputTransfers: 1, outputBytes: 1 }),
  } })
  await rejection
  assert.equal(worker.terminated, true)
})

test('export accepts one complete owned output buffer and structured warnings', async () => {
  const model = { ...createBlankDocument(), id: 'export-document' }
  const promise = exportOfficeModel('document', model, { modelRevision: 3 })
  for (let attempt = 0; attempt < 20 && !workers[0]?.messages.length; attempt++) await new Promise(setImmediate)
  const worker = workers[0], request = worker.messages[0], bytes = new Uint8Array([0x50, 0x4b, 3, 4])
  const warnings = [{ code: 'SOURCE_DIAGNOSTIC', message: 'retained source requires review' }]
  worker.send({ type: 'success', context: request.context, bytes, warnings, metrics: { elapsedMs: 1,
    boundary: copies({ outputCopies: 1, outputBytes: 4, jsonConversions: 1 }), transport: transport({ outputTransfers: 1, outputBytes: 4 }) } })
  const result = await promise
  assert.equal(result.bytes, bytes)
  assert.deepEqual(result.context, request.context)
  assert.deepEqual(result.warnings, warnings)
})


test('writer owners isolate cancellation and standalone resets from concurrent instance exports', async () => {
  const first = createOfficeWriterClient(), second = createOfficeWriterClient()
  try {
    const firstModel = { ...createBlankWorkbook(), id: 'first-owner' }, secondModel = { ...createBlankWorkbook(), id: 'second-owner' }
    const a = first.exportModel('workbook', firstModel, { format: 'csv' })
    const rejected = assert.rejects(a, error => error.code === 'CANCELLED')
    const b = second.exportModel('workbook', secondModel, { format: 'csv' })
    const [firstWorker, secondWorker] = workers
    assert.equal(workers.length, 2)
    first.dispose(); await rejected
    resetOfficeWriter()
    assert.equal(firstWorker.terminated, true)
    assert.equal(secondWorker.terminated, false)
    const request = secondWorker.messages[0]
    secondWorker.send({ type: 'success', context: request.context, bytes: new Uint8Array([65]), warnings: [], metrics: {
      elapsedMs: 1, boundary: copies({ outputCopies: 1, outputBytes: 1 }),
      transport: transport({ outputTransfers: 1, outputBytes: 1 }),
    } })
    assert.equal((await b).context.unitId, 'second-owner')
    await assert.rejects(first.exportModel('workbook', firstModel, { format: 'csv' }), error => error.code === 'DISPOSED')
  } finally { first.dispose(); second.dispose() }
})
