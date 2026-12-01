import { describe, afterEach, test, vi } from 'vitest'
import assert from 'node:assert/strict'
import { OfficeComputeClient } from '../src/compute/client.ts'
import { ComputeError } from '../src/compute/errors.ts'
import { cloneTask, estimateTaskMemory, taskViews, transferTaskBuffers, validateTask } from '../src/compute/tasks.ts'
import { progressUnits, readResult } from '../src/compute/guards.ts'
import { readValidationListQueryOutput } from '../src/compute/validation-list-query-results.ts'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'
import { filterSheetValidationListOptions, prepareSheetValidationListQuery, querySheetValidationList } from '../src/features/sheet-validation/validation-list-query.ts'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { SheetValidationListReadCache } from '../src/features/sheet-validation/validation-list-cache.ts'
import { serializeValidationListItems } from '../src/features/sheet-validation/validation-engine.ts'
import { sheetValidationListHighlightRange } from '../src/features/sheet-validation/validation-list-highlight.ts'

describe('validation list query', () => {
  // Protocol/encoding/window drafts. The independent JS substring oracle below
  // exists only in this test adapter, never as a second production authority.
  afterEach(() => { vi.useRealTimers(); vi.restoreAllMocks() })
  const options = values => Object.freeze(values.map((label, index) => Object.freeze({ value: label, label, ...(index === 1 ? { color: '#008000' } : {}) })))
  function utf16(value) {
    const bytes = new Uint8Array(value.length * 2), view = new DataView(bytes.buffer)
    for (let index = 0; index < value.length; index++) view.setUint16(index * 2, value.charCodeAt(index), true)
    return bytes
  }
  function text(bytes, start = 0, end = bytes.length) {
    const units = [], view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
    for (let position = start; position < end; position += 2) units.push(view.getUint16(position, true))
    return String.fromCharCode(...units)
  }
  const task = () => ({ kind: 'validationListQuery', offsets: new Uint32Array([0, 4, 8, 10]), textBytes: utf16('abbca'), queryBytes: utf16('a'),
    params: { rowCount: 3, textByteLength: 10, queryByteLength: 2, start: 0, count: 3 } })
  function packet(input, control, indices = new Uint32Array([0, 2]), total = 2) {
    const memory = estimateTaskMemory(input), length = indices.byteLength
    return { type: 'result', context: control, engineVersion: 'list-query-protocol-fixture', output: { kind: 'validationListQuery', indices, total },
      metrics: { elapsedMs: 1, ...memory, boundary: { inputCopies: 1 + Number(input.textBytes.length > 0) + Number(input.queryBytes.length > 0),
        inputBytes: memory.inputBytes, outputCopies: Number(length > 0), outputBytes: length, rustBufferClones: 0, controlDtoConversions: 2, jsonConversions: 0 },
      transport: { inputTransfers: 3, inputBytes: memory.inputBytes, outputTransfers: 1, outputBytes: length, structuredResultMessages: 1 } } }
  }
  function computeOracle(onSubmit = () => {}) {
    const submitted = []
    const compute = { submit: (input, settings) => {
      submitted.push({ input, settings }); onSubmit(input, settings)
      const query = text(input.queryBytes), matches = []
      for (let row = 0; row < input.params.rowCount; row++) {
        if (text(input.textBytes, input.offsets[row], input.offsets[row + 1]).includes(query)) matches.push(row)
      }
      const context = createWasmTaskControl(input.kind, 'oracle-request', settings.documentId, settings.modelRevision)
      const response = packet(input, context, new Uint32Array(matches.slice(input.params.start, input.params.start + input.params.count)), matches.length)
      return { requestId: context.requestId, cancel() {}, promise: Promise.resolve({ type: 'result', requestId: context.requestId,
        documentId: settings.documentId, modelRevision: settings.modelRevision, engineVersion: response.engineVersion, output: response.output, metrics: response.metrics }) }
    } }
    return { compute, submitted }
  }
  const guard = extra => ({ assertCurrent() {}, ...extra })
  class WorkerPort {
    messages = []; terminated = false; onmessage = null; onerror = null; onmessageerror = null
    postMessage(value, transfer = []) { this.messages.push(structuredClone(value, { transfer })) }
    terminate() { this.terminated = true }
    send(data) { this.onmessage?.({ data }) }
    ready() { this.send({ type: 'ready', protocolVersion: 2, engineVersion: 'list-query-protocol-fixture' }) }
  }

  test('the three-buffer protocol uses even byte offsets and an exact prefix/window admission estimate', () => {
    const input = task(), cloned = cloneTask(input)
    validateTask(input); assert.equal(taskViews(input).length, 3); assert.deepEqual(progressUnits(input), { total: 3, unit: 'rows' })
    assert.deepEqual(estimateTaskMemory(input), { inputBytes: 28, estimatedPeakBytes: 8 * 1024 * 1024 + 56 + 4 + 24 })
    const moved = structuredClone(input, { transfer: transferTaskBuffers(input) })
    assert.equal(input.offsets.byteLength, 0); assert.deepEqual([...cloned.offsets], [0, 4, 8, 10]); assert.equal(text(moved.textBytes), 'abbca')
    assert.notEqual(moved.params, cloned.params); assert.throws(() => validateTask(input), error => error.code === 'COMPUTE_INVALID_INPUT')
  })

  test.each(['params', 'row-count', 'odd-text', 'odd-query', 'zero-window', 'query-limit', 'shared', 'subview', 'budget'])('admission rejects %s before caller ownership changes', kind => {
    const input = task()
    if (kind === 'params') input.params.extra = true
    if (kind === 'row-count') input.params.rowCount = Number.MAX_SAFE_INTEGER + 1
    if (kind === 'odd-text') { input.textBytes = new Uint8Array(9); input.params.textByteLength = 9 }
    if (kind === 'odd-query') { input.queryBytes = new Uint8Array(1); input.params.queryByteLength = 1 }
    if (kind === 'zero-window') input.params.count = 0
    if (kind === 'query-limit') input.params.queryByteLength = 32_000_002
    if (kind === 'shared') input.queryBytes = new Uint8Array(new SharedArrayBuffer(2))
    if (kind === 'subview') input.offsets = new Uint32Array(new ArrayBuffer(24), 4, 4)
    if (kind === 'subview') assert.throws(() => transferTaskBuffers(input), error => error.code === 'COMPUTE_INVALID_INPUT')
    else assert.throws(() => validateTask(input, kind === 'budget' ? 1 : 256 * 1024 * 1024))
    assert.ok(input.textBytes.byteLength > 0)
  })

  test.each(['count', 'total', 'first-index', 'last-index', 'subview', 'shared', 'detached'])('result windows reject invalid %s without exposing a partial array', kind => {
    const input = task(), output = { kind: input.kind, total: 2, indices: new Uint32Array([0, 2]) }
    assert.ok(readValidationListQueryOutput(output, input.params))
    if (kind === 'count') output.indices = new Uint32Array([0])
    if (kind === 'total') output.total = 4
    if (kind === 'first-index') output.indices = new Uint32Array([3, 4])
    if (kind === 'last-index') output.indices[1] = 3
    if (kind === 'subview') output.indices = new Uint32Array(new ArrayBuffer(16), 4, 2)
    if (kind === 'shared') output.indices = new Uint32Array(new SharedArrayBuffer(8))
    if (kind === 'detached') structuredClone(output, { transfer: [output.indices.buffer] })
    assert.equal(readValidationListQueryOutput(output, input.params), null)
  })

  test.each(['inputCopies', 'inputBytes', 'outputCopies', 'outputBytes', 'rustBufferClones', 'jsonConversions', 'controlDtoConversions'])('protocol guards reject an invented %s counter', field => {
    const input = task(), context = { requestId: 'list-1', documentId: 'book', modelRevision: 4 }
    const control = createWasmTaskControl(input.kind, context.requestId, context.documentId, context.modelRevision), result = packet(input, control)
    assert.ok(readResult(result, context, control, input, estimateTaskMemory(input), input.params.rowCount))
    result.metrics.boundary[field] = field === 'controlDtoConversions' ? 0 : result.metrics.boundary[field] + 1
    assert.equal(readResult(result, context, control, input, estimateTaskMemory(input), input.params.rowCount), null)
  })

  test.each(['copy', 'transfer'])('the real client keeps %s ownership/copy/transfer accounting distinct from WASM boundary copies', async ownership => {
    const worker = new WorkerPort(), client = new OfficeComputeClient({ wasmModuleUrl: new URL('../../../public/compute/office_compute.js', import.meta.url).href, workerFactory: () => worker }), input = task()
    try {
      const job = client.submit(input, { documentId: 'book', modelRevision: 4, ownership }); worker.ready()
      const request = worker.messages.find(message => message.type === 'run')
      assert.equal(request.context.kind, input.kind); assert.equal(request.context.unitId, 'book'); assert.equal(request.context.baseRevision, 4)
      assert.equal(input.textBytes.length, ownership === 'copy' ? 10 : 0)
      worker.send(packet(request.task, request.context)); const result = await job.promise
      assert.deepEqual([...result.output.indices], [0, 2]); assert.equal(result.metrics.boundary.inputCopies, 3)
      assert.equal(result.metrics.preparedInputCopies, ownership === 'copy' ? 3 : 0)
      assert.equal(result.metrics.preparedInputBytes, ownership === 'copy' ? 28 : 0)
      assert.equal(result.metrics.ownershipTransfers, ownership === 'transfer' ? 3 : 0)
    } finally { client.dispose() }
  })

  test.each(['abort', 'revision', 'close'])('the actual client rejects %s while queued and cannot publish a late list window', async change => {
    const worker = new WorkerPort(), client = new OfficeComputeClient({ wasmModuleUrl: new URL('../../../public/compute/office_compute.js', import.meta.url).href, workerFactory: () => worker }), controller = new AbortController()
    try {
      const job = client.submit(task(), { documentId: 'book', modelRevision: 4, ownership: 'copy', signal: controller.signal })
      const rejection = assert.rejects(job.promise, error => error.code === (change === 'abort' ? 'COMPUTE_CANCELLED' : 'COMPUTE_STALE_RESULT'))
      if (change === 'abort') controller.abort()
      if (change === 'revision') client.setDocumentRevision('book', 5)
      if (change === 'close') client.forgetDocument('book')
      await rejection
    } finally { client.dispose() }
  })

  test('UTF-16 packing preserves ambient case folding, code units, byte offsets and one source array', async () => {
    const source = options(['Alpha', 'İX', '汉字👩‍💻', '\ud800x', 'a\nb', '']), before = source.map(item => item.label)
    const prepared = await prepareSheetValidationListQuery(source, guard())
    assert.equal(prepared.options, source)
    for (let row = 0; row < source.length; row++) assert.equal(text(prepared.textBytes, prepared.offsets[row], prepared.offsets[row + 1]), before[row].toLocaleLowerCase())
    assert.equal(prepared.offsets.at(-1), prepared.textBytes.length)
    assert.equal(prepared.preparation.encodedBytes, prepared.offsets.byteLength + prepared.textBytes.byteLength)
    assert.equal(prepared.preparation.normalizedCodeUnits, prepared.textBytes.length / 2); assert.deepEqual(source.map(item => item.label), before)
  })

  test.each(['', 'alpha', '👩‍💻', '\ud800', '\udc69', '\n', 'missing'])('small and Worker %j searches have the same spelling/order/window and color semantics', async query => {
    const source = options(['Alpha', 'β ALPHA', '汉字👩‍💻', '\ud800x', 'a\nb', 'İX']), prepared = await prepareSheetValidationListQuery(source, guard())
    const oracle = computeOracle(), all = source.filter(item => item.label.toLocaleLowerCase().includes(query.toLocaleLowerCase()))
    const result = await querySheetValidationList(prepared, query, guard({ compute: oracle.compute, unitId: 'book', baseRevision: 4 }), 1, 2)
    assert.deepEqual(filterSheetValidationListOptions(source, query), all)
    assert.deepEqual(result.options, all.slice(1, 3)); assert.equal(result.total, all.length)
    assert.equal(Object.isFrozen(result.options), true); assert.equal(result.options.every(item => source.includes(item)), true)
    const { input, settings } = oracle.submitted[0]
    assert.equal(settings.ownership, 'copy'); assert.equal(settings.priority, 'interactive'); assert.equal(settings.documentId, 'book'); assert.equal(settings.modelRevision, 4)
    assert.equal(input.textBytes, prepared.textBytes); assert.equal(result.preparation.queryEncodedBytes, query.toLocaleLowerCase().length * 2)
  })

  test('the same default-locale boundary handles Turkish folding in both query paths without Rust recasing', async () => {
    const original = String.prototype.toLocaleLowerCase, calls = []
    vi.spyOn(String.prototype, 'toLocaleLowerCase').mockImplementation(function (...args) { calls.push(args); return original.call(this, 'tr-TR') })
    const source = options(['I', 'İ', 'xı', 'i']), prepared = await prepareSheetValidationListQuery(source, guard()), oracle = computeOracle()
    const result = await querySheetValidationList(prepared, 'I', guard({ compute: oracle.compute, unitId: 'book', baseRevision: 0 }))
    assert.deepEqual(result.options.map(item => item.value), ['I', 'xı'])
    assert.deepEqual(filterSheetValidationListOptions(source, 'I').map(item => item.value), ['I', 'xı'])
    assert.equal(calls.every(args => args.length === 0), true)
  })

  test('chunked encoding records real completed work and checks cancellation after the macro-task yield', async () => {
    vi.useFakeTimers()
    const source = options(Array.from({ length: 2048 }, (_, index) => `Item ${index}`)), controller = new AbortController(), progress = []
    const job = prepareSheetValidationListQuery(source, guard({ signal: controller.signal, onProgress: value => progress.push(value) }))
    const rejection = assert.rejects(job, error => error.code === 'COMPUTE_CANCELLED')
    assert.deepEqual(progress[0], { phase: 'preparing', processed: 1024, total: 4096, ratio: 0.25 })
    controller.abort(); await vi.runAllTimersAsync(); await rejection
    assert.equal(progress.some(value => value.ratio === 1), false)
  })

  test('long individual labels yield during exact encoding and stale progress cannot publish a prepared source', async () => {
    vi.useFakeTimers()
    const source = options(['A'.repeat(70_000)]), preparedJob = prepareSheetValidationListQuery(source, guard())
    await vi.runAllTimersAsync(); const prepared = await preparedJob
    assert.equal(prepared.preparation.yieldCount, 3); assert.equal(text(prepared.textBytes.subarray(0, 32)), 'a'.repeat(16))
    let current = true
    const stale = prepareSheetValidationListQuery(options(['Alpha']), guard({ assertCurrent: () => { if (!current) throw new ComputeError('COMPUTE_STALE_RESULT', 'stale') },
      onProgress: () => { current = false } }))
    await assert.rejects(stale, error => error.code === 'COMPUTE_STALE_RESULT')
  })

  test.each(['window', 'text-budget', 'query-budget'])('service %s admission fails before invoking compute', async kind => {
    const oracle = computeOracle(), source = options(['Alpha'])
    if (kind === 'text-budget') await assert.rejects(() => prepareSheetValidationListQuery(source, guard({ memoryBudgetBytes: 1 })), error => error.code === 'COMPUTE_MEMORY_LIMIT')
    else {
      const prepared = await prepareSheetValidationListQuery(source, guard())
      await assert.rejects(() => querySheetValidationList(prepared, 'a', guard({ compute: oracle.compute, unitId: 'book', baseRevision: 0,
        ...(kind === 'query-budget' ? { memoryBudgetBytes: 1 } : {}) }), 0, kind === 'window' ? 0 : 1),
      error => error.code === (kind === 'window' ? 'COMPUTE_INVALID_INPUT' : 'COMPUTE_MEMORY_LIMIT'))
    }
    assert.equal(oracle.submitted.length, 0)
  })

  test.each(['unit', 'revision', 'count', 'middle-bounds', 'middle-order'])('mapped results reject %s before publishing any candidate window', async kind => {
    const source = options(['a0', 'a1', 'a2', 'a3']), prepared = await prepareSheetValidationListQuery(source, guard()), oracle = computeOracle()
    const compute = { submit(input, settings) {
      const job = oracle.compute.submit(input, settings)
      job.promise = job.promise.then(result => {
        if (kind === 'unit') result.documentId = 'other'
        if (kind === 'revision') result.modelRevision++
        if (kind === 'count') result.output.total = 1
        if (kind === 'middle-bounds') result.output.indices[1] = 9
        if (kind === 'middle-order') result.output.indices[2] = 0
        return result
      })
      return job
    } }
    await assert.rejects(() => querySheetValidationList(prepared, 'a', guard({ compute, unitId: 'book', baseRevision: 4 })),
      error => error.code === (kind === 'unit' || kind === 'revision' ? 'COMPUTE_STALE_RESULT' : 'COMPUTE_PROTOCOL_MISMATCH'))
  })

  test('result mapping can be cancelled at its own yield without publishing a partial UI array', async () => {
    vi.useFakeTimers()
    const source = options(Array.from({ length: 4096 }, (_, index) => `a${index}`)), preparedJob = prepareSheetValidationListQuery(source, guard())
    await vi.runAllTimersAsync(); const prepared = await preparedJob, oracle = computeOracle(), controller = new AbortController()
    const job = querySheetValidationList(prepared, 'a', guard({ compute: oracle.compute, unitId: 'book', baseRevision: 4, signal: controller.signal }))
    const rejection = assert.rejects(job, error => error.code === 'COMPUTE_CANCELLED')
    await Promise.resolve(); await Promise.resolve(); controller.abort(); await vi.runAllTimersAsync(); await rejection
  })
})

describe('validation list cache', () => {
  // Implementation-phase retention/permission drafts. No test runner has been executed.
  const area = (row, col, endRow = row, endCol = col) => ({ startRow: row, startCol: col, endRow, endCol })
  function sample(limits) {
    const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
    workbook.id = 'list-cache'; workbook.activeSheetId = sheet.id = 'data'; sheet.name = 'Data'; workbook.calculationMode = 'manual'
    sheet.cells['0:3'] = createCell(0, 3, 'Red'); sheet.cells['1:3'] = createCell(1, 3, 'Blue')
    sheet.cells['0:4'] = createCell(0, 4, true)
    const rule = { id: 'choices', type: 'listMultiple', ranges: [area(0, 0)],
      formula1: serializeValidationListItems(['Red', 'Green, dark', 'red', 'It"s blue']), formula2: '#ff0000,#008000,#ffffff,#0000ff' }
    const cache = new SheetValidationListReadCache(limits)
    return { workbook, sheet, rule, cache, read: (value = rule, user = 'local', region = 'zh-CN') => cache.read(value, workbook, sheet.id, user, region) }
  }

  test('inline results survive unrelated snapshot revisions and retain candidate spelling, CSV labels and colors', () => {
    const h = sample(), before = cloneModel(h.workbook), first = h.read()
    assert.deepEqual(first, [{ value: 'Red', label: 'Red', color: '#ff0000' },
      { value: 'Green, dark', label: 'Green, dark', color: '#008000' }, { value: 'It"s blue', label: 'It"s blue', color: '#0000ff' }])
    const revised = cloneModel(h.workbook); revised.sheets[0].cells['20:10'] = createCell(20, 10, 'unrelated revision')
    const second = h.cache.read(cloneModel(h.rule), revised, h.sheet.id, 'local', 'zh-CN')
    assert.equal(second, first); assert.equal(h.cache.retained.rules, 1); assert.deepEqual(h.workbook, before)
    assert.equal(Object.isFrozen(first), true); assert.equal(first.every(Object.isFrozen), true)
    assert.throws(() => first.push({ value: 'injected', label: 'injected' }), TypeError)
    assert.throws(() => { first[0].label = 'injected' }, TypeError)
  })

  test.each(['labels', 'colors', 'type', 'id'])('a changed %s definition cannot reuse old inline candidates', change => {
    const h = sample(), first = h.read(), next = cloneModel(h.rule)
    if (change === 'labels') next.formula1 = serializeValidationListItems(['Approved', 'Green, dark'])
    if (change === 'colors') next.formula2 = '#0000ff,#ff0000'
    if (change === 'type') next.type = 'list'
    if (change === 'id') next.id = 'another-rule'
    const second = h.read(next)
    assert.notEqual(second, first)
    if (change === 'labels') assert.equal(second[0].label, 'Approved')
    if (change === 'colors') assert.equal(second[0].color, '#0000ff')
    assert.equal(h.read(next), second)
  })

  test.each(['unit', 'sheet', 'user', 'region'])('a %s change away and back permanently evicts the old scope', change => {
    const h = sample(), first = h.read(), other = cloneModel(h.workbook)
    if (change === 'unit') { other.id = 'another-unit'; h.cache.read(h.rule, other, h.sheet.id, 'local', 'zh-CN') }
    if (change === 'sheet') h.cache.read(h.rule, other, 'another-sheet', 'local', 'zh-CN')
    if (change === 'user') h.read(h.rule, 'peer')
    if (change === 'region') h.read(h.rule, 'local', 'de-DE')
    const reopened = h.read()
    assert.notEqual(reopened, first); assert.deepEqual(reopened, first); assert.equal(h.cache.retained.rules, 1)
  })

  test('the rule/byte LRU evicts the least recently used signature while preserving a touched entry', () => {
    const h = sample({ maxRules: 2, maxBytes: 4096 }), a = { ...h.rule, id: 'a' }, b = { ...h.rule, id: 'b' }, c = { ...h.rule, id: 'c' }
    const first = h.read(a), second = h.read(b)
    assert.equal(h.read(a), first); h.read(c); assert.equal(h.read(a), first)
    assert.notEqual(h.read(b), second); assert.equal(h.cache.retained.rules, 2); assert.ok(h.cache.retained.estimatedBytes <= 4096)
    h.cache.clear(); assert.deepEqual(h.cache.retained, { rules: 0, estimatedBytes: 0 })
  })

  test.each([{ maxBytes: 1 }, { maxOptionsPerRule: 2 }])('admission failure %j skips retention without truncating or mutating the complete candidate list', limits => {
    const h = sample(limits), first = h.read(), next = h.read()
    assert.equal(first.length, 3); assert.deepEqual(first, next); assert.notEqual(first, next)
    assert.equal(Object.isFrozen(first), true); assert.equal(first.every(Object.isFrozen), true)
    assert.deepEqual(h.cache.retained, { rules: 0, estimatedBytes: 0 })
  })

  test.each(['=$D$1:$D$2', '=IF($E$1,$D$1,$D$2)'])('referenced %s sources re-read live values and View permissions instead of persisting a stale result', formula => {
    const h = sample(), rule = { ...h.rule, formula1: formula }, first = h.read(rule)
    assert.equal(first[0].label, 'Red')
    h.sheet.cells['0:3'].value = 'Approved'; assert.equal(h.read(rule)[0].label, 'Approved')
    h.sheet.rangeProtectionRules = [{ id: 'private-source', ranges: [area(0, 3)], ownerUserId: 'peer', allowedUserIds: [],
      viewState: 'noOneElseCanView', editState: 'onlyMe' }]
    assert.deepEqual(h.read(rule), [])
    assert.equal(h.read(rule, 'peer')[0].label, 'Approved')
    h.sheet.rangeProtectionRules = []; h.sheet.cells['0:4'].value = false
    if (formula.startsWith('=IF')) assert.equal(h.read(rule)[0].label, 'Blue')
    assert.deepEqual(h.cache.retained, { rules: 0, estimatedBytes: 0 }); assert.equal(Object.isFrozen(first), true)
  })

  test('a cache clear during candidate extraction cannot republish the old signature', () => {
    const h = sample(); let reads = 0
    Object.defineProperty(h.rule, 'formula2', { configurable: true, get: () => { if (++reads === 2) h.cache.clear(); return '#ff0000' } })
    const old = h.read(); assert.equal(old[0].color, '#ff0000'); assert.equal(h.cache.retained.rules, 0)
    Object.defineProperty(h.rule, 'formula2', { configurable: true, writable: true, value: '#008000' })
    const next = h.read(); assert.notEqual(next, old); assert.equal(next[0].color, '#008000'); assert.equal(h.cache.retained.rules, 1)
  })

  test('a scope switch inside the signature getter cannot retain the interrupted result in the successor scope', () => {
    const h = sample(), foreign = { ...h.rule, id: 'foreign', formula1: '"Other"' }; let once = true, retained
    Object.defineProperty(h.rule, 'formula2', { get: () => {
      if (once) { once = false; retained = h.cache.read(foreign, h.workbook, h.sheet.id, 'peer', 'de-DE') }
      return '#ff0000'
    } })
    assert.equal(h.read()[0].label, 'Red')
    assert.equal(h.cache.read(foreign, h.workbook, h.sheet.id, 'peer', 'de-DE'), retained)
    assert.equal(h.cache.retained.rules, 1)
  })

  test.each([{ maxRules: 0 }, { maxBytes: -1 }, { maxOptionsPerRule: 1.5 }, { maxRules: Number.MAX_SAFE_INTEGER + 1 }])('invalid cache budget %j fails before retaining data', limits => {
    assert.throws(() => new SheetValidationListReadCache(limits), RangeError)
  })
})

describe('validation list highlight', () => {
  // Presentation/Unicode drafts; no test runner or real browser has been run.
  afterEach(() => { vi.restoreAllMocks(); vi.unstubAllGlobals() })
  test.each([
    ['Alpha ALPHA', 'alpha', 0, 5], ['before 汉字 after', '汉', 7, 8], ['İX', 'x', 1, 2], ['İX', 'i', 0, 1],
    ['A\u0301B', '\u0301', 0, 2], ['x👩‍💻y', '💻', 1, 6], ['x👩‍💻y', '\udc69', 1, 6],
    ['x\ud800y', '\ud800', 1, 2], ['x\ny', '\n', 1, 2], ['ΟΣΑ ΟΣ', 'Σ', 1, 2],
  ])('the first match in %j for %j keeps original spelling and whole grapheme boundaries', (label, query, start, end) => {
    const range = sheetValidationListHighlightRange(label, query)
    assert.deepEqual(range, { start, end })
    assert.equal(label.slice(0, range.start) + label.slice(range.start, range.end) + label.slice(range.end), label)
    assert.equal(filterSheetValidationListOptions([{ value: label, label }], query).length, 1)
  })

  test.each([['Alpha', ''], ['Alpha', 'missing'], ['', 'a']])('empty or missing %j/%j queries do not invent a highlighted match', (label, query) => {
    assert.equal(sheetValidationListHighlightRange(label, query), undefined)
  })

  test('Turkish contextual contraction and Lithuanian expansion map a folded match back to its original glyphs', () => {
    const lower = String.prototype.toLocaleLowerCase
    const spy = vi.spyOn(String.prototype, 'toLocaleLowerCase').mockImplementation(function () { return lower.call(this, 'tr-TR') })
    assert.deepEqual(sheetValidationListHighlightRange('I\u0307X', 'x'), { start: 2, end: 3 })
    assert.deepEqual(sheetValidationListHighlightRange('I\u0307X', 'i'), { start: 0, end: 2 })
    assert.deepEqual(sheetValidationListHighlightRange('I IX', 'ı'), { start: 0, end: 1 })
    spy.mockImplementation(function () { return lower.call(this, 'lt-LT') })
    assert.deepEqual(sheetValidationListHighlightRange('I\u0301X', 'x'), { start: 2, end: 3 })
    assert.deepEqual(sheetValidationListHighlightRange('I\u0301X', '\u0307'), { start: 0, end: 2 })
  })

  test('the existing non-Segmenter fallback preserves surrogate pairs and original candidate spelling', () => {
    vi.stubGlobal('Intl', Object.create(Intl, { Segmenter: { value: undefined, configurable: true } }))
    assert.deepEqual(sheetValidationListHighlightRange('x😀y', '\ude00'), { start: 1, end: 3 })
    assert.deepEqual(sheetValidationListHighlightRange('İX', 'x'), { start: 1, end: 2 })
  })
})
