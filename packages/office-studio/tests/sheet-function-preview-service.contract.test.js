import assert from 'node:assert/strict'
import { test, vi } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { OfficeComputeClient } from '../src/compute/client.ts'
import { ComputeError } from '../src/compute/errors.ts'
import { calculateFormulaBatch } from '../src/compute/formula-batch.worker.ts'
import { FormulaFunctionBroker } from '../src/compute/formula-function-broker.worker.ts'
import { estimateTaskMemory, taskViews } from '../src/compute/tasks.ts'
import { yieldFormulaHost } from '../src/compute/formula-workbook-codec.ts'
import { FormulaCustomFunctionRegistry } from '../src/features/formula/formula-custom-functions.ts'
import { SheetFunctionPreviewService } from '../src/features/sheet-workbench/sheet-function-preview.ts'
import { workbookFormulaClock } from '../src/features/formula/workbook-formula-clock.ts'

// Drafts for unified validation. The fixture transfers real production batch
// DTOs, evaluates them with the production engine, and brokers actual callbacks.
const loaded = { module: { compute_yield: yieldFormulaHost }, memory: new WebAssembly.Memory({ initial: 1 }) }
function computeFixture() {
  let created = 0, terminated = 0
  const workerFactory = () => {
    created++
    let disposed = false, broker
    const check = () => { if (disposed) throw new ComputeError('COMPUTE_CANCELLED', 'Fixture worker terminated') }
    const emit = (message, buffers = []) => {
      if (disposed) return
      const data = structuredClone(message, { transfer: buffers })
      queueMicrotask(() => { if (!disposed) port.onmessage?.({ data }) })
    }
    const port = { onmessage: null, onerror: null, onmessageerror: null,
      terminate() { if (!disposed) { disposed = true; terminated++; broker?.dispose() } },
      postMessage(message, transfers = []) {
        const request = structuredClone(message, { transfer: transfers })
        if (request.type === 'init') { emit({ type: 'ready', protocolVersion: 2, engineVersion: 'preview-fixture' }); return }
        if (request.type === 'formula-function-result' || request.type === 'formula-function-error') { broker?.receive(request); return }
        if (request.type === 'cancel') { broker?.dispose(); return }
        broker = new FormulaFunctionBroker(request.context, check, emit)
        void (async () => {
          try {
            const result = await calculateFormulaBatch(loaded, request.task, request.context, check, () => {}, broker.invoke)
            const memory = estimateTaskMemory(request.task)
            emit({ type: 'result', context: request.context, engineVersion: 'preview-fixture', output: result.output,
              metrics: { elapsedMs: 1, ...memory, boundary: result.boundary, formulaFunctions: result.formulaFunctions,
                transport: { inputBytes: memory.inputBytes, inputTransfers: taskViews(request.task).length,
                  outputBytes: result.buffers.reduce((sum, buffer) => sum + buffer.byteLength, 0),
                  outputTransfers: result.buffers.length, structuredResultMessages: 1 } } }, result.buffers)
          } catch (error) { emit({ type: 'error', context: request.context, error: { code: error.code ?? 'COMPUTE_FAILED', message: error.message } }) }
        })()
      } }
    return port
  }
  const client = new OfficeComputeClient({ workerFactory, wasmModuleUrl: 'https://example.test/preview-compute.js' })
  return { client, workerFactory, get created() { return created }, get terminated() { return terminated } }
}
function context(model, revision = 1, registry) {
  let stale = false, disposed = false
  const callbacks = new Set()
  const source = { documentId: model.id, modelRevision: revision, owner: {}, sheetId: model.sheets[0].id, row: 4, column: 5,
    userId: 'local-user', region: 'en-US', clock: workbookFormulaClock(model), customFunctions: registry?.capture(),
    assertCurrent() { if (stale || disposed) throw new ComputeError('COMPUTE_STALE_RESULT', 'Fixture read lease changed') },
    onInvalidated(callback) { callbacks.add(callback); return { dispose: () => callbacks.delete(callback) } },
    async prepareExpressions(formulas, check) { check(); return { workbook: model, formulas: [...formulas] } },
    dispose() { disposed = true; callbacks.clear() } }
  return { source, invalidate() { stale = true; for (const callback of [...callbacks]) callback() } }
}
function workbook() {
  const model = createBlankWorkbook(); model.id = 'preview-service-book'; model.sheets[0].id = 'preview-service-sheet'
  model.sheets[0].cells['0:0'] = createCell(0, 0, 7)
  return model
}
const draft = { name: 'IF', arguments: [{ id: 'condition', text: 'TRUE' }, { id: 'yes', text: 'A1' }, { id: 'no', text: '9' }],
  functionFormula: '=IF(TRUE,A1,9)', formula: '=IF(TRUE,A1,9)' }

test('the preview service keeps author cells intact and resets revision state for a reopened owner with the same ID', async () => {
  const compute = computeFixture(), service = new SheetFunctionPreviewService(compute.client)
  const model = workbook(), before = structuredClone(model), first = context(model, 12)
  try {
    assert.deepEqual((await service.calculate(draft, first.source)).functionResult.value, { kind: 'array', rows: 1, columns: 1, values: [7] })
    const reopened = structuredClone(model); reopened.sheets[0].cells['0:0'].value = 11
    const second = context(reopened, 0)
    try { assert.deepEqual((await service.calculate(draft, second.source)).functionResult.value, { kind: 'array', rows: 1, columns: 1, values: [11] }) }
    finally { second.source.dispose() }
    assert.deepEqual(model, before)
  } finally { first.source.dispose(); service.dispose() }
  assert.ok(compute.terminated > 0)
})

test('user cancellation rejects an in-flight custom callback and disposal releases its independent worker', async () => {
  const compute = computeFixture(), service = new SheetFunctionPreviewService(compute.client), registry = new FormulaCustomFunctionRegistry()
  let entered
  const called = new Promise(resolve => { entered = resolve })
  registry.registerAsync('HOLD', () => { entered(); return new Promise(() => {}) })
  const source = context(workbook(), 1, registry), controller = new AbortController()
  const pending = service.calculate({ name: 'HOLD', arguments: [], functionFormula: '=HOLD()' }, source.source, controller.signal)
  const rejected = assert.rejects(pending, error => error.code === 'COMPUTE_CANCELLED')
  try { await called; controller.abort(); await rejected }
  finally { source.source.dispose(); registry.dispose(); service.dispose() }
  assert.ok(compute.terminated > 0)
})

test('custom-function replacement invalidates a pending captured callback without publishing a result', async () => {
  const compute = computeFixture(), service = new SheetFunctionPreviewService(compute.client), registry = new FormulaCustomFunctionRegistry()
  let entered
  const called = new Promise(resolve => { entered = resolve })
  const registration = registry.registerAsync('HOLD', () => { entered(); return new Promise(() => {}) })
  const model = workbook(), before = structuredClone(model), source = context(model, 1, registry)
  const pending = service.calculate({ name: 'HOLD', arguments: [], functionFormula: '=HOLD()' }, source.source)
  const rejected = assert.rejects(pending, error => error.code === 'COMPUTE_CANCELLED' || error.code === 'COMPUTE_STALE_RESULT')
  try {
    await called; registration.dispose(); await rejected; assert.deepEqual(model, before)
  } finally { source.source.dispose(); registry.dispose(); service.dispose() }
})

test('factory replacement during preparation rejects the old snapshot before it can submit any worker task', async () => {
  const compute = computeFixture(), service = new SheetFunctionPreviewService(compute.client), source = context(workbook())
  let resume, entered
  const prepared = new Promise(resolve => { entered = resolve })
  source.source.prepareExpressions = async (formulas, check) => { entered(); await new Promise(resolve => { resume = resolve }); check(); return { workbook: workbook(), formulas: [...formulas] } }
  const pending = service.calculate(draft, source.source)
  const rejected = assert.rejects(pending, error => error.code === 'COMPUTE_STALE_RESULT')
  try { await prepared; compute.client.replaceWorkerFactory(compute.workerFactory); resume(); await rejected; assert.equal(compute.created, 0) }
  finally { source.source.dispose(); service.dispose() }
})

test('source invalidation and user cancellation stop awaiting an unfinished preparation immediately', async () => {
  for (const mode of ['source', 'user']) {
    const compute = computeFixture(), service = new SheetFunctionPreviewService(compute.client), source = context(workbook())
    const controller = new AbortController()
    source.source.prepareExpressions = () => new Promise(() => {})
    const pending = service.calculate(draft, source.source, controller.signal)
    const rejected = assert.rejects(pending, error => error.code === 'COMPUTE_CANCELLED' || error.code === 'COMPUTE_STALE_RESULT')
    try { if (mode === 'source') source.invalidate(); else controller.abort(); await rejected; assert.equal(compute.created, 0) }
    finally { source.source.dispose(); service.dispose() }
  }
})

test('a total preparation timeout stays COMPUTE_TIMEOUT instead of becoming a cancellation error', async () => {
  vi.useFakeTimers()
  const compute = computeFixture(), service = new SheetFunctionPreviewService(compute.client), source = context(workbook())
  source.source.prepareExpressions = () => new Promise(() => {})
  const pending = service.calculate(draft, source.source)
  const rejected = assert.rejects(pending, error => error.code === 'COMPUTE_TIMEOUT')
  try { await vi.advanceTimersByTimeAsync(30_000); await rejected; assert.equal(compute.created, 0) }
  finally { source.source.dispose(); service.dispose(); vi.useRealTimers() }
})
