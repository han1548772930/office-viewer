import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { createFormulaRecalculationSession, recalculateWorkbookFormulas } from '../src/features/formula/formula-engine.ts'
import { FormulaCustomFunctionRegistry } from '../src/features/formula/formula-custom-functions.ts'
import { FormulaPublicBatchService } from '../src/api/formula-public-batch.ts'
import { OfficeComputeClient } from '../src/compute/client.ts'
import { encodeFormulaWorkbook, yieldFormulaHost } from '../src/compute/formula-workbook-codec.ts'
import { encodeFormulaValues, decodeFormulaValues } from '../src/compute/formula-value-buffer.ts'
import { encodeCustomCall, decodeCustomResult } from '../src/compute/formula-custom-codec.ts'
import { calculateFormulaBatch } from '../src/compute/formula-batch.worker.ts'
import { calculateFormulaRecalculation } from '../src/compute/formula-recalculation.worker.ts'
import { FormulaFunctionBroker } from '../src/compute/formula-function-broker.worker.ts'
import { validateTask, taskViews, cloneTask, estimateTaskMemory } from '../src/compute/tasks.ts'
import { defaultFormulaCalculatedCellBudget } from '../src/compute/formula-memory-budget.ts'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'
import { progressUnits, readProgress, readResult } from '../src/compute/guards.ts'
import { EventHub } from '../src/api/events.ts'

// Drafts for the shared validation phase. The adapter fixture deliberately
// supplies no numeric engine; separate Rust fixtures validate those kernels.
const budget = 256 * 1024 * 1024
const check = () => {}
const loaded = { module: { compute_yield: yieldFormulaHost }, memory: new WebAssembly.Memory({ initial: 1 }) }
function workbook() {
  const book = createBlankWorkbook(); book.id = 'batch-book'; book.sheets[0].id = 'real-sheet'
  book.sheets[0].cells = { '0:0': createCell(0, 0, 7), '1:0': createCell(1, 0, 8) }
  return book
}
async function task(book, strings, coordinates = strings.map(() => [0, 4, 5]), descriptors = []) {
  const snapshot = await encodeFormulaWorkbook(book, budget, check)
  const formulas = await encodeFormulaValues(strings, budget, check, yieldFormulaHost)
  return { kind: 'formulaBatch', snapshot, positions: new Uint32Array(coordinates.flat()), formulas,
    params: { sourceCells: snapshot.values.length, previousCells: 0, maxCalculatedCells: 1000,
      userId: 'local-user', now: new Date('2026-01-01').getTime(), randomSeed: 1, expressionCount: strings.length, customFunctions: descriptors } }
}
const control = kind => createWasmTaskControl(kind, 'batch-task', 'batch-book', 1)
async function rawValues(output) { return decodeFormulaValues(output.data, check, yieldFormulaHost) }

test('batch expressions keep real ROW/COLUMN contexts and do not replace self-reference author cells', async () => {
  const book = workbook(), before = structuredClone(book), input = await task(book, ['=ROW()', '=COLUMN()', '=A1+1', '=A1'], [[0, 4, 5], [0, 4, 5], [0, 0, 0], [0, 0, 0]])
  const result = await calculateFormulaBatch(loaded, input, control('formulaBatch'), check, check)
  assert.deepEqual(await rawValues(result.output), [5, 6, 8, 7]); assert.deepEqual(book, before)
})

test('batch scalar, array, error and invalid syntax retain separate typed slices', async () => {
  const input = await task(workbook(), ['=1+2', '={1,2;3,4}', '=1/0', '=1+'])
  const result = await calculateFormulaBatch(loaded, input, control('formulaBatch'), check, check)
  assert.deepEqual(await rawValues(result.output), [3, 1, 2, 3, 4, { kind: 'error', code: '#DIV/0!' }])
  assert.deepEqual([...result.output.positions], [0, 1, 1, 0, 1, 1, 2, 2, 1, 1, 5, 1, 1, 0, 1, 0, 0, 0, 0, 0])
})

test('batch task copies all eleven independent buffers and custom descriptors', async () => {
  const input = await task(workbook(), ['=MYFUNC(1)'], undefined, [{ id: 1, name: 'MYFUNC', asynchronous: false }])
  validateTask(input); const copy = cloneTask(input)
  input.positions[1] = 99; input.params.customFunctions[0].name = 'CHANGED'
  assert.equal(copy.positions[1], 4); assert.equal(copy.params.customFunctions[0].name, 'MYFUNC')
  assert.equal(taskViews(copy).length, 11); assert.equal(new Set(taskViews(copy).map(view => view.buffer)).size, 11)
  assert.throws(() => validateTask({ ...copy, positions: new Uint32Array(0) }), error => error.code === 'COMPUTE_INVALID_INPUT')
  assert.throws(() => validateTask(copy, 1), error => error.code === 'COMPUTE_MEMORY_LIMIT')
})

test('default formula derived-cell reserve fits the actual default job instead of reserving one million slots', async () => {
  const input = await task(workbook(), ['=1'])
  const maxCalculatedCells = defaultFormulaCalculatedCellBudget(input.snapshot, undefined, budget)
  assert.ok(maxCalculatedCells > 0 && maxCalculatedCells < 1_000_000)
  const calculated = { kind: 'formulaRecalculation', snapshot: input.snapshot, params: { ...input.params, maxCalculatedCells } }
  delete calculated.params.expressionCount
  assert.ok(estimateTaskMemory(calculated).estimatedPeakBytes < budget)
  validateTask(calculated)
})

test('registered synchronous and asynchronous functions execute through real typed host RPC and reuse one call per evaluation', async () => {
  const book = workbook(), registry = new FormulaCustomFunctionRegistry(); let sync = 0, async = 0
  registry.register('ADDONE', value => { sync++; return Number(value) + 1 })
  registry.registerAsync('ASYNCDOUBLE', async value => { async++; await yieldFormulaHost(); return Number(value) * 2 })
  const snapshot = registry.capture(), host = snapshot.createHost(book, { maxCalculatedCells: 1000 })
  const input = await task(book, ['=ASYNCDOUBLE(ADDONE(A1))', '=ADDONE(2)'], undefined, [...snapshot.descriptors])
  const result = await calculateFormulaBatch(loaded, input, control('formulaBatch'), check, check, packet => host.invoke(packet))
  assert.deepEqual(await rawValues(result.output), [16, 3]); assert.equal(sync, 2); assert.equal(async, 1)
  assert.deepEqual({ calls: result.formulaFunctions.calls, inputTransfers: result.formulaFunctions.inputTransfers, outputTransfers: result.formulaFunctions.outputTransfers },
    { calls: 3, inputTransfers: 15, outputTransfers: 12 })
  registry.dispose()
})

test('custom lambda callback runs with captured lexical values and the real cell context', async () => {
  const book = workbook(), registry = new FormulaCustomFunctionRegistry()
  registry.register('APPLYFN', (value, lambda) => { assert.equal(lambda.isLambda(), true); return lambda.executeCustom(value).getValue() })
  const snapshot = registry.capture(), host = snapshot.createHost(book)
  const input = await task(book, ['=LET(x,2,APPLYFN(3,LAMBDA(v,v*x+ROW())))'], [[0, 4, 0]], [...snapshot.descriptors])
  const result = await calculateFormulaBatch(loaded, input, control('formulaBatch'), check, check, packet => host.invoke(packet))
  assert.deepEqual(await rawValues(result.output), [11]); registry.dispose()
})

test('replacement registration cannot be removed by an old disposable and invalidates old captures immediately', () => {
  const registry = new FormulaCustomFunctionRegistry(), old = registry.register('SCORE', () => 1), snapshot = registry.capture(); let invalidated = 0
  const subscription = snapshot.onInvalidated(() => invalidated++)
  registry.register('SCORE', () => 2); old.dispose()
  assert.equal(registry.list().length, 1); assert.equal(invalidated, 1)
  assert.throws(snapshot.assertCurrent, error => error.code === 'COMPUTE_STALE_RESULT')
  subscription.dispose(); registry.dispose()
})

test('custom host rejects malformed packets and returns VALUE for user callback failures', async () => {
  const book = workbook(), registry = new FormulaCustomFunctionRegistry()
  registry.register('FAIL', () => { throw Error('user callback') })
  const snapshot = registry.capture(), entry = snapshot.descriptors[0], host = snapshot.createHost(book)
  const packet = await encodeCustomCall({ functionId: entry.id, name: entry.name, callKey: 'cell/0', sheetId: 'real-sheet', arguments: [] }, budget, check, yieldFormulaHost)
  assert.deepEqual(await decodeCustomResult(await host.invoke(packet), budget, check, yieldFormulaHost), { kind: 'error', code: '#VALUE!' })
  await assert.rejects(host.invoke({ ...packet, statePositions: new Uint32Array([0]) }), error => error.code === 'COMPUTE_PROTOCOL_MISMATCH')
  registry.dispose()
})

test('WHEN_EMPTY initializes only null caches, preserving zero/false/empty-text/formatted caches and later edits still recalculate', () => {
  const book = workbook(), sheet = book.sheets[0]
  for (const [row, value] of [0, false, '', 17, null].entries()) sheet.cells[`${row}:2`] = { ...createCell(row, 2, value), formula: '=99', dataType: 'formula', display: `cache-${row}` }
  sheet.cells['5:2'] = { ...createCell(5, 2, null), formula: '=C1+C4', dataType: 'formula' }
  const initialized = recalculateWorkbookFormulas(book, undefined, { initialCalculation: 'whenEmpty' })
  assert.deepEqual([0, 1, 2, 3].map(row => initialized.workbook.sheets[0].cells[`${row}:2`].value), [0, false, '', 17])
  assert.equal(initialized.workbook.sheets[0].cells['3:2'].display, 'cache-3')
  assert.equal(initialized.workbook.sheets[0].cells['4:2'].value, 99); assert.equal(initialized.workbook.sheets[0].cells['5:2'].value, 17)
  assert.equal(recalculateWorkbookFormulas(initialized.workbook).workbook.sheets[0].cells['0:2'].value, 99)
})

test('WHEN_EMPTY retains existing spill children and presentation while missing formulas can read the cached array', () => {
  const book = workbook(), sheet = book.sheets[0]
  sheet.cells['2:0'] = { ...createCell(2, 0, 3), formula: '={99;100}', dataType: 'formula', metadata: { formulaSpill: { version: 1, rows: 2, columns: 1 } } }
  sheet.cells['3:0'] = { ...createCell(3, 0, 4), metadata: { formulaSpillOwner: { version: 1, sheetId: sheet.id, row: 2, column: 0, rowOffset: 1, columnOffset: 0 } } }
  sheet.cells['4:0'] = { ...createCell(4, 0, null), formula: '=A4+A3', dataType: 'formula' }
  const result = recalculateWorkbookFormulas(book, undefined, { initialCalculation: 'whenEmpty' }).workbook.sheets[0]
  assert.equal(result.cells['3:0'].value, 4); assert.deepEqual(result.cells['3:0'].metadata, sheet.cells['3:0'].metadata)
  assert.equal(result.cells['4:0'].value, 7)
})

test('real formula and array progress is accepted separately from source-cell transport counts', () => {
  const progress = { type: 'progress', phase: 'computing', ratio: 0.5, total: 30, processed: 15, unit: 'cells',
    formula: { totalFormulasToCalculate: 4, completedFormulasCount: 2, totalArrayFormulasToCalculate: 1, completedArrayFormulasCount: 1, formulaCycleIndex: 0, stage: 4 } }
  const context = { requestId: 'q', documentId: 'book', modelRevision: 1 }
  assert.deepEqual(readProgress(progress, context, { total: 30, unit: 'cells' }).formula, progress.formula)
  assert.equal(readProgress({ ...progress, formula: { ...progress.formula, completedArrayFormulasCount: 2 } }, context, { total: 30, unit: 'cells' }), null)
  const session = createFormulaRecalculationSession({ ...workbook(), sheets: [{ ...workbook().sheets[0], cells: {
    '0:0': { ...createCell(0, 0, null), formula: '={1;2}', dataType: 'formula' }, '0:2': { ...createCell(0, 2, null), formula: '=3', dataType: 'formula' } } }] })
  assert.equal(session.total, 2); assert.equal(session.totalArrayFormulas, 1); session.step(1); assert.equal(session.processedArrayFormulas, 1)
})

test('broker cancellation rejects an awaited callback and stale task replies cannot satisfy the current one', async () => {
  const messages = [], broker = new FormulaFunctionBroker(control('formulaBatch'), check, message => messages.push(message))
  const data = await encodeFormulaValues([], budget, check, yieldFormulaHost)
  const pending = broker.invoke({ functionId: 1, name: 'CALL', callKey: '1', sheetId: 'real-sheet', arguments: [], data, statePositions: new Uint32Array(0), stateSheetIds: [] })
  const observed = assert.rejects(pending, error => error.code === 'COMPUTE_CANCELLED')
  broker.receive({ type: 'formula-function-result', context: { ...control('formulaBatch'), requestId: 'old' }, callId: 1, result: {} })
  assert.equal(messages.length, 1); broker.dispose(); await observed
})

test('batch output boundary and host traffic are validated independently', async () => {
  const input = await task(workbook(), ['=1']), context = control('formulaBatch'), memory = estimateTaskMemory(input)
  const calculated = await calculateFormulaBatch(loaded, input, context, check, check)
  const outputBytes = calculated.buffers.reduce((sum, buffer) => sum + buffer.byteLength, 0)
  const packet = { type: 'result', context, engineVersion: 'draft', output: calculated.output, metrics: { elapsedMs: 1, ...memory,
    boundary: calculated.boundary, formulaFunctions: calculated.formulaFunctions, transport: { inputBytes: memory.inputBytes,
      inputTransfers: taskViews(input).length, outputBytes, outputTransfers: 5, structuredResultMessages: 1 } } }
  assert.ok(readResult(packet, context, context, input, memory, 1))
  packet.metrics.formulaFunctions = { ...packet.metrics.formulaFunctions, calls: 1 }
  assert.equal(readResult(packet, context, context, input, memory, 1), null)
})

function publicFixture() {
  const model = workbook(), registry = new FormulaCustomFunctionRegistry(), events = new EventHub(), owner = {}, revision = 1
  let disposed = false, broker
  const studio = { currentUserId: 'local-user', regionalSettings: { region: { value: 'en-US' } }, events,
    createComputeClient: options => new OfficeComputeClient(options),
    get isDisposed() { return disposed }, getWorkbookModel: id => id === model.id ? model : undefined,
    getWorkbookRevision: () => revision, getFormulaCustomFunctions: () => registry.capture(),
    editor: { history: { units: { [model.id]: owner }, captureSavepoint: () => ({ revision, generation: 1, unitId: model.id }) } } }
  const port = { onmessage: null, onerror: null, terminate() { disposed = true; broker?.dispose() },
    postMessage(message, transfers = []) {
      const request = structuredClone(message, { transfer: transfers })
      if (request.type === 'init') { queueMicrotask(() => port.onmessage?.({ data: { type: 'ready', protocolVersion: 2, engineVersion: 'fixture' } })); return }
      if (request.type === 'formula-function-result' || request.type === 'formula-function-error') { broker.receive(request); return }
      if (request.type === 'cancel') { broker?.dispose(); return }
      const emit = (value, buffers = []) => { const data = structuredClone(value, { transfer: buffers }); queueMicrotask(() => port.onmessage?.({ data })) }
      broker = new FormulaFunctionBroker(request.context, check, emit)
      void (async () => {
        try {
          const calculated = await calculateFormulaBatch(loaded, request.task, request.context, check, check, broker.invoke)
          emit({ type: 'result', context: request.context, engineVersion: 'fixture', output: calculated.output,
            metrics: { elapsedMs: 1, ...estimateTaskMemory(request.task), boundary: calculated.boundary, formulaFunctions: calculated.formulaFunctions,
              transport: { inputBytes: estimateTaskMemory(request.task).inputBytes, inputTransfers: taskViews(request.task).length,
                outputBytes: calculated.buffers.reduce((sum, buffer) => sum + buffer.byteLength, 0), outputTransfers: calculated.buffers.length, structuredResultMessages: 1 } } }, calculated.buffers)
        } catch (error) { if (!disposed) emit({ type: 'error', context: request.context, error: { code: error.code ?? 'COMPUTE_FAILED', message: error.message } }) }
      })()
    } }
  const service = new FormulaPublicBatchService(studio, { workerFactory: () => port, wasmModuleUrl: 'https://example.test/fixture-compute.js' })
  return { model, registry, events, service, close() { events.emit('LifeCycleChanged', { stage: 'disposed' }); registry.dispose() } }
}

test('public batch keeps syntax-null and 1x1 normalization, skips missing units/sheets and leaves author/history intact', async () => {
  const app = publicFixture(), before = structuredClone(app.model)
  try {
    const result = await app.service.execute({ [app.model.id]: { 'real-sheet': { 4: { 5: ['=ROW()', '=COLUMN()', '=A1', '={1}', '=1+'] } }, missing: {} }, absent: { sheet: {} } })
    assert.deepEqual(result[app.model.id]['real-sheet'][4][5].map(item => item.value), [5, 6, 7, 1, null])
    assert.equal(result[app.model.id].missing, undefined); assert.deepEqual(Object.keys(result.absent), []); assert.deepEqual(app.model, before)
  } finally { app.close() }
})

test('public batch invalidates a pending async custom callback when its registration changes', async () => {
  const app = publicFixture(); let entered
  const called = new Promise(resolve => { entered = resolve })
  app.registry.registerAsync('PENDING', () => { entered(); return new Promise(() => {}) })
  try {
    const execution = app.service.execute({ [app.model.id]: { 'real-sheet': { 0: { 0: ['=PENDING()'] } } } })
    const rejected = assert.rejects(execution, error => error.code === 'COMPUTE_CANCELLED' || error.code === 'COMPUTE_STALE_RESULT')
    await called; app.registry.register('PENDING', () => 2); await rejected
    assert.equal(app.model.sheets[0].cells['0:0'].value, 7)
  } finally { app.close() }
})
