import assert from 'node:assert/strict'
import { beforeAll, afterAll, test } from 'vitest'
import { createServer } from 'vite'
import { nodeComputeWorkerOptions } from './fixtures/node-compute-worker.js'

// Deferred validation: the controlled ports test transport ownership only.
// The final case runs the production Worker/WASM instead of supplying values.
let server, sdk
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false, watch: null }, appType: 'custom', logLevel: 'error' })
  sdk = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
})
afterAll(async () => { await server?.close() })

const workerOptions = { wasmModuleUrl: 'contract://compute/module', memoryBudgetBytes: 256 * 1024 * 1024 }
const sort = () => ({ kind: 'sort', rowCount: 2, values: new Float64Array([4, 1]), states: new Uint8Array([1, 1]), directions: new Uint8Array([0]), nullsLast: true })
const submit = (client, documentId = 'compute-owner', extra = {}) => client.submit(sort(), { documentId, modelRevision: 3, ownership: 'copy', ...extra })
const rejected = job => assert.rejects(job.promise, error => error.code === 'COMPUTE_STALE_RESULT')
const turn = () => Promise.resolve()

function controlledWorker(marker, options = {}) {
  const packets = []
  const worker = {
    marker, packets, terminated: 0, onmessage: null, onerror: null, onmessageerror: null,
    postMessage(packet) {
      packets.push(packet)
      if (packet.type === 'init' && options.ready !== false) queueMicrotask(() => worker.onmessage?.({ data: { type: 'ready', protocolVersion: 2, engineVersion: marker } }))
      if (packet.type === 'init') options.onInit?.(packet)
    },
    terminate() { worker.terminated++; options.onTerminate?.(); if (options.throwOnTerminate) throw new Error('contract terminate failed') },
    fail(message = marker) {
      const packet = packets.findLast(packet => packet.type === 'run')
      assert.ok(packet, 'the transport must have received an actual dispatched task')
      worker.onmessage?.({ data: { type: 'error', context: packet.context, error: { code: 'COMPUTE_FAILED', message } } })
    },
  }
  return worker
}
function workerFactory(marker, workers, options) { return () => { const worker = controlledWorker(marker, options); workers.push(worker); return worker } }
function runtime(t, factory, options = {}) {
  const studio = new sdk.OfficeStudio({ initialFormulaComputing: sdk.CalculationMode.NO_CALCULATION,
    computeOptions: workerOptions, computeWorkerFactory: factory, ...options })
  t.onTestFinished(() => studio.dispose())
  return studio
}
function ownedClient(t, studio) {
  const client = studio.createComputeClient(workerOptions)
  t.onTestFinished(() => client.dispose())
  return client
}

test('replacing a transport cancels active and queued jobs and ignores retained old callbacks', async t => {
  const base = [], upper = [], studio = runtime(t, workerFactory('base', base)), client = ownedClient(t, studio)
  const active = submit(client), queued = submit(client, 'queued-owner'), failures = [rejected(active), rejected(queued)]
  await turn()
  const oldCallback = base[0].onmessage
  const registration = studio.provideService(sdk.OFFICE_PLATFORM_SERVICES.computeWorker, workerFactory('plugin', upper))
  await Promise.all(failures)
  assert.equal(base[0].terminated, 1); assert.equal(base[0].onmessage, null)
  assert.equal(base[0].packets.filter(packet => packet.type === 'run').length, 1, 'queued work is cancelled before dispatch')
  const fresh = submit(client), finished = assert.rejects(fresh.promise, error => error.code === 'COMPUTE_FAILED' && error.message === 'current plugin')
  await turn()
  oldCallback({ data: { type: 'ready', protocolVersion: 2, engineVersion: 'late base' } })
  upper[0].fail('current plugin'); await finished
  assert.equal(client.isCurrent({ documentId: 'compute-owner', modelRevision: 3, requestId: active.requestId }), false)
  registration.dispose()
})

test('stack restoration and an identical factory with a new owner still revoke previous work', async t => {
  const workers = [], factory = workerFactory('stack', workers), studio = runtime(t, factory), client = ownedClient(t, studio)
  const first = submit(client), failure = rejected(first)
  const upper = studio.provideService(sdk.OFFICE_PLATFORM_SERVICES.computeWorker, factory)
  await failure; assert.equal(workers[0].terminated, 1)
  const second = submit(client), secondFailure = rejected(second)
  const hidden = studio.provideService(sdk.OFFICE_PLATFORM_SERVICES.computeWorker, factory)
  await secondFailure
  const third = submit(client), thirdFailure = rejected(third)
  upper.dispose()
  assert.equal(workers[2].terminated, 0, 'removing a covered owner leaves the effective owner and work intact')
  hidden.dispose(); await thirdFailure
  const restored = submit(client), restoredFailure = assert.rejects(restored.promise, error => error.code === 'COMPUTE_FAILED')
  await turn(); workers[3].fail(); await restoredFailure
  assert.equal(workers[3].packets[0].protocolVersion, 2)
})

test('plugin unload rejects work even when its transport never responds', async t => {
  const workers = [], studio = runtime(t), client = ownedClient(t, studio)
  const plugin = await studio.registerPlugin({ id: 'compute-owner', install(context) {
    context.provide(sdk.OFFICE_PLATFORM_SERVICES.computeWorker, workerFactory('unresponsive', workers, { ready: false }))
  } })
  const job = submit(client), failure = rejected(job)
  plugin.dispose(); await failure
  assert.equal(workers[0].terminated, 1)
  assert.equal(workers[0].onerror, null)
})

test('a reused live Worker is rejected without terminating or replacing its original event owner', async t => {
  const worker = controlledWorker('exclusive'), first = runtime(t, () => worker), second = runtime(t, () => worker)
  const a = ownedClient(t, first), b = ownedClient(t, second), original = submit(a)
  const originalFailure = assert.rejects(original.promise, error => error.code === 'COMPUTE_FAILED')
  await turn(); const listener = worker.onmessage
  await assert.rejects(submit(b).promise, error => error.code === 'COMPUTE_PROTOCOL_MISMATCH')
  assert.equal(worker.terminated, 0); assert.equal(worker.onmessage, listener)
  worker.fail(); await originalFailure
  second.dispose(); assert.equal(worker.terminated, 0)
})

test('embedded owners inherit the factory but closing a context leaves the parent and another context running', async t => {
  const workers = [], studio = runtime(t, workerFactory('context', workers))
  const first = studio.createWorkbenchContext(studio.activeWorkbookId), second = studio.createWorkbenchContext(studio.activeWorkbookId)
  t.onTestFinished(() => { first.dispose(); second.dispose() })
  const parentClient = ownedClient(t, studio), a = ownedClient(t, first), b = ownedClient(t, second)
  const parent = submit(parentClient), firstJob = submit(a), secondJob = submit(b)
  const parentFailure = assert.rejects(parent.promise, error => error.code === 'COMPUTE_FAILED')
  const firstFailure = assert.rejects(firstJob.promise, error => error.code === 'COMPUTE_DISPOSED')
  const secondFailure = assert.rejects(secondJob.promise, error => error.code === 'COMPUTE_FAILED')
  await turn(); first.dispose(); await firstFailure
  assert.equal(workers[0].terminated, 0); assert.equal(workers[1].terminated, 1); assert.equal(workers[2].terminated, 0)
  workers[0].fail(); workers[2].fail(); await Promise.all([parentFailure, secondFailure])
})

test('closing a workbook invalidates all authority previews and preserves another unit and instance', async t => {
  const workers = [], foreignWorkers = [], studio = runtime(t, workerFactory('closing-unit', workers))
  const id = studio.activeWorkbookId, survivor = studio.createWorkbook({ id: 'compute-surviving-unit' }, false)
  const first = studio.createWorkbenchContext(id), second = studio.createWorkbenchContext(id)
  t.onTestFinished(() => { first.dispose(); second.dispose() })
  const client = ownedClient(t, studio), a = ownedClient(t, first), b = ownedClient(t, second)
  const foreign = runtime(t, workerFactory('foreign-unit', foreignWorkers)), foreignClient = ownedClient(t, foreign)
  const jobs = [submit(client, id), submit(a, id), submit(b, id)]
  const failures = jobs.map(rejected), surviving = submit(client, survivor.id), foreignJob = submit(foreignClient, id)
  const survivingFailure = assert.rejects(surviving.promise, error => error.code === 'COMPUTE_FAILED')
  const foreignFailure = assert.rejects(foreignJob.promise, error => error.code === 'COMPUTE_FAILED')
  await turn(); assert.equal(studio.disposeUnit(id), true); await Promise.all(failures)
  assert.equal(first.isDisposed, true); assert.equal(second.isDisposed, true)
  assert.equal(client.isCurrent({ documentId: id, modelRevision: 3 }), false)
  assert.equal(client.isCurrent({ documentId: survivor.id, modelRevision: 3 }), true)
  assert.equal(foreignWorkers[0].terminated, 0)
  const origin = workers[0].packets.find(packet => packet.type === 'run')
  workers[0].onmessage({ data: { type: 'cancelled', context: origin.context } })
  assert.equal(workers[0].packets.findLast(packet => packet.type === 'run').context.unitId, survivor.id)
  workers[0].fail(); foreignWorkers[0].fail(); await Promise.all([survivingFailure, foreignFailure])
})

test('closing a document also cancels root and embedded compute owners before disposal events', async t => {
  const workers = [], studio = runtime(t, workerFactory('document-close', workers)), id = studio.activeDocumentId
  const context = studio.createWorkbenchContext(id), client = ownedClient(t, studio), child = ownedClient(t, context)
  t.onTestFinished(() => context.dispose())
  const rootJob = submit(client, id), childJob = submit(child, id), failures = [rejected(rootJob), rejected(childJob)]
  let currentAtEvent
  studio.events.addEvent('DocDisposed', () => { currentAtEvent = client.isCurrent({ documentId: id, modelRevision: 3 }) })
  await turn(); studio.disposeUnit(id); await Promise.all(failures)
  assert.equal(currentAtEvent, false); assert.equal(context.isDisposed, true)
})

test('document cancellation closes its revision gate before cleanup can resubmit transferred buffers', async t => {
  const workers = [], studio = runtime(t, workerFactory('document-reentry', workers)), client = ownedClient(t, studio)
  const controller = new AbortController(), blockedTask = sort(); let reentered, blockedFailure
  const signal = {
    get aborted() { return controller.signal.aborted },
    addEventListener: controller.signal.addEventListener.bind(controller.signal),
    removeEventListener(...args) {
      controller.signal.removeEventListener(...args)
      if (reentered) return
      reentered = client.submit(blockedTask, { documentId: 'closed-reentry', modelRevision: 3, ownership: 'transfer' })
      blockedFailure = rejected(reentered)
    },
  }
  const job = submit(client, 'closed-reentry', { signal }), failure = rejected(job)
  await turn(); client.forgetDocument('closed-reentry'); await failure; await blockedFailure
  assert.ok(reentered); assert.equal(blockedTask.values.byteLength, 16, 'a rejected close callback keeps caller buffer ownership')
  assert.equal(workers[0].packets.filter(packet => packet.type === 'run').length, 1)
  assert.equal(client.isCurrent({ documentId: 'closed-reentry', modelRevision: 3 }), false)
})

test('an externally injected client retains its own transport and disposal owner', async t => {
  const externalWorkers = [], ownedWorkers = []
  const external = new sdk.OfficeComputeClient({ ...workerOptions, workerFactory: workerFactory('external', externalWorkers) })
  t.onTestFinished(() => external.dispose())
  const studio = runtime(t, workerFactory('owned', ownedWorkers), { computeClient: external }), client = ownedClient(t, studio)
  const a = submit(external), b = submit(client)
  const aFailure = assert.rejects(a.promise, error => error.code === 'COMPUTE_FAILED')
  const bFailure = assert.rejects(b.promise, error => error.code === 'COMPUTE_DISPOSED')
  await turn(); studio.dispose(); await bFailure
  assert.equal(externalWorkers[0].terminated, 0); assert.equal(ownedWorkers[0].terminated, 1)
  externalWorkers[0].fail(); await aFailure
})

test('cancellation cleanup can submit new-owner work without losing its queue or deadline', async t => {
  const oldWorkers = [], freshWorkers = [], studio = runtime(t, workerFactory('old', oldWorkers)), client = ownedClient(t, studio)
  const controller = new AbortController(); let fresh, freshFailure, removed = false
  const signal = {
    get aborted() { return controller.signal.aborted },
    addEventListener: controller.signal.addEventListener.bind(controller.signal),
    removeEventListener(...args) {
      controller.signal.removeEventListener(...args)
      if (!removed) { removed = true; fresh = submit(client, 'reentrant-owner'); freshFailure = assert.rejects(fresh.promise, error => error.code === 'COMPUTE_FAILED') }
    },
  }
  const old = submit(client, 'old-owner', { signal }), oldFailure = rejected(old)
  await turn()
  const registration = studio.provideService(sdk.OFFICE_PLATFORM_SERVICES.computeWorker, workerFactory('new', freshWorkers))
  await oldFailure; await turn()
  assert.ok(fresh); assert.equal(freshWorkers.length, 1)
  freshWorkers[0].fail(); await freshFailure
  registration.dispose()
})

test('a cancelling job never posts its old control to a Worker installed during cleanup', async t => {
  const oldWorkers = [], freshWorkers = [], studio = runtime(t, workerFactory('cancel-base', oldWorkers)), client = ownedClient(t, studio)
  const controller = new AbortController(); let registration, fresh, freshFailure
  const signal = {
    get aborted() { return controller.signal.aborted },
    addEventListener: controller.signal.addEventListener.bind(controller.signal),
    removeEventListener(...args) {
      controller.signal.removeEventListener(...args)
      if (registration) return
      registration = studio.provideService(sdk.OFFICE_PLATFORM_SERVICES.computeWorker, workerFactory('cancel-current', freshWorkers))
      fresh = submit(client, 'cancel-reentry'); freshFailure = assert.rejects(fresh.promise, error => error.code === 'COMPUTE_FAILED')
    },
  }
  const old = submit(client, 'cancel-origin', { signal }), oldFailure = assert.rejects(old.promise, error => error.code === 'COMPUTE_CANCELLED')
  await turn(); old.cancel(); await oldFailure; await turn()
  assert.equal(freshWorkers[0].packets.some(packet => packet.type === 'cancel'), false)
  freshWorkers[0].fail(); await freshFailure
  registration.dispose()
})

test('factory reentry releases the obsolete returned Worker and starts only the replacement owner', async t => {
  const obsolete = controlledWorker('obsolete'), freshWorkers = []; let studio, client, registration, fresh, freshFailure
  studio = runtime(t, () => {
    registration = studio.provideService(sdk.OFFICE_PLATFORM_SERVICES.computeWorker, workerFactory('current', freshWorkers))
    fresh = submit(client, 'factory-reentry'); freshFailure = assert.rejects(fresh.promise, error => error.code === 'COMPUTE_FAILED')
    return obsolete
  })
  client = ownedClient(t, studio)
  await rejected(submit(client)); await turn()
  assert.equal(obsolete.terminated, 1); assert.equal(obsolete.packets.length, 0)
  assert.ok(fresh); assert.equal(freshWorkers.length, 1)
  freshWorkers[0].fail(); await freshFailure
  registration.dispose()
})

test('bad factories and teardown failures do not fall back or leave queued promises unresolved', async t => {
  const workers = [], studio = runtime(t, workerFactory('broken-teardown', workers, { throwOnTerminate: true })), client = ownedClient(t, studio)
  const first = submit(client), second = submit(client, 'queued'), failures = [rejected(first), rejected(second)]
  const replacement = studio.provideService(sdk.OFFICE_PLATFORM_SERVICES.computeWorker, () => null)
  await Promise.all(failures)
  assert.equal(workers[0].terminated, 1)
  await assert.rejects(submit(client).promise, error => error.code === 'COMPUTE_PROTOCOL_MISMATCH')
  assert.throws(() => studio.provideService(sdk.OFFICE_PLATFORM_SERVICES.computeWorker, {}), /Worker 工厂/)
  replacement.dispose()
})

test('replacement retains revision, task budgets and the production numeric engine', async t => {
  const options = await nodeComputeWorkerOptions(), studio = runtime(t, options.workerFactory, { computeOptions: options, numericIndexMinRows: 1 })
  const client = studio.createComputeClient(options)
  t.onTestFinished(() => client.dispose())
  const result = await submit(client).promise
  assert.deepEqual([...result.output.indices], [1, 0]); assert.equal(client.isCurrent(result), true)
  const registration = studio.provideService(sdk.OFFICE_PLATFORM_SERVICES.computeWorker, options.workerFactory)
  assert.equal(client.isCurrent(result), false)
  assert.equal(client.isCurrent({ documentId: 'compute-owner', modelRevision: 3 }), true)
  assert.throws(() => client.setDocumentRevision('compute-owner', 2), error => error.code === 'COMPUTE_INVALID_INPUT')
  await assert.rejects(submit(client, 'compute-owner', { memoryBudgetBytes: client.memoryBudgetBytes + 1 }).promise, error => error.code === 'COMPUTE_MEMORY_LIMIT')
  const current = await submit(client).promise
  assert.deepEqual([...current.output.indices], [1, 0]); assert.equal(client.isCurrent(current), true)
  client.forgetDocument('compute-owner')
  const reopened = await submit(client).promise
  assert.deepEqual([...reopened.output.indices], [1, 0]); assert.equal(client.isCurrent(reopened), true)
  assert.equal(client.isCurrent(current), false, 'the same document ID/revision cannot revive a fulfilled result from its closed lifetime')
  const index = await studio.numericIndexService.sortRows({ rowCount: 2, columns: [[4, 1]], directions: ['ascending'], nullsLast: true },
    { documentId: studio.activeWorkbookId, modelRevision: 0 })
  assert.deepEqual([...index.indices], [1, 0])
  registration.dispose()
})

function formulaWorkbook(id = 'formula-transport-owner') {
  const workbook = sdk.createBlankWorkbook(); workbook.id = id; workbook.calculationMode = 'manual'
  const sheet = workbook.sheets[0]
  sheet.cells['0:0'] = sdk.createCell(0, 0, 1)
  sheet.cells['0:1'] = sdk.createCell(0, 1, 9); sheet.cells['0:1'].formula = '=A1+1'
  return workbook
}
function deferred() { let resolve; const promise = new Promise(done => { resolve = done }); return { promise, resolve } }

test('the default candidate formula service inherits replacement and never publishes cancelled caches', async t => {
  const entered = deferred(), freshEntered = deferred(), workers = [], freshWorkers = []
  const studio = runtime(t, workerFactory('formula-base', workers, { onInit: entered.resolve }),
    { workbook: formulaWorkbook(), formulaRecalculationOptions: workerOptions })
  const id = studio.activeWorkbookId, original = structuredClone(studio.getWorkbookModel(id))
  const pending = studio.prepareWorkbookCandidate(original, { recalculate: true }), failure = assert.rejects(pending, error => error.code === 'COMPUTE_STALE_RESULT')
  await entered.promise
  assert.equal(workers[0].packets.find(packet => packet.type === 'run').task.kind, 'formulaRecalculation')
  const registration = studio.provideService(sdk.OFFICE_PLATFORM_SERVICES.computeWorker, workerFactory('formula-new', freshWorkers, { onInit: freshEntered.resolve }))
  await failure
  assert.equal(workers[0].terminated, 1)
  assert.equal(studio.getWorkbookModel(id).sheets[0].cells['0:1'].value, 9)
  assert.equal(studio.editor.history.units[id].undo.length, 0)
  const fresh = studio.prepareWorkbookCandidate(original, { recalculate: true }), freshFailure = assert.rejects(fresh, error => error.code === 'COMPUTE_FAILED')
  await freshEntered.promise; await turn(); freshWorkers[0].fail(); await freshFailure
  registration.dispose()
})

test('a formula factory change during host encoding invalidates preparation before any dispatch', async t => {
  const workers = [], studio = runtime(t, workerFactory('encoding-base', workers))
  const { FormulaRecalculationService } = await server.ssrLoadModule('/packages/office-studio/src/features/formula/formula-recalculation-service.ts')
  const service = new FormulaRecalculationService(workerOptions, options => studio.createComputeClient(options))
  t.onTestFinished(() => service.dispose())
  const workbook = formulaWorkbook(studio.activeWorkbookId), cell = workbook.sheets[0].cells['0:0']; let registration
  Object.defineProperty(cell, 'value', { enumerable: true, configurable: true, get() {
    registration ??= studio.provideService(sdk.OFFICE_PLATFORM_SERVICES.computeWorker, workerFactory('encoding-new', workers))
    return 1
  } })
  await assert.rejects(service.recalculate(workbook, { documentId: workbook.id, modelRevision: 0 }), error => error.code === 'COMPUTE_STALE_RESULT')
  assert.equal(workers.length, 0, 'an invalid host-side snapshot cannot enter either Worker')
  registration.dispose()
})

test('production candidate and live formulas keep their engine and reject fulfilled candidates after replacement', async t => {
  const options = await nodeComputeWorkerOptions(), studio = runtime(t, options.workerFactory,
    { workbook: formulaWorkbook(), computeOptions: options, formulaRecalculationOptions: options })
  const id = studio.activeWorkbookId, prepared = await studio.prepareWorkbookCandidate(structuredClone(studio.getWorkbookModel(id)), { recalculate: true })
  assert.equal(prepared.workbook.sheets[0].cells['0:1'].value, 2)
  assert.equal(studio.getWorkbookModel(id).sheets[0].cells['0:1'].value, 9, 'a preview candidate is never published as content')
  const registration = studio.provideService(sdk.OFFICE_PLATFORM_SERVICES.computeWorker, options.workerFactory)
  assert.throws(prepared.assertCurrent, error => error.code === 'COMPUTE_STALE_RESULT')
  studio.executeFormulaCalculation(id)
  await studio.waitForWorkbookFormulas(id)
  assert.equal(studio.getWorkbookModel(id).sheets[0].cells['0:1'].value, 2)
  assert.equal(studio.editor.history.units[id].undo.length, 0, 'derived cache publication does not create an author edit')
  registration.dispose()
})
