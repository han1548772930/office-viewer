import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'

// Deferred transport/lifetime contracts. These do not claim algorithm, browser
// Worker bundling, or matching WASM validation.
let server, sdk, auxiliary
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false, watch: null }, appType: 'custom', logLevel: 'error' })
  sdk = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
  auxiliary = await server.ssrLoadModule('/packages/office-studio/src/api/office-auxiliary-worker-service.ts')
})
afterAll(async () => { await server?.close() })
class ControlledWorker extends EventTarget {
  terminated = 0
  packets = []
  onerror = null
  postMessage(packet, transfer) { this.packets.push({ packet, transfer }) }
  terminate() { this.terminated++ }
  dispatchEvent(event) { this.onerror?.(event); return super.dispatchEvent(event) }
}

test('preconstruction workers share exclusive ownership with live studios and retire on task cleanup', t => {
  const raw = new ControlledWorker(), requests = []
  const facade = auxiliary.createBootstrapAuxiliaryWorker(request => { requests.push(request); return raw },
    auxiliary.defaultAuxiliaryWorkerRequest('documentSnapshot', 'opening-doc'))
  facade.postMessage({ prepare: true })
  assert.equal(requests[0].unitId, 'opening-doc'); assert.equal(requests[0].kind, 'documentSnapshot')
  const studio = runtime(t, () => raw)
  assert.throws(() => studio.createAuxiliaryWorker('smartArt'), error => error.code === 'WORKER_OWNER_REUSED')
  facade.terminate(); facade.terminate(); assert.equal(raw.terminated, 1)
  assert.throws(() => facade.postMessage({}), error => error.code === 'WORKER_OWNER_CLOSED')
  assert.throws(() => auxiliary.createBootstrapAuxiliaryWorker(() => raw, requests[0]), error => error.code === 'WORKER_OWNER_REUSED')
})
function runtime(t, factory) {
  const studio = new sdk.OfficeStudio({ initialFormulaComputing: sdk.CalculationMode.NO_CALCULATION, auxiliaryWorkerFactory: factory })
  t.onTestFinished(() => studio.dispose()); return studio
}
test('replacing a service rejects pending transport listeners before termination and revokes old sends', async t => {
  const raw = new ControlledWorker(), requests = []
  const studio = runtime(t, request => { requests.push(request); return raw })
  const worker = studio.createAuxiliaryWorker('formulaExpressions', studio.activeWorkbookId)
  const bytes = new Uint8Array([2, 4]), transfer = [bytes.buffer]
  worker.postMessage({ kind: 'contract', bytes }, transfer)
  assert.equal(raw.packets[0].transfer, transfer)
  assert.equal(requests[0].kind, 'formulaExpressions'); assert.equal(requests[0].unitId, studio.activeWorkbookId)
  assert.ok(requests[0].url instanceof URL); assert.equal(requests[0].options.type, 'module')
  const pending = new Promise((resolve, reject) => worker.addEventListener('error', event => {
    assert.equal(raw.terminated, 0); reject(new Error(event.message))
  }))
  const rejected = assert.rejects(pending, /替换|卸载/)
  const replacement = studio.provideService(sdk.OFFICE_PLATFORM_SERVICES.auxiliaryWorker, () => new ControlledWorker())
  await rejected; assert.equal(raw.terminated, 1)
  assert.throws(() => worker.postMessage({}), error => error.code === 'WORKER_SERVICE_CHANGED')
  worker.terminate(); assert.equal(raw.terminated, 1); replacement.dispose()
})
test('one child closes only its workers; closing the authority unit also closes sibling workers', t => {
  const workers = [], studio = runtime(t, () => { const worker = new ControlledWorker(); workers.push(worker); return worker })
  const unitId = studio.activeWorkbookId, first = studio.createWorkbenchContext(unitId), second = studio.createWorkbenchContext(unitId)
  const main = studio.createAuxiliaryWorker('pdfWriter', unitId)
  first.createAuxiliaryWorker('smartArt', unitId); second.createAuxiliaryWorker('documentSnapshot', unitId)
  first.dispose(); assert.deepEqual(workers.map(worker => worker.terminated), [0, 1, 0])
  main.postMessage({ stillAlive: true }); studio.disposeUnit(unitId)
  assert.deepEqual(workers.map(worker => worker.terminated), [1, 1, 1])
})
test('raw, exposed, and retired transports cannot be claimed by another owner', t => {
  const raw = new ControlledWorker(); let returned = raw
  const studio = runtime(t, () => returned), facade = studio.createAuxiliaryWorker('smartArt')
  assert.throws(() => studio.createAuxiliaryWorker('smartArt'), error => error.code === 'WORKER_OWNER_REUSED')
  assert.equal(raw.terminated, 0)
  returned = facade
  assert.throws(() => studio.createAuxiliaryWorker('smartArt'), error => error.code === 'WORKER_OWNER_REUSED')
  facade.terminate(); returned = raw
  assert.throws(() => studio.createAuxiliaryWorker('smartArt'), error => error.code === 'WORKER_OWNER_REUSED')
  assert.equal(raw.terminated, 1)
})
test('invalid transports preserve the interface error and factory reentry cannot publish an old owner', t => {
  const invalid = runtime(t, () => ({}))
  assert.throws(() => invalid.createAuxiliaryWorker('smartArt'), error => error.code === 'WORKER_API_MISSING')
  const raw = new ControlledWorker(); let registration, studio
  studio = runtime(t, () => {
    registration = studio.provideService(sdk.OFFICE_PLATFORM_SERVICES.auxiliaryWorker, () => new ControlledWorker())
    return raw
  })
  assert.throws(() => studio.createAuxiliaryWorker('pdfWriter'), error => error.code === 'WORKER_SERVICE_CHANGED')
  assert.equal(raw.terminated, 1); registration.dispose()
})
