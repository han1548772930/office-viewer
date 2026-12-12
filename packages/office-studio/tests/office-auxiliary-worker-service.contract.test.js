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
test('signature tasks use the configured auxiliary transport and reject replacement before publishing', async t => {
  const requests = [], raw = new ControlledWorker()
  const studio = runtime(t, request => { requests.push(request); return raw })
  const previous = Object.getOwnPropertyDescriptor(globalThis, 'window')
  if (!globalThis.window) Object.defineProperty(globalThis, 'window', { configurable: true, value: { location: { href: 'http://localhost/' } } })
  t.onTestFinished(() => { if (previous) Object.defineProperty(globalThis, 'window', previous); else delete globalThis.window })
  const client = studio.createSignatureClient(); t.onTestFinished(() => client.dispose())
  const pending = client.inspect(new Uint8Array([1, 2, 3]), { unitId: studio.activeWorkbookId, baseRevision: 0 })
  const rejected = assert.rejects(pending, /Worker|替换|卸载/)
  for (let index = 0; index < 12 && !raw.packets.length; index++) await Promise.resolve()
  assert.equal(requests.length, 1); assert.equal(requests[0].kind, 'officeSignature')
  assert.equal(requests[0].unitId, studio.activeWorkbookId)
  assert.equal(raw.packets[0].packet.action, 'inspect')
  const service = studio.provideService(sdk.OFFICE_PLATFORM_SERVICES.auxiliaryWorker, () => new ControlledWorker())
  t.onTestFinished(() => service.dispose())
  await rejected; assert.equal(raw.terminated, 1)
})
test('PFX secrets are copied for transport and wiped on cancellation without changing caller input', async t => {
  const raw = new ControlledWorker(), studio = runtime(t, () => raw)
  const previous = Object.getOwnPropertyDescriptor(globalThis, 'window')
  if (!globalThis.window) Object.defineProperty(globalThis, 'window', { configurable: true, value: { location: { href: 'http://localhost/' } } })
  t.onTestFinished(() => { if (previous) Object.defineProperty(globalThis, 'window', previous); else delete globalThis.window })
  const client = studio.createSignatureClient(); t.onTestFinished(() => client.dispose())
  const key = new Uint8Array([0x30, 1, 0]), password = new TextEncoder().encode('secret'), controller = new AbortController()
  const pending = client.sign(new Uint8Array([1, 2]), { privateKey: key, privateKeyPassword: password, keyFormat: 'pkcs12', pkcs12KeyIndex: 2 },
    { unitId: studio.activeWorkbookId, baseRevision: 0, signal: controller.signal })
  const rejected = assert.rejects(pending, /取消|关闭/)
  for (let index = 0; index < 12 && !raw.packets.length; index++) await Promise.resolve()
  const packet = raw.packets[0].packet
  assert.equal(packet.keyFormat, 'pkcs12'); assert.equal(packet.pkcs12KeyIndex, 2); assert.equal(packet.certificates, undefined)
  assert.notEqual(packet.privateKey, key.buffer); assert.notEqual(packet.privateKeyPassword, password.buffer)
  controller.abort(); await rejected
  assert.deepEqual(key, new Uint8Array([0x30, 1, 0])); assert.equal(new TextDecoder().decode(password), 'secret')
  // The mock keeps transferable buffers attached to expose fallback cleanup.
  assert.ok(new Uint8Array(packet.privateKey).every(byte => byte === 0))
  assert.ok(new Uint8Array(packet.privateKeyPassword).every(byte => byte === 0))
})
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


test('a unit closed synchronously by a Worker factory cannot publish a late transport', t => {
  const raw = new ControlledWorker()
  const studio = runtime(t, ({ unitId }) => { studio.disposeUnit(unitId); return raw })
  const unitId = studio.activeWorkbookId
  assert.throws(() => studio.createAuxiliaryWorker('pdfWriter', unitId), error => error.code === 'WORKER_SERVICE_CHANGED')
  assert.equal(raw.terminated, 1)
  assert.deepEqual(raw.packets, [])
  studio.dispose()
  assert.equal(raw.terminated, 1)
})
