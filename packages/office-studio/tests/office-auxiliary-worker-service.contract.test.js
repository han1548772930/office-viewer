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


test('embedded studios use independent transports, follow parent owner changes and preserve child overrides', async t => {
  const { createEmbeddedOfficeStudio } = await server.ssrLoadModule('/packages/office-studio/src/api/office-studio.ts')
  const { officePluginsFor } = await server.ssrLoadModule('/packages/office-studio/src/api/office-plugins.ts')
  const workers = [], factory = () => { const raw = new ControlledWorker(); workers.push(raw); return raw }
  const parent = runtime(t, factory), keys = sdk.OFFICE_PLATFORM_SERVICES
  parent.provideService(keys.pdfSigner, () => { throw new Error('parent only') })
  parent.provideService(keys.computeWorker, factory)
  const child = createEmbeddedOfficeStudio(parent, { initialFormulaComputing: sdk.CalculationMode.NO_CALCULATION })
  const registry = officePluginsFor(child)
  assert.equal(registry.findService(keys.pdfSigner), undefined)
  assert.equal(registry.findService(keys.computeWorker), factory)
  parent.createAuxiliaryWorker('smartArt'); child.createAuxiliaryWorker('smartArt')
  assert.equal(workers.length, 2)
  const same = parent.provideService(keys.auxiliaryWorker, factory)
  assert.deepEqual(workers.map(worker => worker.terminated), [1, 1])
  const local = new ControlledWorker(), own = child.provideService(keys.auxiliaryWorker, () => local)
  child.createAuxiliaryWorker('smartArt'); same.dispose()
  assert.equal(local.terminated, 0)
  own.dispose(); assert.equal(local.terminated, 1)
  child.createAuxiliaryWorker('smartArt'); parent.dispose()
  assert.equal(workers.at(-1).terminated, 1); assert.equal(child.isDisposed, true)
})


test('failed embedded construction releases acquired services and leaves the parent and borrowed client alive', async t => {
  const { createEmbeddedOfficeStudio } = await server.ssrLoadModule('/packages/office-studio/src/api/office-studio.ts')
  const raw = new ControlledWorker(), parent = runtime(t, () => raw)
  let disposed = 0, borrowedReleased = 0
  const failure = new Error('candidate initialization failed')
  assert.throws(() => createEmbeddedOfficeStudio(parent, {
    computeClient: { dispose() { borrowedReleased++ } },
    formulaServiceFactory(purpose) {
      if (purpose === 'candidate') throw failure
      return { dispose() { disposed++; throw new Error('live cleanup failed') } }
    },
  }), error => error === failure)
  assert.equal(disposed, 1)
  assert.equal(borrowedReleased, 0)
  parent.createAuxiliaryWorker('smartArt')
  const replacement = parent.provideService(sdk.OFFICE_PLATFORM_SERVICES.auxiliaryWorker, () => new ControlledWorker())
  assert.equal(raw.terminated, 1)
  const child = createEmbeddedOfficeStudio(parent, { initialFormulaComputing: sdk.CalculationMode.NO_CALCULATION })
  const nested = createEmbeddedOfficeStudio(child, { initialFormulaComputing: sdk.CalculationMode.NO_CALCULATION })
  child.dispose()
  assert.equal(nested.isDisposed, true)
  assert.equal(parent.isDisposed, false)
  replacement.dispose()
  assert.equal(disposed, 1)
})

test('OLE preview rejects malformed, stale and unmetered replies and releases its transport exactly once', async t => {
  const { convertOlePresentation } = await server.ssrLoadModule('/packages/office-studio/src/features/attachments/office-ole-preview.ts')
  const previous = Object.getOwnPropertyDescriptor(globalThis, 'window')
  if (!globalThis.window) Object.defineProperty(globalThis, 'window', { configurable: true, value: { location: { href: 'http://localhost/' } } })
  t.onTestFinished(() => { if (previous) Object.defineProperty(globalThis, 'window', previous); else delete globalThis.window })
  const workers = [], studio = runtime(t, () => { const raw = new ControlledWorker(); workers.push(raw); return raw })
  const dataBase64 = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='
  const png = { mimeType: 'image/png', dataBase64, size: atob(dataBase64).length }
  const run = (signal, source = png) => convertOlePresentation(studio, studio.activeWorkbookId, 7, source, 'image/bmp', signal)
  await assert.rejects(run(new AbortController().signal, { ...png, size: 3 * 1024 * 1024 + 1 }))
  await assert.rejects(run(new AbortController().signal, { ...png, dataBase64: 'iVBORw0KGgo=', size: 8 }))
  assert.equal(workers.length, 0)
  for (const fault of ['format', 'revision', 'request', 'metrics', 'partial', 'abort', 'replace']) {
    const controller = new AbortController(), result = run(controller.signal), worker = workers.at(-1)
    const { packet, transfer } = worker.packets[0], deliver = worker.onmessage
    assert.equal(transfer[0], packet.input.buffer)
    const bytes = Uint8Array.from(Buffer.from('Qk06AAAAAAAAADYAAAAoAAAAAQAAAAEAAAABABgAAAAAAAQAAAAAAAAAAAAAAAAAAAAAAAAAAAD/AA==', 'base64'))
    const inputBytes = png.size, outputBytes = bytes.length
    const data = { type: 'success', bytes, mime: packet.mime, context: structuredClone(packet.context), metrics: { elapsedMs: 1,
      boundary: { inputCopies: 1, inputBytes, outputCopies: 1, outputBytes, rustBufferClones: 0, controlDtoConversions: 2, jsonConversions: 0 },
      transport: { inputTransfers: 1, inputBytes, outputTransfers: 1, outputBytes, structuredResultMessages: 0 } } }
    if (fault === 'format') data.bytes.set(packet.input.subarray(0, 8))
    if (fault === 'revision') data.context.baseRevision++
    if (fault === 'request') data.context.requestId += '-expired'
    if (fault === 'metrics') data.metrics.transport.outputBytes--
    if (fault === 'partial') { data.bytes = new Uint8Array(outputBytes + 1).subarray(0, outputBytes); data.bytes.set(bytes) }
    if (fault === 'abort') controller.abort()
    if (fault === 'replace') {
      const service = studio.provideService(sdk.OFFICE_PLATFORM_SERVICES.auxiliaryWorker, () => new ControlledWorker())
      t.onTestFinished(() => service.dispose())
    }
    deliver({ data })
    await assert.rejects(result, error => fault === 'abort' ? error.name === 'AbortError' : error instanceof Error)
    assert.equal(worker.terminated, 1)
    assert.equal(worker.onmessage, null)
  }
})
