// Deferred orchestration/identity/history drafts. Worker messages are mocked;
// actual Rust source restoration is covered by document_snapshot_tests.rs.
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { afterAll, afterEach, beforeAll, beforeEach, test, vi } from 'vitest'
import { createServer } from 'vite'

const fixture = JSON.parse(readFileSync(new URL('../../../tests/fixtures/docs/legacy-section-snapshot.json', import.meta.url), 'utf8'))
const copy = value => structuredClone(value), workers = [], studios = new Set()
let server, preparation, OfficeStudio, FOffice, createOfficeStudioAsync, layoutDocument, initializeParserWasm
class WorkerPort extends EventTarget {
  onmessage = null; onerror = null; onmessageerror = null; terminated = false; messages = []
  constructor() { super(); workers.push(this) }
  postMessage(message, transfer = []) { this.messages.push(structuredClone(message, { transfer })) }
  terminate() { this.terminated = true }
  dispatchEvent(event) { const accepted = super.dispatchEvent(event); this['on' + event.type]?.(event); return accepted }
  send(message) { this.dispatchEvent(new MessageEvent('message', { data: message })) }
}
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  preparation = await server.ssrLoadModule('/packages/office-studio/src/features/document/services/document-snapshot-preparation.ts')
  ;({ OfficeStudio } = await server.ssrLoadModule('/packages/office-studio/src/api/office-studio.ts'))
  ;({ FOffice } = await server.ssrLoadModule('/packages/office-studio/src/api/facade.ts'))
  ;({ createOfficeStudioAsync } = await server.ssrLoadModule('/packages/office-studio/src/api/office-studio-async.ts'))
  ;({ layoutDocument } = await server.ssrLoadModule('/packages/office-studio/src/features/document/layout/document-layout.ts'))
  ;({ initializeParserWasm } = await server.ssrLoadModule('/packages/office-studio/src/parser/wasm-modules.ts'))
})
beforeEach(() => { workers.length = 0; vi.stubGlobal('Worker', WorkerPort); vi.stubGlobal('window', { location: { href: 'https://office.test/' } }) })
afterEach(() => { for (const studio of studios) studio.dispose(); studios.clear(); vi.useRealTimers(); vi.unstubAllGlobals() })
afterAll(() => server?.close())
const flush = async () => { for (let index = 0; index < 8; index++) await Promise.resolve() }
function response(request) {
  const snapshot = JSON.parse(new TextDecoder().decode(request.bytes))
  snapshot.id = request.context.unitId
  snapshot.sectionSetup.columnProperties = [{ width: 100, paddingEnd: 20 }, { width: 240, paddingEnd: 0 }]
  snapshot.sectionSetup.columnSource = { version: 1, xml: '<w:cols xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:equalWidth="0"><w:col w:w="1500" w:space="300"/><w:col w:w="3600"/></w:cols>' }
  snapshot.metadata.source.sectionLayout[0].geometry.unsupportedFeatures = []
  return { type: 'success', context: request.context, snapshot, migratedSections: 1, metrics: { elapsedMs: 1,
    boundary: { inputCopies: 1, inputBytes: request.bytes.byteLength, outputCopies: 0, outputBytes: 0, rustBufferClones: 0, controlDtoConversions: 2, jsonConversions: 1 },
    transport: { inputTransfers: 1, inputBytes: request.bytes.byteLength, outputTransfers: 0, outputBytes: 0, structuredResultMessages: 1 } } }
}

test('ordinary complete snapshots keep synchronous APIs while only the missing native-source mapping requires preparation', () => {
  assert.equal(preparation.documentSnapshotNeedsNativePreparation(fixture), true)
  const complete = copy(fixture); complete.sectionSetup.columnProperties = [{ width: 100, paddingEnd: 20 }, { width: 240, paddingEnd: 0 }]
  assert.equal(preparation.documentSnapshotNeedsNativePreparation(complete), false)
  const studio = new OfficeStudio({ document: complete }); studios.add(studio)
  assert.equal(studio.activeDocumentId, complete.id); assert.equal(workers.length, 0)
  assert.throws(() => new OfficeStudio({ document: fixture }), error => error.code === 'DOCUMENT_SNAPSHOT_PREPARATION_REQUIRED')
  const malformed = copy(fixture); malformed.metadata.source.sectionLayout[0].geometry.unsupportedFeatures = 'explicitSectionColumnWidths'
  assert.throws(() => preparation.documentSnapshotNeedsNativePreparation(malformed), TypeError)
})

test('native preparation checks the first author setup and each later section marker independently', () => {
  const complete = copy(fixture), columns = [{ width: 100, paddingEnd: 20 }, { width: 240, paddingEnd: 0 }]
  complete.sectionSetup.columnProperties = copy(columns)
  complete.metadata.source.sectionLayout.push(copy(complete.metadata.source.sectionLayout[0]))
  complete.blocks.push({ id: 'later-section', type: 'sectionBreak', runs: [], style: {}, metadata: {}, sectionBreak: { type: 'nextPage', setup: {} } })
  assert.equal(preparation.documentSnapshotNeedsNativePreparation(complete), true)
  complete.blocks.at(-1).sectionBreak.setup.columnProperties = copy(columns)
  assert.equal(preparation.documentSnapshotNeedsNativePreparation(complete), false)
  delete complete.sectionSetup.columnProperties
  assert.equal(preparation.documentSnapshotNeedsNativePreparation(complete), true)
})

test('the asynchronous creation path publishes its document only after checked Rust preparation and starts with clean content history', async () => {
  const studio = new OfficeStudio(); studios.add(studio)
  const api = FOffice.newAPI(studio), events = [], before = copy(fixture)
  studio.events.addEvent('DocCreated', event => events.push(event.unitId))
  const opening = api.createDocumentAsync(copy(fixture)), worker = workers[0], request = worker.messages[0]
  assert.equal(studio.getDocumentModel(fixture.id), undefined); assert.deepEqual(events, [])
  worker.send(response(request)); const document = await opening
  assert.equal(document.id, fixture.id); assert.equal(studio.activeDocumentId, fixture.id); assert.deepEqual(events, [fixture.id])
  assert.deepEqual(document.getModel().blocks, before.blocks)
  assert.deepEqual(layoutDocument(document.getModel(), { measure: text => [...text].length * 10 }).pages[0].sections[0].columns.map(column => column.width), [100, 240])
  assert.equal(studio.editor.history.units[fixture.id]?.undo.length ?? 0, 0); assert.equal(studio.editor.history.isDirty(fixture.id), false)
  assert.deepEqual(fixture, before)
})

test('the async studio factory restores initial layout before construction and later public reopening needs no additional Worker', async () => {
  const opening = createOfficeStudioAsync({ document: copy(fixture) })
  const worker = workers[0]; worker.send(response(worker.messages[0]))
  const studio = await opening; studios.add(studio)
  const api = FOffice.newAPI(studio), document = api.getActiveDocument(), saved = document.save()
  const next = new OfficeStudio({ document: saved }); studios.add(next)
  assert.deepEqual(next.getDocumentModel(next.activeDocumentId).sectionSetup.columnProperties, document.getModel().sectionSetup.columnProperties)
  assert.equal(workers.length, 1); assert.equal(worker.terminated, true)
})

test('cancel and dispose reject pending source preparation without creating a partial document or history', async () => {
  for (const disposed of [false, true]) {
    const studio = new OfficeStudio(); studios.add(studio); const controller = new AbortController()
    const opening = studio.createDocumentAsync(copy(fixture), true, { signal: controller.signal }), rejection = assert.rejects(opening)
    const worker = workers.at(-1), request = worker.messages[0]
    if (disposed) studio.dispose(); else controller.abort()
    await rejection; assert.equal(worker.terminated, true)
    worker.send(response(request))
    assert.equal(studio.getDocumentModel(fixture.id), undefined)
  }
})

test('a stale owner context and wrong unit or copy statistics cannot publish a snapshot', async () => {
  for (const kind of ['stale', 'unit', 'copy', 'geometry']) {
    let current = true
    const studio = new OfficeStudio(); studios.add(studio)
    const opening = studio.createDocumentAsync(copy(fixture), true, { current: () => current }), rejection = assert.rejects(opening)
    const worker = workers.at(-1), result = response(worker.messages[0])
    if (kind === 'stale') current = false
    else if (kind === 'unit') result.context = { ...result.context, unitId: 'another-document' }
    else if (kind === 'copy') result.metrics.boundary.inputCopies = 0
    else result.snapshot.sectionSetup.columnProperties[0].width = 0
    worker.send(result); await rejection
    assert.equal(studio.getDocumentModel(fixture.id), undefined); assert.equal(worker.terminated, true)
  }
})

test('file reading participates in cancellation and deadlines before a Worker is allocated', async () => {
  vi.useFakeTimers()
  let finish
  const file = { name: 'legacy.office.json', size: 4, arrayBuffer: () => new Promise(resolve => { finish = resolve }) }
  const controller = new AbortController(), opening = preparation.openDocumentSnapshotFile(file, { signal: controller.signal, timeoutMs: 20 })
  const rejected = assert.rejects(opening); await flush(); controller.abort(); await rejected
  finish(new ArrayBuffer(4)); await flush(); assert.equal(workers.length, 0)
  const timed = preparation.openDocumentSnapshotFile(file, { timeoutMs: 20 }), timeout = assert.rejects(timed, error => error.code === 'PARSE_TIMEOUT')
  await flush(); await vi.advanceTimersByTimeAsync(20); await timeout
  finish(new ArrayBuffer(4)); await flush(); assert.equal(workers.length, 0)
})

test('resource budgets reject an oversized file before reading and parser modules must expose the new snapshot endpoint', async () => {
  let reads = 0
  await assert.rejects(() => preparation.openDocumentSnapshotFile({ size: 100, arrayBuffer: () => { reads++; return Promise.resolve(new ArrayBuffer(100)) } },
    { budget: { maxInputBytes: 10 } }), error => error.code === 'WASM_MEMORY_LIMIT')
  assert.equal(reads, 0); assert.equal(workers.length, 0)
  await assert.rejects(() => initializeParserWasm({ default: async () => ({ memory: new WebAssembly.Memory({ initial: 1 }) }), parser_protocol_version: () => 2,
    parse_office: async () => ({}) }), error => error.code === 'WASM_API_MISSING')
})

test('new source preparation supersedes the old Worker and late results cannot replace the new request', async () => {
  const first = preparation.prepareDocumentSnapshotInput(copy(fixture)), rejection = assert.rejects(first, error => error.code === 'SUPERSEDED')
  const old = workers[0], oldRequest = old.messages[0]
  const next = copy(fixture); next.id = 'new-legacy-snapshot'
  const second = preparation.prepareDocumentSnapshotInput(next), current = workers[1]
  await rejection; old.send(response(oldRequest)); current.send(response(current.messages[0]))
  const result = await second
  assert.equal(result.id, next.id); assert.equal(old.terminated, true); assert.equal(current.terminated, true)
})
