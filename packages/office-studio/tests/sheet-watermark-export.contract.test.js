// Deferred orchestration contracts. Raster/network and Worker are controlled
// here; the separate Office browser fixture uses the real Canvas and WASM.
import assert from 'node:assert/strict'
import { afterEach, test, vi } from 'vitest'
const jobs = vi.hoisted(() => ({ raster: [], document: [] }))
vi.mock('../src/features/sheet-watermark/sheet-watermark-raster.ts', () => ({
  prepareSheetWatermarkOfficeTile: (model, options) => new Promise((resolve, reject) => {
    const release = () => options.signal?.removeEventListener('abort', abort)
    const abort = () => { release(); reject(new DOMException('cancelled raster', 'AbortError')) }
    jobs.raster.push({ model, options, resolve: () => { release(); resolve({ watermark: model,
      tile: { source: 'data:image/png;base64,AA==', width: 1, height: 1, offsetX: 0, offsetY: 0, repeat: true } }) } })
    options.signal?.addEventListener('abort', abort, { once: true }); if (options.signal?.aborted) abort()
  }),
}))
vi.mock('../src/features/document/services/document-code-tab-export.ts', () => ({
  prepareDocumentCodeTabExport: (model, options) => new Promise((resolve, reject) => {
    const release = () => options.signal?.removeEventListener('abort', abort)
    const abort = () => { release(); reject(new Error('cancelled font preparation')) }
    jobs.document.push({ model, options, resolve: () => { release(); resolve(model) } })
    options.signal?.addEventListener('abort', abort, { once: true }); if (options.signal?.aborted) abort()
  }),
}))
import { createBlankWorkbook, createBlankDocument } from '../src/domain/model.ts'
import { createSheetWatermark } from '../src/features/sheet-watermark/sheet-watermark-model.ts'
import { prepareSheetWatermarkExport } from '../src/features/sheet-watermark/sheet-watermark-export.ts'
import { writerSnapshotBytes } from '../src/platform/wasm/snapshot-budget.ts'
import { exportOfficeModel, resetOfficeWriter } from '../src/services/exportService.ts'

const workers = []
class ControlledWorker {
  constructor() { this.requests = []; this.terminated = false; workers.push(this) }
  postMessage(request) { this.requests.push(request) }
  terminate() { this.terminated = true }
}
function platform() {
  vi.stubGlobal('Worker', ControlledWorker); vi.stubGlobal('window', { location: { href: 'http://localhost/' } })
}
const model = () => ({ ...createBlankWorkbook(), id: 'watermark-export', watermark: createSheetWatermark('text', { content: 'CAPTURED' }) })
const ticks = async () => { for (let index = 0; index < 12; index++) await Promise.resolve() }
afterEach(() => { resetOfficeWriter(); jobs.raster.length = 0; jobs.document.length = 0; workers.length = 0; vi.unstubAllGlobals() })

test('a detached export without watermark drops any untrusted transient tile and never allocates a raster', async () => {
  const input = createBlankWorkbook(); input.officeSheetWatermarkTile = { source: 'stale' }
  const value = await prepareSheetWatermarkExport(input, { deadline: performance.now() + 1000, maxWorkingBytes: 1024 })
  assert.equal(value.officeSheetWatermarkTile, undefined); assert.equal(input.officeSheetWatermarkTile.source, 'stale'); assert.equal(jobs.raster.length, 0)
})

test('aborting during watermark preparation rejects before Worker creation and aborts its actual raster owner', async () => {
  platform(); const controller = new AbortController(), result = exportOfficeModel('workbook', model(), { signal: controller.signal })
  const rejected = assert.rejects(result, error => error.code === 'CANCELLED')
  await ticks(); assert.equal(jobs.raster.length, 1); controller.abort(); await rejected
  assert.equal(jobs.raster[0].options.signal.aborted, true); assert.equal(workers.length, 0)
})

test('a newer document export cancels workbook image/font preparation through the shared generation', async () => {
  platform(); const controller = new AbortController()
  const first = exportOfficeModel('workbook', model()), firstRejected = assert.rejects(first, error => error.code === 'CANCELLED')
  await ticks()
  const second = exportOfficeModel('document', createBlankDocument(), { signal: controller.signal })
  const secondRejected = assert.rejects(second, error => error.code === 'CANCELLED')
  await ticks(); assert.equal(jobs.raster[0].options.signal.aborted, true); assert.equal(jobs.document.length, 1)
  controller.abort(); await Promise.all([firstRejected, secondRejected]); assert.equal(workers.length, 0)
})

test('a newer workbook export cancels document font preparation before starting its own raster', async () => {
  platform(); const controller = new AbortController()
  const first = exportOfficeModel('document', createBlankDocument()), firstRejected = assert.rejects(first, error => error.code === 'CANCELLED')
  await ticks()
  const second = exportOfficeModel('workbook', model(), { signal: controller.signal }), secondRejected = assert.rejects(second, error => error.code === 'CANCELLED')
  await ticks(); assert.equal(jobs.document[0].options.signal.aborted, true); assert.equal(jobs.raster.length, 1)
  controller.abort(); await Promise.all([firstRejected, secondRejected]); assert.equal(workers.length, 0)
})

test('one timeout includes watermark preparation and retains its own error code', async () => {
  platform()
  await assert.rejects(exportOfficeModel('workbook', model(), { timeoutMs: 10 }), error => error.code === 'EXPORT_TIMEOUT')
  assert.equal(jobs.raster[0].options.signal.aborted, true); assert.equal(workers.length, 0)
})

test('model revision invalidation during raster preparation rejects a stale result without submitting a writer task', async () => {
  platform(); let current = true
  const result = exportOfficeModel('workbook', model(), { isCurrent: () => current })
  const rejected = assert.rejects(result, error => error.code === 'EXPORT_STALE_RESULT')
  await ticks(); current = false; jobs.raster[0].resolve(); await rejected; assert.equal(workers.length, 0)
})

test('preparation captures all workbook content before awaits and submits only the original owned author snapshot', async () => {
  platform(); const input = model(), controller = new AbortController()
  const result = exportOfficeModel('workbook', input, { signal: controller.signal }), rejected = assert.rejects(result, error => error.code === 'CANCELLED')
  await ticks(); input.watermark.config.text.content = 'LATER'; input.name = 'Later name'
  jobs.raster[0].resolve(); await ticks()
  const snapshot = JSON.parse(workers[0].requests[0].data)
  assert.equal(snapshot.watermark.config.text.content, 'CAPTURED'); assert.notEqual(snapshot.name, 'Later name')
  assert.match(snapshot.officeSheetWatermarkTile.authorFingerprint, /^[0-9a-f]{16}$/)
  assert.equal(input.officeSheetWatermarkTile, undefined); controller.abort(); await rejected
})

test('UTF-8 snapshot budget is enforced at the worker boundary and propagated to the exporter', async () => {
  platform(); const input = createBlankWorkbook(); input.name = '界'.repeat(2000)
  const result = exportOfficeModel('workbook', input, { budget: { maxInputBytes: JSON.stringify(input).length + 100, maxWorkingBytes: 1024 * 1024 } })
  const rejected = assert.rejects(result, error => error.code === 'WASM_MEMORY_LIMIT')
  await ticks(); assert.equal(workers.length, 1)
  const request = workers[0].requests[0]
  assert.equal(JSON.parse(request.data).name, input.name)
  let failure
  try { writerSnapshotBytes(request.data, request.context.budget) } catch (error) { failure = error }
  assert.equal(failure?.code, 'WASM_MEMORY_LIMIT')
  workers[0].onmessage({ data: { type: 'error', context: request.context, error: { code: failure.code, message: failure.message } } })
  await rejected
})

test('author budget failure happens before allocating network/Canvas preparation', async () => {
  await assert.rejects(prepareSheetWatermarkExport(model(), { deadline: performance.now() + 1000, maxWorkingBytes: 32 }), error => error.code === 'WASM_MEMORY_LIMIT')
  assert.equal(jobs.raster.length, 0)
})
