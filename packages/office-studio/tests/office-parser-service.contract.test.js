import assert from 'node:assert/strict'
import { beforeAll, afterAll, test } from 'vitest'
import { createServer } from 'vite'

let server, product
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false, watch: null }, appType: 'custom', logLevel: 'error' })
  product = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
})
afterAll(async () => { await server?.close() })
const file = () => new File(['source'], 'sample.xlsx')
const deferred = () => { let resolve; const promise = new Promise(done => { resolve = done }); return { promise, resolve } }
function imported(file, options, marker) {
  const model = product.createBlankWorkbook(); model.id = options.unitId; model.metadata = { marker }
  return { kind: 'workbook', model, format: 'xlsx', fileName: file.name, size: file.size, parserVersion: 'contract', diagnostics: [], stats: {}, capabilities: [] }
}
function runtime(t, parserFactory) {
  const studio = new product.OfficeStudio({ parserFactory, initialFormulaComputing: product.CalculationMode.NO_CALCULATION })
  t.onTestFinished(() => studio.dispose())
  return studio
}

test('parser port replacement restores the previous owner and cannot return another file/unit', async t => {
  let disposed = 0
  const factory = marker => () => ({ parse: async (file, options) => imported(file, options, marker), dispose() { disposed++ } })
  const studio = runtime(t, factory('base')), key = product.OFFICE_PLATFORM_SERVICES.parser
  const upper = studio.provideService(key, factory('plugin'))
  let client = studio.createParserClient()
  assert.equal((await client.parse(file())).model.metadata.marker, 'plugin'); client.dispose()
  upper.dispose(); client = studio.createParserClient()
  assert.equal((await client.parse(file())).model.metadata.marker, 'base'); client.dispose()
  assert.equal(disposed, 2, 'each actual backend has one release')
  const malformed = studio.provideService(key, () => ({ parse: async (file, options) => ({ ...imported(file, options), fileName: 'another.xlsx' }), dispose() {} }))
  client = studio.createParserClient()
  await assert.rejects(client.parse(file()), error => error.code === 'WASM_PROTOCOL_MISMATCH')
  client.dispose(); malformed.dispose()
  assert.throws(() => studio.provideService(key, {}), /解析服务/)
})

test('unloading a parser plugin cancels an uncooperative backend and ignores its late result', async t => {
  const ready = deferred(), result = deferred(); let disposed = 0, input, options
  const studio = runtime(t), plugin = await studio.registerPlugin({ id: 'parser-owner', install(context) {
    context.provide(product.OFFICE_PLATFORM_SERVICES.parser, () => ({ parse(file, request) { input = file; options = request; ready.resolve(); return result.promise }, dispose() { disposed++ } }))
  } })
  const client = studio.createParserClient(), pending = client.parse(file())
  const rejected = assert.rejects(pending, error => error.code === 'PARSE_STALE_RESULT')
  await ready.promise; plugin.dispose(); await rejected
  assert.equal(disposed, 1); assert.equal(options.signal.aborted, true)
  result.resolve(imported(input, options, 'late')); await Promise.resolve()
  await assert.rejects(client.parse(file()), error => error.code === 'DISPOSED')
})

test('instance parser stores have independent cancellation and plugin adapters retain admission checks', async t => {
  const firstReady = deferred(), secondReady = deferred(), firstResult = deferred(), secondResult = deferred()
  let firstRequest, secondRequest
  const first = runtime(t, () => ({ parse(file, options) { firstRequest = { file, options }; firstReady.resolve(); return firstResult.promise }, dispose() {} }))
  const second = runtime(t, () => ({ parse(file, options) { secondRequest = { file, options }; secondReady.resolve(); return secondResult.promise }, dispose() {} }))
  const a = first.editor.parser.parse(file()), b = second.editor.parser.parse(file())
  await Promise.all([firstReady.promise, secondReady.promise])
  first.editor.parser.cancel()
  assert.equal(firstRequest.options.signal.aborted, true)
  assert.equal(secondRequest.options.signal.aborted, false, 'cancelling another instance never aborts this parser')
  secondResult.resolve(imported(secondRequest.file, secondRequest.options, 'second'))
  assert.equal((await b).model.metadata.marker, 'second'); assert.equal(await a, undefined)
  firstResult.resolve(imported(firstRequest.file, firstRequest.options, 'late'))
  let started = 0
  const studio = runtime(t, () => { started++; return { parse: async (file, options) => imported(file, options), dispose() {} } })
  const client = studio.createParserClient()
  await assert.rejects(client.parse(file(), { budget: { maxInputBytes: 1 } }), error => error.code === 'WASM_MEMORY_LIMIT')
  await assert.rejects(client.parse(file(), { isCurrent: () => false }), error => error.code === 'PARSE_STALE_RESULT')
  assert.equal(started, 0, 'invalid budget and stale owners never invoke the adapter')
  client.dispose()
})


test('a malformed factory releases its resource and a shared active backend is never closed by a rejected owner', async t => {
  let malformedDisposed = 0, sharedDisposed = 0
  const ready = deferred(), output = deferred()
  const shared = { parse(file, options) { ready.resolve({ file, options }); return output.promise }, dispose() { sharedDisposed++ } }
  const studio = runtime(t, () => shared), first = studio.createParserClient(), second = studio.createParserClient()
  const pending = first.parse(file()), input = await ready.promise
  await assert.rejects(second.parse(file()), error => error.code === 'WASM_PROTOCOL_MISMATCH')
  assert.equal(sharedDisposed, 0)
  output.resolve(imported(input.file, input.options, 'original'))
  assert.equal((await pending).model.metadata.marker, 'original')
  assert.equal(sharedDisposed, 1)
  first.dispose(); second.dispose()
  const registration = studio.provideService(product.OFFICE_PLATFORM_SERVICES.parser, () => ({ dispose() { malformedDisposed++ } }))
  const broken = studio.createParserClient()
  await assert.rejects(broken.parse(file()), error => error.code === 'WASM_PROTOCOL_MISMATCH')
  assert.equal(malformedDisposed, 1)
  broken.dispose(); registration.dispose()
})

test('conversion imports in one instance own independent parsers and inherit its adapter', async t => {
  const jobs = [], ready = deferred()
  const studio = runtime(t, () => ({ parse(file, options) {
    const output = deferred(); jobs.push({ file, options, output }); if (jobs.length === 2) ready.resolve(); return output.promise
  }, dispose() {} }))
  const { OfficeConversionService } = await server.ssrLoadModule('/packages/office-studio/src/api/office-conversion.ts')
  const service = new OfficeConversionService(studio)
  t.onTestFinished(() => service.dispose())
  const controller = new AbortController(), first = service.importSheetToSnapshot(file(), { signal: controller.signal })
  const rejected = assert.rejects(first, error => error.code === 'CANCELLED')
  const second = service.importSheetToSnapshot(file())
  await ready.promise; controller.abort(); await rejected
  assert.equal(jobs[0].options.signal.aborted, true)
  assert.equal(jobs[1].options.signal.aborted, false)
  jobs[1].output.resolve(imported(jobs[1].file, jobs[1].options, 'second'))
  assert.equal((await second).id, jobs[1].options.unitId)
  jobs[0].output.resolve(imported(jobs[0].file, jobs[0].options, 'late'))
})
