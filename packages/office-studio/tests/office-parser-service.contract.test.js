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
