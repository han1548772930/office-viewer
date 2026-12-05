import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { resolve } from 'node:path'
import { chromium } from '@playwright/test'
import { createServer } from 'vite'

const fontPath = process.argv[2]
if (!fontPath) throw new Error('Pass a font file with Arabic and Latin glyphs as the first argument.')
const artifact = resolve(process.argv[3] ?? 'public/compute')
const files = new Map([
  ['/shape-font.bin', ['application/octet-stream', await readFile(fontPath)]],
  ['/office_compute.js', ['text/javascript', await readFile(resolve(artifact, 'office_compute.js'))]],
  ['/office_compute_bg.wasm', ['application/wasm', await readFile(resolve(artifact, 'office_compute_bg.wasm'))]],
])
const origin = 'http://127.0.0.1:4325'
const server = await createServer({
  configFile: 'tests/benchmarks/vite.config.ts',
  server: { host: '127.0.0.1', port: 4325, strictPort: true },
  optimizeDeps: { entries: ['packages/office-studio/src/features/document/layout/document-text-preparation.ts',
    'packages/office-studio/src/compute/compute.worker.ts'] },
  plugins: [{ name: 'document-shaping-fixtures', configureServer(server) {
    server.middlewares.use((request, response, next) => {
      const file = files.get(new URL(request.url ?? '/', origin).pathname)
      if (!file) { next(); return }
      response.setHeader('Content-Type', file[0])
      response.end(file[1])
    })
  } }],
})

let browser
try {
  await server.listen()
  browser = await chromium.launch({ channel: 'msedge' })
  const page = await browser.newPage()
  page.on('pageerror', error => console.error(error.message))
  page.on('response', response => { if (response.status() >= 400) console.error(response.status(), response.url()) })
  await page.route(origin + '/document-shaping-benchmark', route =>
    route.fulfill({ contentType: 'text/html', body: '<title>Document shaping benchmark</title>' }))
  await page.goto(origin + '/document-shaping-benchmark')
  const result = await page.evaluate(async () => {
    const root = '/packages/office-studio/src'
    const [{ OfficeComputeClient }, { DocumentTextPreparation }, { documentShapedText, documentShapingOutlines }] = await Promise.all([
      import(root + '/compute/client.ts'),
      import(root + '/features/document/layout/document-text-preparation.ts'),
      import(root + '/features/document/layout/document-shaped-text.ts'),
    ])
    const bytes = new Uint8Array(await (await fetch('/shape-font.bin')).arrayBuffer())
    const font = '16px Fixture', features = ['kern[1:5]=0']
    const asset = { id: 'bench-face', sha256: 'benchmark', features }
    const loaded = { asset, bytes }
    const requests = Array.from({ length: 16 }, (_, index) => index % 2
      ? { text: `بب${index}س`, direction: 'rtl', context: { before: 'ب', after: 'ا' } }
      : { text: `office${index}`, direction: 'ltr', context: { before: 'A', after: ' V' } })
    const measure = { measure: text => text.length * 8 }
    const client = new OfficeComputeClient({ wasmModuleUrl: new URL('/office_compute.js', location.href).href })
    const preparation = new DocumentTextPreparation(client)
    const document = { documentId: 'shaping-benchmark', modelRevision: 1 }
    const signature = shape => shape && [shape.width, shape.clusters.map(cluster => [cluster.start, cluster.end, cluster.width, cluster.ascender,
      cluster.descender, cluster.carets, cluster.paths.map(({ outline, x, y }) => [x, y, outline.bounds,
        [...outline.commands.subarray(outline.start, outline.end)], [...outline.coordinates.subarray(outline.start * 6, outline.end * 6)]])])]
    const summarize = (elapsedMs, stats) => ({ elapsedMs, jobs: stats.length,
      preparationInputBytes: stats.reduce((total, item) => total + item.preparation.inputBytes, 0),
      workerTransferBytes: stats.reduce((total, item) => total + item.metrics.transport.inputBytes, 0),
      wasmInputCopyBytes: stats.reduce((total, item) => total + item.metrics.boundary.inputBytes, 0),
      wasmOutputCopyBytes: stats.reduce((total, item) => total + item.metrics.boundary.outputBytes, 0) })
    async function single(request) {
      const source = request.context.before + request.text + request.context.after, start = request.context.before.length
      const text = Uint16Array.from({ length: source.length }, (_, index) => source.charCodeAt(index))
      const segments = new Uint32Array([start, request.text.length, request.direction === 'rtl' ? 1 : 0])
      const fontBytes = bytes.slice(), inputBytes = text.byteLength + segments.byteLength + fontBytes.byteLength
      const result = await client.submit({ kind: 'documentShaping', text, segments, fontBytes,
        params: { textUnits: source.length, segmentCount: 1, fontBytesLength: bytes.byteLength, faceIndex: 0, fontSizePx: 16, features } },
      { ...document, ownership: 'transfer', priority: 'interactive' }).promise
      const { output } = result
      const shape = output.missingGlyphs || output.missingOutlines ? undefined : documentShapedText(output, request.text, start,
        font, request.direction, measure, documentShapingOutlines(output), 0, output.glyphCount)
      return { shape, stats: { ...result, preparation: { inputBytes } } }
    }
    try {
      await single(requests[0])
      const beforeStart = performance.now(), original = []
      for (const request of requests) original.push(await single(request))
      const before = summarize(performance.now() - beforeStart, original.map(value => value.stats))
      const actualStats = [], afterStart = performance.now()
      const actual = await preparation.layout(measurer => requests.map(request => measurer.shape(request.text, font, request.direction, request.context)),
        measure, { ...document, fonts: { find: () => loaded }, onMetrics: stats => actualStats.push(stats) })
      const after = summarize(performance.now() - afterStart, actualStats)
      return { fontBytes: bytes.byteLength, segments: requests.length, before, after,
        hadOutlines: original.every(value => value.shape?.clusters.some(cluster => cluster.paths.length)),
        equivalent: JSON.stringify(original.map(value => signature(value.shape))) === JSON.stringify(actual.map(signature)) }
    } catch (error) {
      throw new Error([error.code, error.message, error.details].filter(Boolean).join(' | '))
    } finally { preparation.dispose(); client.dispose() }
  })
  assert.equal(result.hadOutlines, true)
  assert.equal(result.equivalent, true)
  assert.equal(result.after.jobs, 1)
  assert.ok(result.after.wasmInputCopyBytes < result.before.wasmInputCopyBytes)
  console.log(JSON.stringify({ browser: browser.version(), ...result }, null, 2))
} finally {
  await browser?.close()
  await server.close()
}
