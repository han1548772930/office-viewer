import { chromium } from '@playwright/test'
import { createServer } from 'vite'
import { createHash } from 'node:crypto'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { cpus, totalmem } from 'node:os'
import { resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const root = fileURLToPath(new URL('../..', import.meta.url))
const filterOnly = process.argv[2] === 'filter'
const beforeDirectory = filterOnly ? 'test-results/allocator-filter/before'
  : 'test-results/unified-validation-2026-12-03/allocator-before/compute'
const output = resolve(root, filterOnly ? 'test-results/allocator-filter/benchmark.json'
  : 'test-results/unified-validation-2026-12-03/allocator-benchmark.json')
const beforePath = `/${beforeDirectory}/office_compute.js`
const afterPath = filterOnly ? '/test-results/allocator-filter/after/office_compute.js' : '/compute/office_compute.js'
const sizes = [100001, 1000000]
const iterations = 5
const operations = filterOnly ? ['filter', 'filter-dense'] : ['sort', 'filter']
const manifest = filterOnly ? { files: await Promise.all(['office_compute.js', 'office_compute_bg.wasm'].map(async name => {
  const snapshot = resolve(root, beforeDirectory, name)
  return { snapshot, sha256: createHash('sha256').update(await readFile(snapshot)).digest('hex') }
})) } : JSON.parse(await readFile(resolve(root, 'test-results/unified-validation-2026-12-03/allocator-before/manifest.json'), 'utf8'))
for (const file of manifest.files) {
  const digest = createHash('sha256').update(await readFile(resolve(root, file.snapshot))).digest('hex')
  if (digest !== file.sha256) throw new Error(`Frozen baseline changed: ${file.snapshot}`)
}
const server = await createServer({ configFile: resolve(root, 'tests/benchmarks/vite.config.ts'),
  server: { host: '127.0.0.1', port: 0, strictPort: true } })
await server.listen()
const address = server.httpServer.address()
if (!address || typeof address === 'string') throw new Error('Benchmark server did not bind')
const browser = await chromium.launch({ channel: 'chrome', headless: true })
try {
  const page = await browser.newPage({ viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1 })
  const session = await page.context().newCDPSession(page)
  const browserVersion = await session.send('Browser.getVersion')
  await page.goto(`http://127.0.0.1:${address.port}/tests/benchmarks/allocator-benchmark.html`)
  await page.waitForFunction(() => document.querySelector('#status')?.textContent === 'ready')
  const result = await page.evaluate(config => window.allocatorBenchmark.run(config), { beforePath, afterPath, sizes, iterations, operations })
  result.environment.hostCpu = cpus()[0]?.model ?? null
  result.environment.hostTotalMemoryBytes = totalmem()
  result.environment.browserVersion = browserVersion
  result.baselineManifest = manifest
  const afterWasm = filterOnly ? 'test-results/allocator-filter/after/office_compute_bg.wasm' : 'public/compute/office_compute_bg.wasm'
  result.afterArtifact = { sha256: createHash('sha256').update(await readFile(resolve(root, afterWasm))).digest('hex') }
  await mkdir(resolve(output, '..'), { recursive: true })
  await writeFile(output, `${JSON.stringify(result, null, 2)}\n`, 'utf8')
  process.stdout.write(`${JSON.stringify({ output, allParity: result.allParity, samples: result.samples.length, summary: result.summary }, null, 2)}\n`)
} finally { await browser.close(); await server.close() }
