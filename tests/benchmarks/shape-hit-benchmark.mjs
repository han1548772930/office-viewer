// Deferred benchmark: the actual Sheets shape composable, identical geometry
// and pointer sequence on both revisions. No runtime or performance claim yet.
import assert from 'node:assert/strict'
import { chromium } from '@playwright/test'
import { createServer } from 'vite'
import { cpus, totalmem } from 'node:os'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const root = fileURLToPath(new URL('../..', import.meta.url)), args = process.argv.slice(2)
const label = args.find(value => value.startsWith('--label='))?.slice(8) ?? 'current'
assert.match(label, /^[a-zA-Z0-9_-]+$/)
const baseline = args.find(value => value.startsWith('--baseline='))?.slice(11)
const dataset = { pathVertices: 2048, frames: 120, hitsPerFrame: 100, width: 200, height: 200 }
const server = await createServer({ configFile: resolve(root, 'tests/benchmarks/vite.config.ts'), server: { host: '127.0.0.1', port: 0 } })
let browser
try {
  await server.listen()
  browser = await chromium.launch({ channel: 'msedge', headless: true, args: ['--enable-precise-memory-info'] })
  const page = await browser.newPage(), target = `http://127.0.0.1:${server.httpServer.address().port}/shape-hit-benchmark`
  await page.route(target, route => route.fulfill({ contentType: 'text/html', body: '<div id="host"></div>' }))
  await page.goto(target)
  const sample = await page.evaluate(async dataset => {
    const { runShapeHitBenchmark } = await import('/tests/benchmarks/shape-hit-scenario.mjs')
    return runShapeHitBenchmark(dataset)
  }, dataset)
  assert.equal(sample.hits, dataset.frames * dataset.hitsPerFrame / 2)
  const report = { label, dataset, sample, browser: browser.version(), device: { cpu: cpus()[0]?.model, cores: cpus().length, memory: totalmem() } }
  if (baseline) {
    const before = JSON.parse(await readFile(resolve(root, baseline), 'utf8'))
    assert.deepEqual(before.dataset, dataset); assert.deepEqual(before.device, report.device); assert.equal(before.browser, report.browser)
    assert.equal(before.sample.hits, sample.hits)
    report.totalHitRatio = sample.hitMs.reduce((a, b) => a + b, 0) / before.sample.hitMs.reduce((a, b) => a + b, 0)
  }
  await mkdir(resolve(root, 'test-results/shape-hit-benchmark'), { recursive: true })
  await writeFile(resolve(root, 'test-results/shape-hit-benchmark', `${label}.json`), JSON.stringify(report, null, 2))
} finally { await browser?.close(); await server.close() }
