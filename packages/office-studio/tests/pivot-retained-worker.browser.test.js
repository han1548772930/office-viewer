import assert from 'node:assert/strict'
import { resolve } from 'node:path'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium } from '@playwright/test'
import { createServer } from 'vite'

// Drafts for the actual production Worker and local Rust/WASM artifact. They
// never fall back to a JS Worker double. No run or performance claim is made.
let server, browser, context, page, url
const errors = []
beforeAll(async () => {
  server = await createServer({ optimizeDeps: { entries: ["packages/office-studio/tests/fixtures/pivot-retained-worker.html"] }, cacheDir: 'test-results/vite-cache/pivot-retained-worker', configFile: resolve(process.cwd(), 'tests/benchmarks/vite.config.ts'),
    server: { host: '127.0.0.1', port: 0, watch: null, hmr: false }, logLevel: 'error' })
  await server.listen(); const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('No native Pivot fixture port')
  url = `http://127.0.0.1:${address.port}/packages/office-studio/tests/fixtures/pivot-retained-worker.html`
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
beforeEach(async () => {
  errors.length = 0; context = await browser.newContext(); page = await context.newPage()
  page.on('pageerror', error => errors.push(error.message))
  page.setDefaultTimeout(10_000); page.setDefaultNavigationTimeout(120_000)
  await page.goto(url, { waitUntil: 'domcontentloaded' }); await page.waitForFunction(() => document.querySelector('#status')?.textContent === 'ready', undefined, { timeout: 120_000 })
}, 180_000)
afterEach(async () => {
  try { await page?.evaluate(() => window.pivotRetainedWorkerFixture?.dispose()); assert.deepEqual(errors, []) }
  finally { await context?.close() }
})
afterAll(async () => { await browser?.close(); await server?.close() })
const run = (method, ...args) => page.evaluate(({ method, args }) => window.pivotRetainedWorkerFixture[method](...args), { method, args })
function matrix(actual, expected) {
  assert.equal(actual.length, expected.length)
  for (let row = 0; row < expected.length; row++) {
    assert.equal(actual[row].length, expected[row].length)
    for (let column = 0; column < expected[row].length; column++) {
      const value = expected[row][column]
      if (typeof value === 'number') assert.ok(Math.abs(actual[row][column] - value) <= Math.max(1, Math.abs(value)) * 1e-9, `cell ${row}:${column}: ${actual[row][column]} !== ${value}`)
      else assert.equal(actual[row][column], value)
    }
  }
}
function native(result) {
  assert.match(result.engineVersion, /^\d+\.\d+\.\d+(?:[-+].*)?$/)
  assert.equal(result.context.kind, 'pivotReport'); assert.equal(result.context.baseRevision, 0)
  assert.equal(result.reportCount, 2); assert.equal(result.kernels, 2)
  assert.ok(result.queries > 0); assert.ok(result.visitedRows > 0)
  assert.equal(result.sourceUnchanged, true); assert.deepEqual(result.ownedWrites, [])
  assert.ok(result.metrics.boundary.inputCopies > 0); assert.ok(result.metrics.boundary.outputCopies > 0)
  assert.equal(result.metrics.boundary.rustBufferClones, 0)
  assert.ok(result.metrics.transport.inputTransfers > 0); assert.ok(result.metrics.transport.outputTransfers > 0)
  for (const submission of result.submissions) {
    assert.equal(submission.kind, 'pivotReport'); assert.equal(submission.sourceCells, submission.snapshotValues)
    assert.equal(submission.callerDetached, true); assert.ok(submission.inputBytes > 0)
  }
  matrix(result.values, result.expectedValues); matrix(result.owned.values, result.expectedOwned.values)
  assert.deepEqual(result.rowAxis, result.expectedRowAxis); assert.deepEqual(result.columnAxis, result.expectedColumnAxis)
  assert.deepEqual(result.drillDownMap, result.expectedDrillDownMap)
  assert.deepEqual(result.owned.rowAxis, result.expectedOwned.rowAxis); assert.deepEqual(result.owned.columnAxis, result.expectedOwned.columnAxis)
  assert.deepEqual(result.owned.drillDownMap, result.expectedOwned.drillDownMap)
}

test.each(['sum', 'count', 'countNums', 'average', 'min', 'max', 'product', 'stdDev', 'stdDevp', 'var', 'varp'])
('retained native %s computes ordinary/owned output, axes and drill ownership from the same source', async aggregation => {
  const result = await run('calculate', 'none', aggregation); native(result)
  assert.equal(result.submissions.length, 1)
})
test.each(['raw', 'format', 'date', 'cachedDate', 'error'])
('native %s dirty input invalidates both owners and retains source authorship', async change => {
  const result = await run('calculate', change); native(result)
  assert.deepEqual(result.requested, ['show-table', 'native-owned-report'])
  assert.equal(result.submissions.length, 2)
  assert.notDeepEqual(result.typedBefore, result.typedAfter)
  if (change !== 'raw') assert.equal(result.rawBefore, result.rawAfter)
})
test.each(['cancel', 'revision', 'close'])
('native %s discards the complete candidate and the real Worker remains usable', async action => {
  const result = await run('lifecycle', action)
  assert.equal(result.triggered, true); assert.equal(result.unchanged, true)
  assert.equal(result.rejected.code, action === 'cancel' ? 'COMPUTE_CANCELLED' : 'COMPUTE_STALE_RESULT')
  assert.match(result.recoveryEngineVersion, /^\d+\.\d+\.\d+(?:[-+].*)?$/)
  assert.equal(result.recoveryKernels, 2)
})
