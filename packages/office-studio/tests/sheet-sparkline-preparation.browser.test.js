import assert from 'node:assert/strict'
import { resolve } from 'node:path'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import { createServer } from 'vite'

// Real Canvas/Worker drafts. PNG encoding checks the screenshot contract, not visual parity.
let server, browser, context, page, url
const errors = []
beforeAll(async () => {
  server = await createServer({ optimizeDeps: { entries: ["packages/office-studio/tests/fixtures/sheet-sparkline-workbench.html"] }, cacheDir: 'test-results/vite-cache/sheet-sparkline-preparation', configFile: resolve(process.cwd(), 'vite.config.ts'),
    root: process.cwd(), server: { host: '127.0.0.1', port: 0, watch: null, hmr: false }, logLevel: 'error' })
  await server.listen(); const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('No Sparkline preparation fixture port')
  url = `http://127.0.0.1:${address.port}/packages/office-studio/tests/fixtures/sheet-sparkline-workbench.html`
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
beforeEach(async () => {
  errors.length = 0; context = await browser.newContext({ viewport: { width: 1440, height: 1100 } }); page = await context.newPage()
  page.on('pageerror', error => errors.push(error.message))
  await page.addInitScript(() => Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined }))
  await page.goto(url); await page.waitForFunction(() => Boolean(window.sparklineFixture))
}, 60_000)
afterEach(async () => {
  try { await page?.evaluate(() => window.sparklineFixture?.dispose()); assert.deepEqual(errors, []) } finally { await context?.close() }
})
afterAll(async () => { await browser?.close(); await server?.close() })

test('the production screenshot waits for prepared samples and does not create content history', async () => {
  const before = await page.evaluate(() => window.sparklineFixture.state())
  const result = await page.evaluate(async () => {
    const canvas = document.querySelector('[role=grid][aria-label=工作表画布]').__vueParentComponent.exposed
    const range = { startRow: 0, endRow: 0, startCol: 6, endCol: 6 }
    await canvas.prepareScreenshot(range)
    const source = canvas.getScreenshot(range)
    return { source, state: window.sparklineFixture.state() }
  })
  assert.match(result.source, /^data:image\/png;base64,/); assert.ok(result.source.length > 100)
  assert.deepEqual(result.state.model, before.model); assert.deepEqual(result.state.history, before.history)
  await expect(page.getByRole('grid', { name: '工作表画布', exact: true })).toHaveAttribute('aria-busy', 'false')
})

test('a model edit cancels the old large-source screenshot preparation and the new owner remains usable', async () => {
  await page.evaluate(async () => {
    const model = window.sparklineFixture.state().model
    model.sheets[0].cells['0:6'].sparkline.sourceRange = 'B1:E16384'
    await window.sparklineFixture.mount({ model })
  })
  const result = await page.evaluate(async () => {
    const canvas = document.querySelector('[role=grid][aria-label=工作表画布]').__vueParentComponent.exposed
    const range = { startRow: 0, endRow: 0, startCol: 6, endCol: 6 }
    const old = canvas.prepareScreenshot(range).then(() => 'accepted', error => error.code)
    await window.sparklineFixture.editCell('B1', 123)
    const status = await old
    await canvas.prepareScreenshot(range)
    return { status, source: canvas.getScreenshot(range), state: window.sparklineFixture.state() }
  })
  assert.ok(['COMPUTE_CANCELLED', 'COMPUTE_STALE_RESULT'].includes(result.status))
  assert.match(result.source, /^data:image\/png;base64,/)
  assert.equal(result.state.model.sheets[0].cells['0:1'].value, 123)
  assert.equal(result.state.history.undo, 1)
})
