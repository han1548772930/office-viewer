// Deferred actual Docs Canvas / shared instance / Ant input contracts. No browser execution.
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

const fixturePath = '/__document-watermark-test__'
let server, browser, page, url, errors
beforeAll(async () => {
  const fixture = await readFile(new URL('./fixtures/document-watermark.html', import.meta.url), 'utf8')
  server = await createServer({ configFile: false, optimizeDeps: { entries: ['packages/office-studio/tests/fixtures/document-watermark.html'], include: ['vue', 'pinia', 'antdv-next'] }, cacheDir: 'node_modules/.vite-docs/' + fixturePath.slice(1), root: process.cwd(), plugins: [vue(), { name: 'document-watermark-fixture', configureServer(vite) {
    vite.middlewares.use(fixturePath, async (_request, response, next) => {
      try { response.setHeader('Content-Type', 'text/html; charset=utf-8'); response.end(await vite.transformIndexHtml(fixturePath, fixture)) } catch (error) { next(error) }
    })
  } }], server: { host: '127.0.0.1', port: 0, hmr: false, watch: null }, logLevel: 'error' })
  await server.listen(); const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('No fixture server port')
  url = 'http://127.0.0.1:' + address.port + fixturePath; browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => {
  errors = []; page = await browser.newPage({ viewport: { width: 1440, height: 960 }, deviceScaleFactor: 1.25 })
  page.on('pageerror', error => errors.push(error.message)); await page.goto(url, { waitUntil: 'commit', timeout: 90_000 })
  await page.waitForFunction(() => !!window.documentWatermarkFixture, undefined, { timeout: 90_000 })
  await expect(page.locator('.document-surface canvas').first()).toHaveAttribute('data-render-backend', /canvas2d|webgpu/)
  // The Canvas backend can exist while the real document pagination is pending.
  // Start drawing/input assertions only after that layout has been published.
  await page.waitForFunction(() => window.documentWatermarkFixture.ready(), undefined, { timeout: 90_000 })
}, 120_000)

afterEach(async () => { await page?.close(); assert.deepEqual(errors, []) })
const presentation = () => page.evaluate(() => window.documentWatermarkFixture.presentation())
const history = () => page.evaluate(() => window.documentWatermarkFixture.history())
const snapshot = () => page.evaluate(() => window.documentWatermarkFixture.snapshot())
async function textWatermark(content) {
  await page.evaluate(content => window.documentWatermarkFixture.textWatermark(content), content)
  await expect.poll(async () => { const state = await presentation(); return state.available && state.model.config.text?.content }).toBe(content)
}

test.each(['classic', 'grid'])('global Docs %s watermark uses the actual render cache, preserves content history and permits real text input', async variant => {
  await page.evaluate(value => window.documentWatermarkFixture.appearance(value === 'grid', value), variant)
  const before = await snapshot(), initialHistory = await history(); await textWatermark('机密中文😀')
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), initialHistory)
  await expect.poll(() => page.evaluate(() => { const counters = window.documentWatermarkFixture.counters(); return counters.canvasDraws + counters.gpuUploads })).toBeGreaterThan(0)
  const point = await page.evaluate(() => window.documentWatermarkFixture.point()), text = await page.evaluate(() => window.documentWatermarkFixture.text())
  await page.mouse.click(point.x, point.y); await expect(page.getByLabel('文档文字输入', { exact: true })).toBeFocused(); await page.keyboard.insertText('编辑😀')
  const edited = text.slice(0, point.offset) + '编辑😀' + text.slice(point.offset)
  await expect.poll(() => page.evaluate(() => window.documentWatermarkFixture.text())).toBe(edited)
  assert.equal((await history()).undo, initialHistory.undo + 1)
  await page.evaluate(() => window.documentWatermarkFixture.undo()); await expect.poll(() => page.evaluate(() => window.documentWatermarkFixture.text())).toBe(text)
  await page.evaluate(() => window.documentWatermarkFixture.redo()); await page.evaluate(() => window.documentWatermarkFixture.reopen())
  await expect.poll(() => page.evaluate(() => window.documentWatermarkFixture.text())).toBe(edited)
  await expect.poll(async () => (await presentation()).model?.config.text?.content).toBe('机密中文😀')
})

test('explicit hide suppresses the fallback and delegate restores it without changing document content', async () => {
  const before = await snapshot(), initialHistory = await history()
  await page.evaluate(() => window.documentWatermarkFixture.fallback('文档呈现参数'))
  await expect.poll(async () => (await presentation()).model?.config.text?.content).toBe('文档呈现参数')
  await textWatermark('实例覆盖'); await page.evaluate(() => window.documentWatermarkFixture.hide())
  await expect.poll(async () => (await presentation()).available).toBe(false)
  await page.evaluate(() => window.documentWatermarkFixture.delegate())
  await expect.poll(async () => (await presentation()).model?.config.text?.content).toBe('文档呈现参数')
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), initialHistory)
})

test('a stale image preparation cannot replace a newer text watermark or poison the next document owner', async () => {
  let pending
  await page.route('**/delayed-document-watermark.png', route => { pending = route })
  await page.evaluate(() => window.documentWatermarkFixture.imageWatermark(location.origin + '/delayed-document-watermark.png'))
  await expect.poll(() => !!pending).toBe(true)
  await page.evaluate(() => window.documentWatermarkFixture.switch('second')); await textWatermark('新的实例文字')
  const before = await presentation()
  try { await pending.fulfill({ status: 200, contentType: 'image/png', body: Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/J5sAAAAASUVORK5CYII=', 'base64') }) }
  catch (error) { if (pending.request().failure()?.errorText !== 'net::ERR_ABORTED') throw error }
  await page.evaluate(() => window.document.fonts.ready)
  await expect.poll(async () => (await presentation()).model?.config.text?.content).toBe('新的实例文字')
  assert.equal((await presentation()).fingerprint, before.fingerprint); await expect(page.getByLabel('水印显示错误')).toHaveCount(0)
})

test('viewport phase survives scrolling and zoom while KeepAlive releases and restores its cache', async () => {
  await textWatermark('视口固定'); const first = await presentation(), initial = await page.evaluate(() => window.documentWatermarkFixture.counters())
  await page.evaluate(() => { window.documentWatermarkFixture.scroll(180); window.documentWatermarkFixture.zoom(1.5) })
  await expect.poll(async () => (await presentation()).fingerprint).toBe(first.fingerprint)
  await page.evaluate(() => window.documentWatermarkFixture.show(false)); await expect(page.locator('.fixture-away')).toBeVisible()
  assert.ok((await page.evaluate(() => window.documentWatermarkFixture.counters())).clears > initial.clears)
  await page.evaluate(() => window.documentWatermarkFixture.show(true))
  await expect.poll(async () => (await presentation()).available).toBe(true)
  await page.setViewportSize({ width: 1180, height: 820 })
  await expect.poll(async () => (await presentation()).width).not.toBe(first.width)
  await page.evaluate(() => window.documentWatermarkFixture.switch('second'))
  await expect.poll(async () => (await presentation()).available).toBe(true)
  assert.equal((await presentation()).model.config.text.content, '视口固定'); assert.equal((await history()).undo, 0)
})

test('runtime user fields update the raster without entering the document snapshot', async () => {
  const before = await snapshot(); await page.evaluate(() => window.documentWatermarkFixture.userWatermark())
  await expect.poll(async () => (await presentation()).available).toBe(true); const first = await presentation()
  await page.evaluate(() => window.documentWatermarkFixture.user({ name: '新用户', email: 'changed@example.test' }))
  await expect.poll(async () => (await presentation()).fingerprint).not.toBe(first.fingerprint)
  assert.equal((await presentation()).user.email, 'changed@example.test'); assert.deepEqual(await snapshot(), before)
  assert.equal(JSON.stringify(await snapshot()).includes('changed@example.test'), false)
})

test('a decode failure uses Ant feedback and a later valid raster recovers without content history', async () => {
  const before = await snapshot(), initial = await history()
  await page.route('**/failed-document-watermark.png', route => route.fulfill({ status: 404, body: 'missing' }))
  await page.evaluate(() => window.documentWatermarkFixture.imageWatermark(location.origin + '/failed-document-watermark.png'))
  await expect(page.getByLabel('水印显示错误')).toBeVisible()
  await page.getByLabel('水印显示错误').getByRole('button').click(); await expect(page.getByLabel('文档文字输入', { exact: true })).toBeFocused()
  await textWatermark('已恢复')
  await expect(page.getByLabel('水印显示错误')).toHaveCount(0); assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), initial)
})

test('Canvas2D consumes the production Docs raster as a viewport overlay', async () => {
  await textWatermark('Canvas2D'); const before = await page.evaluate(() => window.documentWatermarkFixture.counters())
  const result = await page.evaluate(() => window.documentWatermarkFixture.trial('canvas2d'))
  assert.equal(result.backend, 'canvas2d'); assert.deepEqual(result.origin, { x: 0, y: 0 })
  assert.ok((await page.evaluate(() => window.documentWatermarkFixture.counters())).canvasDraws > before.canvasDraws)
})

test('WebGPU consumes the same production Docs raster when a real adapter is available', async context => {
  await textWatermark('WebGPU'); const before = await page.evaluate(() => window.documentWatermarkFixture.counters())
  const result = await page.evaluate(() => window.documentWatermarkFixture.trial('webgpu'))
  if (result.backend !== 'webgpu') context.skip()
  assert.equal(result.backend, 'webgpu'); assert.deepEqual(result.origin, { x: 0, y: 0 })
  assert.ok((await page.evaluate(() => window.documentWatermarkFixture.counters())).gpuUploads > before.gpuUploads)
})
