import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { beforeAll, afterAll, beforeEach, afterEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

// Deferred real Ant/Canvas/editor drafts. Synthetic composition is not Windows IME acceptance; unavailable GPU must skip its own scenario.
const fixturePath = '/__sheet-watermark-test__'
let server, browser, page, url, errors
beforeAll(async () => {
  const fixture = await readFile(new URL('./fixtures/sheet-watermark.html', import.meta.url), 'utf8')
  server = await createServer({ configFile: false, root: process.cwd(), cacheDir: 'node_modules/.vite-drawing/sheet-watermark-workbench', plugins: [vue(), { name: 'sheet-watermark-fixture', configureServer(vite) {
    vite.middlewares.use(fixturePath, async (_request, response, next) => {
      try { response.setHeader('Content-Type', 'text/html; charset=utf-8'); response.end(await vite.transformIndexHtml(fixturePath, fixture)) } catch (error) { next(error) }
    })
  } }], server: { host: '127.0.0.1', port: 0, watch: null, hmr: false }, logLevel: 'error' })
  await server.listen(); const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('No fixture server port')
  url = 'http://127.0.0.1:' + address.port + fixturePath; browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => {
  errors = []; page = await browser.newPage({ viewport: { width: 1440, height: 960 }, deviceScaleFactor: 1.25 })
  page.on('pageerror', error => errors.push(error.message)); await page.goto(url)
  await page.waitForFunction(() => !!window.sheetWatermarkFixture)
  await expect(page.locator('.spreadsheet-canvas canvas').first()).toHaveAttribute('data-render-backend', /canvas2d|webgpu/)
})
afterEach(async () => { await page?.close(); assert.deepEqual(errors, []) })
const dialog = () => page.getByRole('dialog', { name: '工作簿水印', exact: true })
const author = () => page.evaluate(() => window.sheetWatermarkFixture.author())
const history = () => page.evaluate(() => window.sheetWatermarkFixture.history())
async function open() { await page.evaluate(() => window.sheetWatermarkFixture.open()); await expect(dialog()).toBeVisible() }
async function type(value) { await dialog().getByRole('combobox', { name: '水印类型', exact: true }).click(); await page.locator('.ant-select-dropdown:visible .ant-select-item-option').filter({ hasText: value }).click() }

test('the actual Ant text editor commits once, supports undo/redo and reopens the author configuration', async () => {
  const cells = await page.evaluate(() => window.sheetWatermarkFixture.cells()); await open()
  await dialog().getByRole('textbox', { name: '水印文字', exact: true }).fill('编辑后的中文😀')
  await dialog().getByRole('spinbutton', { name: '水印旋转角度', exact: true }).fill('-30')
  await dialog().getByRole('button', { name: /^应\s*用$/u, exact: true }).click(); await expect(dialog()).toBeHidden()
  assert.equal((await author()).config.text.content, '编辑后的中文😀'); assert.equal((await author()).config.text.rotate, -30)
  assert.equal((await history()).undo, 1); assert.deepEqual(await page.evaluate(() => window.sheetWatermarkFixture.cells()), cells)
  await page.evaluate(() => window.sheetWatermarkFixture.undo()); assert.equal((await author()).config.text.content, 'Initial author')
  await page.evaluate(() => window.sheetWatermarkFixture.redo()); await page.evaluate(() => window.sheetWatermarkFixture.reopen()); await open()
  await expect(dialog().getByRole('textbox', { name: '水印文字', exact: true })).toHaveValue('编辑后的中文😀')
})

test('real Ant Upload prepares PNG bytes and ratio without changing cells or adding intermediate history', async () => {
  await open(); await type('图片水印'); const png = await page.evaluate(() => window.sheetWatermarkFixture.png)
  await dialog().getByRole('checkbox', { name: '锁定纵横比', exact: true }).uncheck()
  await dialog().getByRole('spinbutton', { name: '水印图片高度', exact: true }).fill('77')
  await dialog().locator('input[type=file]').setInputFiles({ name: 'actual-watermark.png', mimeType: 'image/png', buffer: Buffer.from(png.split(',')[1], 'base64') })
  await expect(dialog().getByRole('textbox', { name: '水印图片地址', exact: true })).toHaveValue('actual-watermark.png')
  assert.equal((await history()).undo, 0)
  await dialog().getByRole('button', { name: /^应\s*用$/u, exact: true }).click(); await expect(dialog()).toBeHidden()
  const result = await author(); assert.equal(result.type, 'image'); assert.equal(result.config.image.resource.source, png)
  assert.equal(result.config.image.resource.width, 1); assert.equal(result.config.image.originRatio, 1); assert.equal((await history()).undo, 1)
  assert.equal(result.config.image.maintainAspectRatio, false); assert.equal(result.config.image.height, 77)
})

test('optional user context supplies only the selected fields to both author preview and runtime raster', async () => {
  await open(); await type('当前用户信息'); await dialog().getByRole('checkbox', { name: '邮箱', exact: true }).check()
  await dialog().getByRole('button', { name: /^应\s*用$/u, exact: true }).click(); await expect(dialog()).toBeHidden()
  assert.equal(await page.evaluate(() => window.sheetWatermarkFixture.renderedUser()), '测试者 author@example.test ')
  assert.equal((await author()).config.userInfo.name, true); assert.equal((await author()).config.userInfo.email, true)
  assert.equal(JSON.stringify(await author()).includes('author@example.test'), false)
})

test('live tokens, no-change apply and cancel preserve author/history and restore canvas focus', async () => {
  const before = await author(); await open()
  const light = await dialog().locator('.ant-modal-container').evaluate(element => getComputedStyle(element).backgroundColor)
  await page.evaluate(() => window.sheetWatermarkFixture.appearance(true, 'grid'))
  await page.waitForFunction(previous => getComputedStyle(document.querySelector('.ant-modal-container')).backgroundColor !== previous, light)
  await dialog().getByRole('button', { name: /^应\s*用$/u, exact: true }).click(); await expect(dialog()).toBeHidden()
  await expect(page.locator('.spreadsheet-canvas')).toBeFocused(); assert.deepEqual(await author(), before); assert.equal((await history()).undo, 0)
  await open(); await dialog().getByRole('textbox', { name: '水印文字', exact: true }).fill('Unpublished')
  await dialog().getByRole('button', { name: /^取\s*消$/u, exact: true }).click(); await expect(dialog()).toBeHidden()
  await expect(page.locator('.spreadsheet-canvas')).toBeFocused(); assert.deepEqual(await author(), before)
})

test('synthetic composition blocks modal apply/Escape and a later close retains the original cell content', async () => {
  const before = await author(), cells = await page.evaluate(() => window.sheetWatermarkFixture.cells()); await open()
  const input = dialog().getByRole('textbox', { name: '水印文字', exact: true })
  await input.dispatchEvent('compositionstart', { data: '拼' }); await input.fill('尚在组合输入')
  await expect(dialog().getByRole('button', { name: /^应\s*用$/u, exact: true })).toBeDisabled(); await page.keyboard.press('Escape'); await expect(dialog()).toBeVisible()
  await input.dispatchEvent('compositionend', { data: '拼' }); await dialog().getByRole('button', { name: /^取\s*消$/u, exact: true }).click()
  assert.deepEqual(await author(), before); assert.deepEqual(await page.evaluate(() => window.sheetWatermarkFixture.cells()), cells)
})

test('an explicit hidden instance keeps author data and the dialog reset delegates to the workbook again', async () => {
  const before = await author(); await page.evaluate(() => window.sheetWatermarkFixture.override(null)); assert.equal(await page.evaluate(() => window.sheetWatermarkFixture.effective()), null)
  await open(); await expect(dialog().getByText('当前画布由全局水印设置控制。使用工作簿水印后可查看此处的修改。')).toBeVisible()
  await dialog().getByRole('button', { name: '使用工作簿水印', exact: true }).click()
  assert.deepEqual(await page.evaluate(() => window.sheetWatermarkFixture.effective()), before); assert.equal((await history()).undo, 0)
  await dialog().getByRole('button', { name: /^取\s*消$/u, exact: true }).click(); assert.deepEqual(await author(), before)
})

test('sheet navigation discards an old modal draft without applying it to either sheet', async () => {
  const before = await author(); await open(); await dialog().getByRole('textbox', { name: '水印文字', exact: true }).fill('Old host draft')
  await page.evaluate(() => window.sheetWatermarkFixture.switchSheet()); await expect(dialog()).toBeHidden()
  assert.deepEqual(await author(), before); assert.equal((await history()).undo, 0)
})

test('Canvas2D consumes the real transparent viewport image with the fixed logical phase at noninteger DPR', async () => {
  const result = await page.evaluate(() => window.sheetWatermarkFixture.trial('canvas2d'))
  assert.equal(result.backend, 'canvas2d'); assert.equal(result.width, 375); assert.equal(result.height, 200)
  assert.deepEqual(result.phase, { x: 20.5, y: 40.25 }); assert.ok(result.period.width > 200); assert.ok(result.period.height > 100)
})

test('WebGPU consumes the identical watermark scene when a real adapter is available', async context => {
  const result = await page.evaluate(() => window.sheetWatermarkFixture.trial('webgpu'))
  if (result.backend !== 'webgpu') context.skip()
  assert.equal(result.backend, 'webgpu'); assert.equal(result.width, 375); assert.equal(result.height, 200)
  assert.deepEqual(result.phase, { x: 20.5, y: 40.25 })
})
