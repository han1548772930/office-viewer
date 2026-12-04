import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { afterAll, beforeAll, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

const fixture = readFileSync(new URL('./fixtures/sheet-native-editable-range.html', import.meta.url), 'utf8')
const route = '/__sheet-native-editable-range__'
let server, browser, url
beforeAll(async () => {
  server = await createServer({ configFile: false, root: process.cwd(), cacheDir: 'test-results/vite-cache/native-editable-range',
    plugins: [vue(), { name: 'native-editable-range-fixture', configureServer(vite) {
      vite.middlewares.use(route, async (_request, response, next) => {
        try { response.setHeader('Content-Type', 'text/html; charset=UTF-8'); response.end(await vite.transformIndexHtml(route, fixture)) }
        catch (error) { next(error) }
      })
    } }], server: { host: '127.0.0.1', port: 0, watch: null, hmr: false }, logLevel: 'error' })
  await server.listen(); url = `http://127.0.0.1:${server.httpServer.address().port}${route}`
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
afterAll(async () => { await browser?.close(); await server?.close() })

test('structure menu is disabled; a correct range password resumes canvas editing without disabling worksheet protection', async () => {
  const page = await browser.newPage({ viewport: { width: 1600, height: 900 } })
  const errors = []; page.on('pageerror', error => errors.push(error.message))
  try {
    await page.addInitScript(() => Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined }))
    await page.goto(url)
    const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
    const editor = page.getByRole('textbox', { name: '单元格编辑', exact: true })
    const dialog = page.getByRole('dialog', { name: '解锁可编辑区域', exact: true })
    const name = page.getByRole('textbox', { name: '名称框', exact: true })
    await expect(page.getByRole('button', { name: '添加工作表', exact: true })).toBeDisabled()
    await grid.press('F2'); await expect(dialog).toBeVisible()
    const secret = dialog.locator('input[type="password"]')
    await secret.fill('wrong'); await dialog.getByRole('button', { name: '解锁', exact: true }).click()
    await expect(dialog.getByRole('alert')).toContainText('密码不正确')
    await secret.fill('password'); await dialog.getByRole('button', { name: '解锁', exact: true }).click()
    await expect(dialog).toBeHidden(); await expect(editor).toBeFocused()
    await editor.fill('Quarterly budget'); await editor.press('Enter')
    await expect.poll(() => page.evaluate(() => window.nativeEditableFixture.value())).toBe('Quarterly budget')
    await name.fill('B1'); await name.press('Enter'); await grid.press('F2')
    await expect(editor).toHaveCount(0); await expect(dialog).toHaveCount(0)
    assert.deepEqual(errors, [])
  } finally { await page.close() }
}, 60_000)
