import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { chromium } from '@playwright/test'

// Deferred browser contracts: actual capture/bubble order, focus and disposal.
let server, browser, page
beforeAll(async () => {
  server = await createServer({ configFile: false, root: process.cwd(), appType: 'custom', logLevel: 'error',
    server: { host: '127.0.0.1', port: 0, hmr: false, watch: null }, plugins: [{ name: 'shortcut-fixture',
      configureServer(vite) { vite.middlewares.use('/__shortcuts__', (_req, res) => {
        res.setHeader('Content-Type', 'text/html')
        res.end('<!doctype html><div id="a" class="excel-workbench" tabindex="0"></div><div id="b" class="document-workbench" tabindex="0"></div>')
      }) } }] })
  await server.listen(); browser = await chromium.launch({ channel: 'msedge', headless: true }); page = await browser.newPage()
  await page.goto(`http://127.0.0.1:${server.httpServer.address().port}/__shortcuts__`)
  await page.evaluate(async () => {
    const { FShortcut } = await import('/packages/office-studio/src/platform/ribbon/workbench-shortcuts.ts')
    const calls = [], errors = [], state = { current: true }
    const api = { editor: { state: { activeKind: 'workbook' } }, activeWorkbookId: 'book',
      async executeCommand(id, params) { if (params?.denied) throw new Error('permission'); calls.push(id) } }
    const first = new FShortcut(api, error => errors.push(error.message)), second = new FShortcut(api, error => errors.push(error.message))
    first.bind(document.querySelector('#a'), () => state.current); second.bind(document.querySelector('#b'), () => state.current)
    first.registerShortcut({ id: 'first', binding: 'Ctrl+Shift+K', commandId: 'first' })
    second.registerShortcut({ id: 'second', binding: 'Ctrl+Shift+K', commandId: 'second' })
    window.fixture = { first, second, calls, errors, state, api }
  })
}, 60_000)
afterAll(async () => { await page?.close(); await browser?.close(); await server?.close() })

test('focused owner dispatches once; overlapping disables restore only after both owners release', async () => {
  await page.locator('#a').focus(); await page.keyboard.press('Control+Shift+K')
  assert.deepEqual(await page.evaluate(() => fixture.calls.splice(0)), ['first'])
  await page.evaluate(() => { fixture.one = fixture.first.disableShortcut(); fixture.two = fixture.first.disableShortcut() })
  await page.keyboard.press('Control+Shift+K')
  await page.evaluate(() => fixture.one.dispose()); await page.keyboard.press('Control+Shift+K')
  assert.deepEqual(await page.evaluate(() => fixture.calls.splice(0)), [])
  await page.evaluate(() => fixture.two.dispose()); await page.keyboard.press('Control+Shift+K')
  assert.deepEqual(await page.evaluate(() => fixture.calls.splice(0)), ['first'])
  await page.locator('#b').focus()
  assert.equal(await page.evaluate(() => fixture.first.triggerShortcut('Ctrl+Shift+K')), false)
  assert.equal(await page.evaluate(() => fixture.second.triggerShortcut('Ctrl+Shift+K')), true)
  assert.deepEqual(await page.evaluate(() => fixture.calls.splice(0)), ['second'])
})

test('composition, inactive sessions, callback reentry and command permissions remain effective', async () => {
  await page.locator('#a').focus()
  assert.equal(await page.evaluate(() => fixture.first.dispatchShortcutEvent(new KeyboardEvent('keydown', { key: 'K', ctrlKey: true, shiftKey: true, isComposing: true }))), false)
  await page.evaluate(() => { fixture.state.current = false }); await page.keyboard.press('Control+Shift+K')
  assert.deepEqual(await page.evaluate(() => fixture.calls.splice(0)), [])
  await page.evaluate(() => { fixture.state.current = true; fixture.reentrant = fixture.first.registerShortcut({ id: 'switch', binding: 'Ctrl+Shift+K', commandId: 'wrong',
    when: () => { fixture.api.activeWorkbookId = 'changed'; return true } }) })
  await page.keyboard.press('Control+Shift+K')
  assert.deepEqual(await page.evaluate(() => fixture.calls.splice(0)), [])
  await page.evaluate(() => { fixture.reentrant.dispose(); fixture.first.registerShortcut({ id: 'denied', binding: 'Ctrl+Shift+D', commandId: 'denied', params: { denied: true } }) })
  await page.keyboard.press('Control+Shift+D')
  assert.deepEqual(await page.evaluate(() => fixture.errors.splice(0)), ['permission'])
})

test('disposing a shortcut owner removes capture listeners and leaves other instances usable', async () => {
  await page.locator('#a').focus(); await page.evaluate(() => fixture.first.dispose())
  await page.keyboard.press('Control+Shift+K')
  assert.deepEqual(await page.evaluate(() => fixture.calls.splice(0)), [])
  await page.locator('#b').focus(); await page.keyboard.press('Control+Shift+K')
  assert.deepEqual(await page.evaluate(() => fixture.calls.splice(0)), ['second'])
})
