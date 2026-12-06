import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

const fixturePath = '/__sheet-native-clipboard-test__'
const fixture = readFileSync(new URL('./fixtures/sheet-clipboard.html', import.meta.url), 'utf8')
let server, browser, context, page, baseURL, errors
beforeAll(async () => {
  server = await createServer({ cacheDir: 'test-results/vite-cache/sheet-native-clipboard', configFile: false,
    root: process.cwd(), plugins: [vue(), { name: 'sheet-native-clipboard-fixture', configureServer(vite) {
      vite.middlewares.use(fixturePath, async (_req, res, next) => {
        try { res.setHeader('Content-Type', 'text/html; charset=utf-8'); res.end(await vite.transformIndexHtml(fixturePath, fixture)) }
        catch (error) { next(error) }
      })
    } }], server: { host: '127.0.0.1', port: 0, watch: null, hmr: false }, logLevel: 'error' })
  await server.listen()
  const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('Vite did not allocate an HTTP port')
  baseURL = 'http://127.0.0.1:' + address.port + fixturePath
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => {
  errors = []
  context = await browser.newContext({ viewport: { width: 1440, height: 900 } })
  await context.grantPermissions(['clipboard-read', 'clipboard-write'], { origin: new URL(baseURL).origin })
  page = await openPage('clipboard-native-source')
  assert.equal(await page.evaluate(() => Object.hasOwn(navigator, 'clipboard')), false)
  await page.evaluate(() => navigator.clipboard.writeText(''))
}, 60_000)
afterEach(async () => { try { assert.deepEqual(errors, []) } finally { await context?.close() } })

async function openPage(unit) {
  const opened = await context.newPage()
  opened.setDefaultTimeout(10_000); opened.setDefaultNavigationTimeout(30_000)
  opened.on('pageerror', error => errors.push(error.message))
  await opened.addInitScript(() => Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined }))
  await opened.goto(baseURL + '?native-clipboard=1&unit=' + encodeURIComponent(unit))
  await expect(grid(opened)).toBeVisible()
  return opened
}
const grid = target => target.getByRole('grid', { name: '工作表画布', exact: true })
const snapshot = target => target.evaluate(() => window.sheetClipboardFixture.snapshot())
const history = target => target.evaluate(() => window.sheetClipboardFixture.history())
const cell = async (target, row, col) => (await snapshot(target)).sheets[0].cells[row + ':' + col]
async function select(target, address) {
  const input = target.getByRole('textbox', { name: '名称框', exact: true })
  await input.fill(address); await input.press('Enter'); await expect(grid(target)).toBeFocused()
}
const ribbonButton = (target, id, label) => target.locator('[data-ribbon-item="' + id + '"]')
  .getByRole('button', { name: label, exact: true }).first()
async function assertClipboard(target) {
  await expect.poll(() => target.evaluate(() => navigator.clipboard.readText())).toBe('rich\t5')
  const html = await target.evaluate(async () => {
    for (const item of await navigator.clipboard.read()) {
      if (item.types.includes('text/html')) return (await item.getType('text/html')).text()
    }
    return ''
  })
  assert.match(html, /data-office-clipboard-id/)
  assert.match(html, /data-office-clipboard-model/)
  assert.match(html, /rich/)
}
async function assertPasted(target, original) {
  await expect.poll(async () => (await cell(target, 4, 4))?.value).toBe('rich')
  const pasted = await cell(target, 4, 4)
  assert.deepEqual(pasted.richText, original.sheets[0].cells['0:0'].richText)
  assert.equal(pasted.hyperlink, original.sheets[0].cells['0:0'].hyperlink)
  assert.equal(pasted.style.fill, original.sheets[0].cells['0:0'].style.fill)
  assert.deepEqual(pasted.metadata?.vendor, original.sheets[0].cells['0:0'].metadata.vendor)
  assert.equal((await cell(target, 4, 5)).formula, '=E6+$A$2')
  assert.equal((await history(target)).undo, 1)
}
async function assertHistoryAndReopen(target, original) {
  await grid(target).press('Control+z')
  assert.equal(await cell(target, 4, 4), undefined)
  assert.deepEqual((await snapshot(target)).sheets[0].cells['0:0'], original.sheets[0].cells['0:0'])
  await grid(target).press('Control+y')
  await assertPasted(target, original)
  await target.evaluate(() => window.sheetClipboardFixture.reopenSaved())
  await assertPastedContentAfterReopen(target, original)
}
async function assertPastedContentAfterReopen(target, original) {
  await expect.poll(async () => (await cell(target, 4, 4))?.value).toBe('rich')
  const reopened = await cell(target, 4, 4)
  assert.deepEqual(reopened.richText, original.sheets[0].cells['0:0'].richText)
  assert.equal(reopened.hyperlink, original.sheets[0].cells['0:0'].hyperlink)
  assert.equal((await cell(target, 4, 5)).formula, '=E6+$A$2')
}

test('native browser Ctrl+C/V retains both clipboard flavours, author content, one history and internal reopen', async () => {
  const original = await snapshot(page)
  await select(page, 'A1:B1'); await grid(page).press('Control+c'); await assertClipboard(page)
  assert.equal((await history(page)).undo, 0)
  await select(page, 'E5'); await grid(page).press('Control+v')
  await assertPasted(page, original)
  const events = await page.evaluate(() => window.sheetClipboardFixture.nativeEvents())
  assert.ok(events.some(event => event.kind === 'paste' && event.prevented))
  await assertHistoryAndReopen(page, original)
})

test('context-menu copy and asynchronous Ribbon paste read the native browser clipboard and keep one reversible edit', async () => {
  const original = await snapshot(page)
  await select(page, 'A1:B1')
  await grid(page).click({ button: 'right', position: { x: 80, y: 40 } })
  await page.locator('.sheet-context-menu').getByRole('button', { name: '复制', exact: true }).click()
  await assertClipboard(page)
  await select(page, 'E5'); await ribbonButton(page, 'sheet.command.paste', '粘贴').click()
  await assertPasted(page, original)
  await assertHistoryAndReopen(page, original)
})

test('an independent page and workbook import native clipboard HTML without sharing the source clipboard store', async () => {
  const original = await snapshot(page)
  await select(page, 'A1:B1'); await grid(page).press('Control+c'); await assertClipboard(page)
  const target = await openPage('clipboard-native-target')
  await select(target, 'E5'); await grid(target).press('Control+v')
  await assertPasted(target, original)
  assert.equal((await snapshot(page)).id, 'clipboard-native-source')
  assert.equal((await snapshot(target)).id, 'clipboard-native-target')
  assert.deepEqual((await snapshot(page)).sheets[0].cells, original.sheets[0].cells)
  assert.equal((await history(page)).undo, 0)
  await assertHistoryAndReopen(target, original)
})

test('a portable chart selection pastes after the source closes and reopens with editable XLSX backing data', async () => {
  await page.evaluate(() => window.sheetClipboardFixture.addForeignChartData())
  await select(page, 'A1:H14'); await grid(page).press('Control+c')
  await expect.poll(() => page.evaluate(async () => {
    const entry = (await navigator.clipboard.read()).find(item => item.types.includes('text/html'))
    return entry ? (await entry.getType('text/html')).text() : ''
  })).toContain('native-range-chart')
  const target = await openPage('clipboard-native-chart-target')
  await page.close()
  await select(target, 'E5'); await grid(target).press('Control+v')
  await expect.poll(async () => (await snapshot(target)).charts?.length).toBe(1)
  const pasted = await snapshot(target), backing = pasted.sheets.find(sheet => sheet.id === pasted.charts[0].source.sheetId)
  assert.equal(backing.visible, false)
  assert.equal(backing.cells['2:1'].value, 27)
  assert.equal(backing.cells['2:1'].formula, '=B4+13')
  assert.equal(backing.cells['3:1'].value, 14)
  await grid(target).press('Control+z')
  await expect.poll(async () => (await snapshot(target)).sheets.length).toBe(2)
  await grid(target).press('Control+y')
  await expect.poll(async () => (await snapshot(target)).sheets.length).toBe(3)
  const reopened = await target.evaluate(() => window.sheetClipboardFixture.nativeRoundtrip())
  const reopenedBacking = reopened.sheets.find(sheet => sheet.name === backing.name)
  assert.equal(reopenedBacking.visible, false)
  assert.equal(reopenedBacking.cells['2:1'].value, 27)
  assert.equal(reopenedBacking.cells['2:1'].formula, '=B4+13')
  assert.equal(reopenedBacking.cells['3:1'].value, 14)
  assert.equal(reopened.charts[0].source.sheetId, reopenedBacking.id)
}, 40_000)

for (const kind of ['fixed', 'dynamic']) test('native portable chart copy keeps a ' + kind + ' array outside the visible data selection after source closure', async () => {
  await page.evaluate(value => window.sheetClipboardFixture.addForeignArrayChartData(value), kind)
  await select(page, 'A1:H14'); await grid(page).press('Control+c')
  await expect.poll(() => page.evaluate(async () => {
    const entry = (await navigator.clipboard.read()).find(item => item.types.includes('text/html'))
    return entry ? (await entry.getType('text/html')).text() : ''
  })).toContain('native-array-chart')
  const target = await openPage('clipboard-native-array-target-' + kind)
  await page.close(); await select(target, 'E5'); await grid(target).press('Control+v')
  await expect.poll(async () => (await snapshot(target)).charts?.length).toBe(1)
  const pasted = await snapshot(target), backing = pasted.sheets.find(sheet => sheet.id === pasted.charts[0].source.sheetId)
  assert.equal(backing.cells['1:1'].formula, '={10;20;30}')
  assert.equal(backing.cells['2:1'].value, 20)
  assert.equal(backing.cells['3:1'].value, 30)
  if (kind === 'fixed') assert.deepEqual(backing.cells['1:1'].metadata.nativeFormula.fixed, { rows: 3, columns: 1 })
  else assert.equal(backing.cells['2:1'].metadata.formulaSpillOwner.sheetId, backing.id)
  assert.equal((await history(target)).undo, 1)
  await grid(target).press('Control+z')
  await expect.poll(async () => (await snapshot(target)).sheets.length).toBe(2)
  await grid(target).press('Control+y')
  await expect.poll(async () => (await snapshot(target)).sheets.length).toBe(3)
  const reopened = await target.evaluate(() => window.sheetClipboardFixture.nativeRoundtrip())
  const reopenedBacking = reopened.sheets.find(sheet => sheet.name === backing.name)
  assert.equal(reopenedBacking.cells['1:1'].formula, '={10;20;30}')
  assert.equal(reopenedBacking.cells['2:1'].value, 20)
  assert.equal(reopened.charts[0].source.sheetId, reopenedBacking.id)
  if (kind === 'fixed') assert.deepEqual(reopenedBacking.cells['1:1'].metadata.nativeFormula.fixed, { rows: 3, columns: 1 })
}, 40_000)

test('a denied native clipboard read keeps the range and history unchanged and reports the actual failure', async () => {
  const original = await snapshot(page)
  await page.evaluate(() => navigator.clipboard.writeText('unavailable\tclipboard'))
  await context.clearPermissions()
  await context.grantPermissions([], { origin: new URL(baseURL).origin })
  assert.equal(await page.evaluate(async () => (await navigator.permissions.query({ name: 'clipboard-read' })).state), 'denied')
  await select(page, 'E5'); await ribbonButton(page, 'sheet.command.paste', '粘贴').click()
  await expect.poll(() => page.evaluate(() => window.sheetClipboardFixture.notifications().length)).toBeGreaterThan(0)
  const notice = await page.evaluate(() => window.sheetClipboardFixture.notifications().at(-1))
  assert.equal(notice.type, 'error'); assert.match(notice.message, /denied|permission|权限/i)
  assert.deepEqual((await snapshot(page)).sheets[0].cells, original.sheets[0].cells)
  assert.equal((await history(page)).undo, 0)
  await expect(grid(page)).toBeFocused()
})

test('malformed native portable author data reports failure without falling back to an incomplete table', async () => {
  const original = await snapshot(page)
  await page.evaluate(() => navigator.clipboard.write([new ClipboardItem({
    'text/plain': new Blob(['incomplete'], { type: 'text/plain' }),
    'text/html': new Blob(['<table data-office-clipboard-id="invalid" data-office-clipboard-model="{}"><tr><td>incomplete</td></tr></table>'], { type: 'text/html' }),
  })]))
  await select(page, 'E5'); await ribbonButton(page, 'sheet.command.paste', '粘贴').click()
  await expect.poll(() => page.evaluate(() => window.sheetClipboardFixture.notifications().length)).toBeGreaterThan(0)
  assert.deepEqual((await snapshot(page)).sheets[0].cells, original.sheets[0].cells)
  assert.equal((await history(page)).undo, 0)
  await expect(grid(page)).toBeFocused()
})
