import assert from 'node:assert/strict'
import { readFile, writeFile } from 'node:fs/promises'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

const fixturePath = '/__sheet-embedding-test__'
let vite, browser, page, url, errors
beforeAll(async () => {
  const fixture = await readFile(new URL('./fixtures/sheet-embedding.html', import.meta.url), 'utf8')
  vite = await createServer({ configFile: false, optimizeDeps: { entries: ['packages/office-studio/tests/fixtures/sheet-embedding.html'], include: ['vue', 'pinia', 'antdv-next'] }, root: process.cwd(), cacheDir: 'node_modules/.vite-sheets/sheet-embedding',
    plugins: [vue(), { name: 'sheet-embedding-fixture', configureServer(server) {
      server.middlewares.use(fixturePath, async (_request, response, next) => {
        try { response.setHeader('Content-Type', 'text/html; charset=utf-8'); response.end(await server.transformIndexHtml(fixturePath, fixture)) }
        catch (error) { next(error) }
      })
    } }], server: { host: '127.0.0.1', port: 0, hmr: false, watch: null }, logLevel: 'error' })
  await vite.listen(); const address = vite.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('No fixture port')
  url = 'http://127.0.0.1:' + address.port + fixturePath
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
afterAll(async () => { await browser?.close(); await vite?.close() })
beforeEach(async () => {
  errors = []; page = await browser.newPage({ viewport: { width: 1500, height: 1200 }, deviceScaleFactor: 1.25 })
  await page.addInitScript(() => Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined }))
  page.on('pageerror', error => errors.push(error.message))
})
afterEach(async context => {
  if (context.task.result?.state === 'fail') {
    const diagnostic = await page?.evaluate(() => window.sheetEmbeddingFixture?.diagnose()).catch(error => ({ error: error.message }))
    await writeFile('test-results/sheets-embedding-failed-' + context.task.name.replace(/[^a-z0-9]+/giu, '-').slice(0, 90) + '.json', JSON.stringify(diagnostic, null, 2))
  }
  try { await page?.evaluate(() => window.sheetEmbeddingFixture?.dispose()); assert.deepEqual(errors, []) }
  finally { await page?.close() }
})
const state = () => page.evaluate(() => window.sheetEmbeddingFixture.state())
const inline = () => page.locator('[data-sheet-embedding-host]').first()
const childText = () => page.evaluate(() => window.sheetEmbeddingFixture.childText())
const childGrid = () => page.locator('.sheet-embedding-runtime [role="grid"]').first()
async function load(query = '', denied = false) {
  await page.goto(url + query, { waitUntil: 'domcontentloaded' }); await page.waitForFunction(() => !!window.sheetEmbeddingFixture)
  await page.evaluate(() => window.sheetEmbeddingFixture.boot())
  if (denied) return
  await expect(inline()).toBeVisible()
  await expect(inline().locator('.sheet-embedding-preview').getByRole('gridcell')).toContainText(query.includes('target-first') ? 'FIRST SOURCE' : 'ACTIVE SOURCE')
}
async function enter() {
  await inline().getByRole('button', { name: '进入嵌入编辑', exact: true }).click()
  await expect(childGrid()).toBeVisible()
}
async function edit(text) {
  await childGrid().focus(); await childGrid().press('F2')
  const input = page.locator('.sheet-embedding-runtime .canvas-cell-input input, .sheet-embedding-runtime .canvas-cell-input textarea')
  await expect(input).toBeVisible(); await input.fill(text); await input.press('Enter')
}

test('stage2 mount loads a real passive preview without mounting an editable child or changing host history', async () => {
  await load('?mount=stage2&target-first')
  const current = await state()
  assert.equal(current.hosts[0].mounted, false); assert.equal(current.hosts[0].stage, 'inactive')
  assert.equal(current.hosts[0].viewIdentity, undefined); assert.equal(current.parentHistory.undo, 0)
  assert.equal(current.parentActive, 'embedding-parent')
  await expect(inline().locator('.sheet-embedding-runtime')).toHaveCount(0)
})

test('the authoritative child edits and keyboard undo/redo leave parent content and selection history intact', async () => {
  await load(); await enter()
  const before = await state(); await edit('LIVE CHILD')
  await expect.poll(childText).toBe('LIVE CHILD')
  const after = await state(); assert.equal(after.childHistory.undo, 1); assert.deepEqual(after.parent, before.parent); assert.deepEqual(after.parentHistory, before.parentHistory)
  assert.equal(after.parentActive, 'embedding-parent'); assert.equal(after.childActive.workbook, 'child-book')
  await childGrid().press('Control+z'); await expect.poll(childText).toBe('ACTIVE SOURCE')
  await childGrid().press('Control+y'); await expect.poll(childText).toBe('LIVE CHILD')
  assert.deepEqual((await state()).parentHistory, before.parentHistory)
})

test('independent browser markers hit the exact child cell under parent zoom, rotation and shear', async () => {
  await load(); await enter()
  await page.evaluate(async () => { await window.sheetEmbeddingFixture.zoom(125); await window.sheetEmbeddingFixture.setTransform({ a: 0.97, b: 0.11, c: -0.08, d: 1.01, e: 45, f: 15 });
    window.sheetEmbeddingFixture.setAncestorTransform('rotate(4deg) skewX(6deg)') })
  const before = await state(), point = await page.evaluate(() => window.sheetEmbeddingFixture.childCellPoint(1, 2))
  await page.mouse.click(point.x, point.y)
  await expect.poll(async () => (await state()).childSelection?.ranges?.[0] ?? (await state()).childSelection).toMatchObject({ startRow: 1, startColumn: 2 })
  const after = await state(); assert.deepEqual(after.parentHistory, before.parentHistory)
  const rootWidth = await childGrid().evaluate(element => element.clientWidth)
  assert.ok(rootWidth > 300); assert.equal(after.hosts[0].layouts.panes[0].frame.width, 900)
})

test('four frozen panes mirror real painted colors while pane activation and Drawer preserve one live instance', async () => {
  await load('?frozen'); await enter()
  await expect.poll(async () => (await state()).hosts[0].stats.copies).toBeGreaterThan(0)
  const before = await state(); assert.equal(before.hosts[0].layouts.panes.length, 4)
  const mirrors = await page.locator('.sheet-embedding-mirror').evaluateAll(canvases => canvases.map(canvas => {
    const pixels = canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height).data
    let colored = 0, nonempty = 0
    for (let index = 0; index < pixels.length; index += 4) { if (pixels[index + 3]) nonempty++; if (pixels[index] === 218 && pixels[index + 1] === 74 && pixels[index + 2] === 102) colored++ }
    return { colored, nonempty, width: canvas.width, height: canvas.height }
  }))
  assert.ok(mirrors.some(mirror => mirror.colored > 5), JSON.stringify(mirrors)); assert.ok(mirrors.every(mirror => mirror.nonempty > 0))
  await inline().getByRole('button', { name: '在此区域编辑嵌入文档', exact: true }).first().click()
  await expect.poll(async () => (await state()).hosts[0].viewIdentity).toBe(before.hosts[0].viewIdentity)
  await inline().getByRole('button', { name: '放大嵌入文档', exact: true }).click()
  await expect(page.getByRole('dialog', { name: '嵌入文档', exact: true })).toBeVisible()
  await expect(page.locator('.sheet-embedding-expanded .sheet-embedding-runtime [role="grid"]')).toBeVisible()
  const expanded = await state(); assert.equal(expanded.hosts[0].uid, before.hosts[0].uid); assert.equal(expanded.hosts[0].viewIdentity, before.hosts[0].viewIdentity); assert.equal(expanded.hosts[0].childUid, before.hosts[0].childUid)
  await page.getByRole('button', { name: '返回原位', exact: true }).click()
  await expect(childGrid()).toBeVisible(); assert.equal((await state()).hosts[0].viewIdentity, before.hosts[0].viewIdentity)
})

test('host view denial prevents provider IO and restoring access loads actual external content', async () => {
  await load('?mount=stage2&provider&deny-host', true)
  assert.equal((await state()).providers.calls, 0); await expect(inline()).toHaveCount(0)
  await page.evaluate(() => window.sheetEmbeddingFixture.denyHost(false))
  await expect(inline().locator('.sheet-embedding-preview').getByRole('gridcell')).toContainText('ACTIVE SOURCE')
  assert.equal((await state()).providers.calls, 1); assert.equal((await state()).hosts[0].mounted, false)
})

test('automatic Docs height follows actual pagination while host author data and history remain unchanged', async () => {
  await page.goto(url + '?child-doc&resize=height-auto'); await page.waitForFunction(() => !!window.sheetEmbeddingFixture)
  await page.evaluate(() => window.sheetEmbeddingFixture.boot()); await expect(inline()).toBeVisible()
  await expect.poll(async () => (await state()).hosts[0].layouts.worldFrame.height).toBeGreaterThan(900)
  const before = await state(); await page.evaluate(() => window.sheetEmbeddingFixture.extendDocument())
  await expect.poll(async () => (await state()).hosts[0].layouts.worldFrame.height).toBeGreaterThan(before.hosts[0].layouts.worldFrame.height + 800)
  const after = await state(); assert.deepEqual(after.parent, before.parent); assert.deepEqual(after.parentHistory, before.parentHistory)
  assert.equal(after.parent.sheets[0].shapes[0].geometry.height, 550)
})

test('KeepAlive deactivation releases live leases and every retained mirror buffer before reactivation', async () => {
  await load('?frozen'); await enter(); await expect.poll(async () => (await state()).hosts[0].stats.backingBytes).toBeGreaterThan(0)
  const before = await state(); await page.evaluate(() => window.sheetEmbeddingFixture.setActive(false))
  assert.equal((await state()).hosts.length, 0)
  const released = await page.evaluate(() => window.sheetEmbeddingFixture.retired())
  assert.equal(released[0].active, false); assert.equal(released[0].stats.backingBytes, 0); assert.ok(released[0].sizes.every(size => size[0] === 1 && size[1] === 1))
  await page.evaluate(() => window.sheetEmbeddingFixture.setActive(true))
  await expect(inline().locator('.sheet-embedding-preview').getByRole('gridcell')).toContainText('ACTIVE SOURCE')
  assert.notEqual((await state()).hosts[0].uid, before.hosts[0].uid)
})

test('enlargement retains the active child when the author scrolls offscreen and collapse returns host focus', async () => {
  await load(); await enter(); const before = await state()
  await inline().getByRole('button', { name: '放大嵌入文档', exact: true }).click()
  await expect(page.getByRole('dialog', { name: '嵌入文档', exact: true })).toBeVisible()
  await page.evaluate(() => window.sheetEmbeddingFixture.scroll(1100, 1400))
  const expanded = await state(); assert.equal(expanded.hosts[0].layouts.panes[0].key, 'expanded-offscreen'); assert.equal(expanded.hosts[0].viewIdentity, before.hosts[0].viewIdentity)
  await expect(page.locator('.sheet-embedding-expanded .sheet-embedding-runtime [role="grid"]')).toBeVisible()
  await page.getByRole('button', { name: '返回原位', exact: true }).click()
  await expect(page.locator('.excel-workbench > .sheet-canvas-layout [role="grid"]').first()).toBeFocused()
  assert.equal((await state()).hosts.length, 0)
})
