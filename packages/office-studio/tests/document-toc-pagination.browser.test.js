import { readFile } from 'node:fs/promises'
import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import { createServer } from 'vite'
import vue from '@vitejs/plugin-vue'

// Unexecuted real Canvas/Ant/Facade/history drafts. Synthetic FontFaceSet
// notifications verify lifecycle wiring; they do not claim real font/IME coverage.
const fixturePath = '/__document-toc-pagination__'


let server, browser, page, baseURL, errors
beforeAll(async () => {
  const fixture = await readFile(new URL('./fixtures/document-toc-pagination.html', import.meta.url), 'utf8')
  server = await createServer({ configFile: false, optimizeDeps: { entries: ['packages/office-studio/tests/fixtures/document-toc-pagination.html'], include: ['vue', 'pinia', 'antdv-next'] }, cacheDir: 'node_modules/.vite-docs/' + fixturePath.slice(1), root: process.cwd(), plugins: [vue(), {
    name: 'toc-pagination-fixture', configureServer(vite) {
      vite.middlewares.use(fixturePath, async (_req, res, next) => {
        try { res.setHeader('Content-Type', 'text/html; charset=utf-8'); res.end(await vite.transformIndexHtml(fixturePath, fixture)) }
        catch (error) { next(error) }
      })
    },
  }], server: { host: '127.0.0.1', port: 0, hmr: false, watch: null }, logLevel: 'error' })
  await server.listen()
  const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('Vite did not allocate a fixture port')
  baseURL = 'http://127.0.0.1:' + address.port + fixturePath
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => {
  errors = []; page = await browser.newPage({ viewport: { width: 1440, height: 900 } })
  page.on('pageerror', error => errors.push(error.message))
  await page.goto(baseURL, { waitUntil: 'commit', timeout: 90_000 })
  await page.waitForFunction(() => window.tocFixture?.ready(), undefined, { timeout: 90_000 })
}, 120_000)
afterEach(async () => { await page?.close() })

test.each(['classic', 'grid'])('the %s automatic TOC menu reflows real page labels in one undo entry', async variant => {
  await page.evaluate(value => window.tocFixture.appearance(value === 'grid', value), variant)
  await page.getByRole('tab', { name: /^插\s*入$/ }).click()
  await page.getByRole('button', { name: '插入目录', exact: true }).click()
  await page.getByRole('menuitem', { name: '自动目录', exact: true }).click()
  assert.equal((await page.evaluate(() => window.tocFixture.settle())).status, 'settled')
  await expect.poll(() => page.evaluate(() => {
    const { labels } = window.tocFixture.layout(), fields = window.tocFixture.fields()
    return { count: fields.length, mismatches: fields.flatMap(field => field.page === String(labels[field.headingId])
      ? [] : [{ ...field, expected: labels[field.headingId] }]) }
  })).toEqual({ count: 12, mismatches: [] })
  assert.deepEqual(await page.evaluate(() => window.tocFixture.history()), { undo: 1, redo: 0 })
  const fields = await page.evaluate(() => window.tocFixture.fields())
  await page.evaluate(() => window.tocFixture.undo())
  await expect.poll(() => page.evaluate(() => window.tocFixture.fields().length)).toBe(0)
  await page.evaluate(() => window.tocFixture.redo())
  await expect.poll(() => page.evaluate(() => window.tocFixture.fields())).toEqual(fields)
  assert.deepEqual(errors, [])
})

test('font invalidation publishes pending state, clears fallback metrics and recomputes without content history', async () => {
  const initial = await page.evaluate(() => window.tocFixture.layout())
  const pending = await page.evaluate(() => {
    document.fonts.dispatchEvent(new Event('loading'))
    return window.tocFixture.layout()
  })
  assert.equal(pending.complete, false)
  assert.ok(pending.fontVersion > initial.fontVersion)
  await page.evaluate(() => document.fonts.dispatchEvent(new Event('loadingdone')))
  await expect.poll(() => page.evaluate(() => window.tocFixture.ready())).toBe(true)
  assert.ok((await page.evaluate(() => window.tocFixture.layout())).generation > initial.generation)
  assert.deepEqual(await page.evaluate(() => window.tocFixture.history()), { undo: 0, redo: 0 })
  assert.deepEqual(errors, [])
})

test.each(['classic', 'grid'])('the %s update dialog and remove command share the actual TOC model and isolated history', async variant => {
  await page.evaluate(value => window.tocFixture.appearance(value === 'grid', value), variant)
  assert.equal(await page.evaluate(() => window.tocFixture.insert()), true)
  await page.evaluate(() => window.tocFixture.renameFirstHeading())
  await expect.poll(() => page.evaluate(() => window.tocFixture.ready())).toBe(true)
  const before = await page.evaluate(() => window.tocFixture.history())
  await page.evaluate(() => window.tocFixture.selectToc())
  await page.getByRole('button', { name: '更新目录', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '更新目录', exact: true })
  await dialog.getByRole('combobox').click()
  await page.locator('.ant-select-dropdown:visible .ant-select-item-option-content').filter({ hasText: /^更新整个目录$/ }).click()
  await dialog.getByRole('button', { name: /^应\s*用$/ }).click()
  await expect(dialog).toBeHidden()
  assert.equal((await page.evaluate(() => window.tocFixture.settle())).status, 'settled')
  await expect.poll(() => page.evaluate(() => window.tocFixture.tocText()[0]?.startsWith('新标题 '))).toBe(true)
  assert.deepEqual(await page.evaluate(() => window.tocFixture.history()), { undo: before.undo + 1, redo: 0 })
  const text = await page.evaluate(() => window.tocFixture.tocText())
  await page.evaluate(() => window.tocFixture.selectToc())
  await page.getByRole('button', { name: '删除目录', exact: true }).click()
  await expect.poll(() => page.evaluate(() => window.tocFixture.fields().length)).toBe(0)
  assert.deepEqual(await page.evaluate(() => window.tocFixture.history()), { undo: before.undo + 2, redo: 0 })
  await page.evaluate(() => window.tocFixture.undo())
  await expect.poll(() => page.evaluate(() => window.tocFixture.tocText())).toEqual(text)
  await page.evaluate(() => window.tocFixture.redo())
  await expect.poll(() => page.evaluate(() => window.tocFixture.fields().length)).toBe(0)
  assert.deepEqual(errors, [])
})

test('the fixed public dialog operation opens the Ant dialog and releases its owner while the workbench is inactive', async () => {
  assert.equal(await page.evaluate(() => window.tocFixture.insert()), true)
  await page.evaluate(() => window.tocFixture.selectToc())
  const before = await page.evaluate(() => window.tocFixture.history())
  assert.equal(await page.evaluate(() => window.tocFixture.openDialog()), true)
  const dialog = page.getByRole('dialog', { name: '更新目录', exact: true })
  await expect(dialog).toBeVisible()
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(dialog).toBeHidden()
  assert.deepEqual(await page.evaluate(() => window.tocFixture.history()), before)
  await page.evaluate(() => window.tocFixture.show(false))
  assert.equal(await page.evaluate(() => window.tocFixture.openDialog()), false)
  await page.evaluate(() => window.tocFixture.show(true))
  await expect.poll(() => page.evaluate(() => window.tocFixture.ready())).toBe(true)
  await page.evaluate(() => window.tocFixture.selectToc())
  assert.equal(await page.evaluate(() => window.tocFixture.openDialog()), true)
  await expect(dialog).toBeVisible()
  assert.deepEqual(await page.evaluate(() => window.tocFixture.history()), before)
  assert.deepEqual(errors, [])
})
