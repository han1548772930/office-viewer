import { readFile } from 'node:fs/promises'
import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import { createServer } from 'vite'
import vue from '@vitejs/plugin-vue'

// Real Ant Button/Tooltip + Canvas/history drafts; execution remains deferred.
// Synthetic composition events below do not validate a native Windows IME.
const fixturePath = '/__document-heading-collapse__'


let server, browser, page, baseURL, errors
beforeAll(async () => {
  const fixture = await readFile(new URL('./fixtures/document-heading-collapse.html', import.meta.url), 'utf8')
  server = await createServer({ configFile: false, optimizeDeps: { entries: ['packages/office-studio/tests/fixtures/document-heading-collapse.html'], include: ['vue', 'pinia', 'antdv-next'] }, cacheDir: 'node_modules/.vite-docs/' + fixturePath.slice(1), root: process.cwd(), plugins: [vue(), {
    name: 'heading-collapse-fixture', configureServer(vite) {
      vite.middlewares.use(fixturePath, async (_req, res, next) => {
        try { res.setHeader('Content-Type', 'text/html; charset=utf-8'); res.end(await vite.transformIndexHtml(fixturePath, fixture)) }
        catch (error) { next(error) }
      })
    },
  }], server: { host: '127.0.0.1', port: 0, hmr: false, watch: null }, logLevel: 'error' })
  await server.listen()
  const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('Heading fixture did not allocate a port')
  baseURL = 'http://127.0.0.1:' + address.port + fixturePath
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => {
  errors = []; page = await browser.newPage({ viewport: { width: 1440, height: 900 } })
  page.on('pageerror', error => errors.push(error.message))
  await Promise.race([page.goto(baseURL, { waitUntil: 'domcontentloaded', timeout: 90_000 }),
    page.waitForEvent('pageerror', { timeout: 90_000 }).then(error => { throw error })])
  await expect(page.locator('[data-heading-collapse="parent"]')).toBeVisible({ timeout: 90_000 })
}, 120_000)
afterEach(async () => { await page?.close() })

test.each(['classic', 'grid'])('the %s Ant fold button hides actual Canvas lines and undo restores the original hidden caret', async variant => {
  await page.evaluate(value => window.headingFixture.appearance(value === 'grid', value), variant)
  const source = await page.evaluate(() => window.headingFixture.text())
  const parent = page.locator('[data-heading-collapse="parent"]')
  await parent.click()
  await expect(parent).toHaveAttribute('aria-expanded', 'false')
  await expect.poll(() => page.evaluate(() => window.headingFixture.lines().includes('child-body'))).toBe(false)
  assert.equal((await page.evaluate(() => window.headingFixture.input())).location.selection.focus.blockId, 'parent')
  assert.deepEqual(await page.evaluate(() => window.headingFixture.depth()), { undo: 1, redo: 0 })
  await page.evaluate(() => window.headingFixture.undo())
  await expect(parent).toHaveAttribute('aria-expanded', 'true')
  await expect.poll(() => page.evaluate(() => window.headingFixture.lines().includes('child-body'))).toBe(true)
  assert.equal((await page.evaluate(() => window.headingFixture.input())).location.selection.focus.blockId, 'child-body')
  await page.evaluate(() => window.headingFixture.redo())
  await expect(parent).toHaveAttribute('aria-expanded', 'false')
  assert.deepEqual(await page.evaluate(() => window.headingFixture.text()), source)
  assert.deepEqual(errors, [])
})

test('keyboard activation, nested state and public save/reopen preserve the source while refreshing button owners', async () => {
  const child = page.locator('[data-heading-collapse="child"]')
  await child.focus(); await child.press('Enter')
  await expect(child).toHaveAttribute('aria-expanded', 'false')
  await page.locator('[data-heading-collapse="parent"]').click()
  await expect(child).toHaveCount(0)
  const source = await page.evaluate(() => window.headingFixture.text())
  await page.evaluate(() => window.headingFixture.saveReopen())
  const parent = page.locator('[data-heading-collapse="parent"]')
  await expect(parent).toHaveAttribute('aria-expanded', 'false')
  await parent.click()
  await expect(child).toHaveAttribute('aria-expanded', 'false')
  await expect.poll(() => page.evaluate(() => window.headingFixture.lines().includes('child-body'))).toBe(false)
  await child.click()
  await expect.poll(() => page.evaluate(() => window.headingFixture.lines().includes('child-body'))).toBe(true)
  assert.deepEqual(await page.evaluate(() => window.headingFixture.text()), source)
  assert.deepEqual(errors, [])
})

test('composition and readonly state disable the actual button, and hidden workbench has no active fold control', async () => {
  const parent = page.locator('[data-heading-collapse="parent"]'), bridge = page.getByRole('textbox', { name: '文档文字输入', exact: true })
  await bridge.dispatchEvent('compositionstart', { data: '' })
  await expect(parent).toBeDisabled()
  await expect(page.locator('[data-outline-item="child"]')).toBeDisabled()
  await bridge.dispatchEvent('compositionend', { data: '' })
  await expect(parent).toBeEnabled()
  await page.evaluate(() => window.headingFixture.show(false))
  await expect(parent).toHaveCount(0)
  await page.evaluate(() => window.headingFixture.show(true))
  await expect(parent).toBeVisible()
  await page.evaluate(() => window.headingFixture.readonly())
  await expect(parent).toBeDisabled()
  await page.locator('[data-outline-item="child"]').click()
  assert.equal((await page.evaluate(() => window.headingFixture.input())).location.selection.focus.blockId, 'child')
  assert.deepEqual(errors, [])
})

test('outline navigation uses real Title and cell/column addresses while hidden targets resolve to the visible parent', async () => {
  await page.evaluate(() => window.headingFixture.nested())
  await expect(page.locator('.document-outline__item.is-title')).toHaveCount(1)
  await page.locator('[data-outline-item="real-title"]').click()
  await expect.poll(() => page.evaluate(() => window.headingFixture.input().location.selection.focus.blockId)).toBe('real-title')
  const before = await page.evaluate(() => window.headingFixture.snapshot().blocks)
  await page.locator('[data-outline-item="cell-heading"]').click()
  assert.deepEqual((await page.evaluate(() => window.headingFixture.input())).location.selection.focus, { blockId: 'nested-table', row: 0, col: 0, cellBlockId: 'cell-heading', offset: 0 })
  await expect(page.locator('[data-outline-item="cell-heading"]')).toHaveAttribute('aria-current', 'location')
  await page.locator('[data-outline-item="column-heading"]').click()
  assert.equal((await page.evaluate(() => window.headingFixture.input())).location.selection.focus.blockId, 'column-heading')
  assert.deepEqual(await page.evaluate(() => window.headingFixture.snapshot().blocks), before)
  await page.evaluate(() => window.headingFixture.fold('parent', true))
  await expect.poll(() => page.evaluate(() => window.headingFixture.lines().includes('cell-heading'))).toBe(false)
  await page.locator('[data-outline-item="cell-heading"]').click()
  assert.equal((await page.evaluate(() => window.headingFixture.input())).location.selection.focus.blockId, 'parent')
  assert.equal((await page.evaluate(() => window.headingFixture.snapshot())).blocks.find(block => block.id === 'parent').metadata.headingCollapsed, true)
  assert.deepEqual(await page.evaluate(() => window.headingFixture.depth()), { undo: 1, redo: 0 })
  assert.deepEqual(errors, [])
})

test('cached visible keyboard targets refresh after fold, undo, public reopen and a same-ID model replacement', async () => {
  const bridge = page.getByRole('textbox', { name: '文档文字输入', exact: true })
  async function documentEnd(expected) {
    await bridge.press('Control+End')
    await expect.poll(() => page.evaluate(() => window.headingFixture.input().location.selection.focus.blockId)).toBe(expected)
  }
  await documentEnd('next-body')
  await page.evaluate(() => window.headingFixture.fold('next', true))
  await expect.poll(() => page.evaluate(() => window.headingFixture.lines().includes('next-body'))).toBe(false)
  await documentEnd('next')
  await page.evaluate(() => window.headingFixture.undo())
  await expect.poll(() => page.evaluate(() => window.headingFixture.lines().includes('next-body'))).toBe(true)
  await documentEnd('next-body')
  await page.evaluate(() => window.headingFixture.saveReopen())
  await expect.poll(() => page.evaluate(() => window.headingFixture.lines().includes('next-body'))).toBe(true)
  await documentEnd('next-body')
  await page.evaluate(() => window.headingFixture.nested())
  await expect.poll(() => page.evaluate(() => window.headingFixture.lines().includes('cell-heading'))).toBe(true)
  await documentEnd('next')
  assert.deepEqual(await page.evaluate(() => window.headingFixture.depth()), { undo: 0, redo: 0 })
  assert.deepEqual(errors, [])
})
