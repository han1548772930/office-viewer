import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

const fixturePath = '/__document-local-embedding-test__'
let vite, browser, page, baseURL, errors
beforeAll(async () => {
  const fixture = await readFile(new URL('./fixtures/document-local-embedding.html', import.meta.url), 'utf8')
  vite = await createServer({ configFile: false, optimizeDeps: { entries: ['packages/office-studio/tests/fixtures/document-local-embedding.html'], include: ['vue', 'pinia', 'antdv-next'] }, root: process.cwd(), cacheDir: 'node_modules/.vite-docs/document-local-embedding',
    plugins: [vue(), { name: 'document-local-embedding-fixture', configureServer(server) {
      server.middlewares.use(fixturePath, async (_request, response, next) => {
        try { response.setHeader('Content-Type', 'text/html; charset=utf-8'); response.end(await server.transformIndexHtml(fixturePath, fixture)) }
        catch (error) { next(error) }
      })
    } }], server: { host: '127.0.0.1', port: 0, hmr: false, watch: null }, logLevel: 'error' })
  await vite.listen(); const address = vite.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('Vite did not allocate a fixture port')
  baseURL = 'http://127.0.0.1:' + address.port + fixturePath
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
afterAll(async () => { await browser?.close(); await vite?.close() })
beforeEach(async () => {
  errors = []; page = await browser.newPage({ viewport: { width: 2048, height: 1400 }, deviceScaleFactor: 1.25 })
  page.on('pageerror', error => errors.push(error.message))
}, 120_000)

afterEach(async () => { await page?.close(); assert.deepEqual(errors, []) })
const host = () => page.locator('[data-sheet-embedding="doc-source-shape"]').first()
const frame = () => page.locator('[data-sheet-embedding-host="doc-source-shape"]').first()
const childInput = () => host().locator('.sheet-embedding-runtime').getByRole('textbox', { name: '文档文字输入', exact: true })
const authorInput = () => page.locator('[data-author-view]').getByRole('textbox', { name: '文档文字输入', exact: true })
const state = () => page.evaluate(() => window.documentLocalEmbeddingFixture.state())
const model = () => page.evaluate(() => window.documentLocalEmbeddingFixture.model())
const text = () => page.evaluate(() => window.documentLocalEmbeddingFixture.childText())
async function load(query = '') {
  await page.goto(baseURL + query, { waitUntil: 'commit', timeout: 90_000 }); await page.waitForFunction(() => !!window.documentLocalEmbeddingFixture, undefined, { timeout: 90_000 })
  await page.evaluate(() => window.documentLocalEmbeddingFixture.boot())
  await expect(host()).toBeVisible()
  await frame().getByRole('button', { name: '进入嵌入编辑', exact: true }).click()
  await expect(childInput()).toBeVisible()
  try { await page.waitForFunction(() => window.documentLocalEmbeddingFixture.canvasReady()) }
  catch (error) {
    console.log('Docs embedded Canvas readiness', JSON.stringify(await page.evaluate(() => ({
      child: window.documentLocalEmbeddingFixture.canvasDiagnostic(), author: window.documentLocalEmbeddingFixture.canvasDiagnostic('author') }))))
    throw error
  }
}
async function clickText(owner = 'child', caret = 1) {
  await page.waitForFunction(owner => window.documentLocalEmbeddingFixture.canvasReady(owner), owner)
  const point = await page.evaluate(({ owner, caret }) => window.documentLocalEmbeddingFixture.canvasPoint(owner, caret), { owner, caret })
  await page.mouse.click(point.x, point.y)
  await expect(owner === 'child' ? childInput() : authorInput()).toBeFocused().catch(async error => {
    console.log('Docs point diagnostic', owner, point, await page.evaluate(point => window.documentLocalEmbeddingFixture.pointDiagnostic(point.x, point.y), point))
    throw error
  })
}

test('a local readonly Docs embed shares the authority model and history with its editable author view', async () => {
  await load()
  const descriptor = await page.evaluate(() => window.documentLocalEmbeddingFixture.descriptor())
  const anchor = await page.evaluate(() => window.documentLocalEmbeddingFixture.anchor())
  assert.equal(descriptor.hostType, 2); assert.equal(descriptor.childType, 1)
  assert.equal(descriptor.entry, 'sheets-floating-object'); assert.equal(descriptor.mode, 'readonly')
  assert.deepEqual(descriptor.source.ref.file, { kind: 'self' }); assert.equal(descriptor.source.ref.unit.type, 'doc')
  assert.deepEqual(anchor.source, descriptor.source); assert.equal(anchor.interaction, 'readonly')
  const before = await state()
  assert.equal(before.sameAuthority, true); assert.equal(before.sameModel, true); assert.equal(before.sameHistoryUnits, true)
  assert.equal(before.plugin, false); assert.equal(before.readonly, true); assert.equal(before.authorReadonly, false)
  await expect(childInput()).not.toBeEditable(); await expect(authorInput()).toBeEditable()
  await clickText('author'); await authorInput().press('End'); await authorInput().press('A')
  await expect.poll(text).toBe('Child textA')
  await expect.poll(() => page.evaluate(() => window.documentLocalEmbeddingFixture.layoutText())).toBe('Child textA')
  const after = await state()
  assert.equal(after.identity, before.identity); assert.equal(after.childHistory.undo, 1)
  assert.deepEqual(after.parentHistory, before.parentHistory); assert.ok(after.paints.child > before.paints.child)
  await expect(childInput()).not.toBeEditable(); await expect(authorInput()).toBeEditable()
})

test('readonly Docs typing, formatting, API writes and history cannot change the shared author', async () => {
  await load(); await page.evaluate(() => window.documentLocalEmbeddingFixture.authorInsert('A'))
  await expect.poll(text).toBe('Child textA'); await clickText()
  const before = await model(), history = (await state()).childHistory
  await childInput().press('End'); await childInput().press('Q'); await childInput().press('Control+b')
  await childInput().press('Control+z'); await childInput().press('Control+y')
  assert.deepEqual(await model(), before); assert.deepEqual((await state()).childHistory, history)
  const results = await page.evaluate(() => window.documentLocalEmbeddingFixture.tryWrites())
  assert.deepEqual(results.map(result => result.name), ['text', 'model', 'permissions', 'undo', 'redo'])
  assert.ok(results.every(result => result.rejected), JSON.stringify(results))
  assert.deepEqual(await model(), before); assert.deepEqual((await state()).childHistory, history)
})

test('readonly Docs preserves real copy and find navigation while replacement and denied copy stay blocked', async () => {
  await load(); await clickText()
  await page.evaluate(() => { window.documentLocalEmbeddingFixture.select(); window.documentLocalEmbeddingFixture.observeCopy() })
  await childInput().press('Control+c')
  await expect.poll(() => page.evaluate(() => window.documentLocalEmbeddingFixture.copies())).toEqual([{ prevented: true, text: 'Child' }])
  const before = await model(), history = (await state()).childHistory
  await childInput().press('Control+f')
  const search = host().locator('[data-document-search-input]')
  await expect(search).toBeFocused(); await search.fill('Child'); await search.press('Control+h')
  await expect(host().getByRole('button', { name: /^替\s*换$/u })).toBeDisabled()
  await expect(host().getByRole('button', { name: '全部替换', exact: true })).toBeDisabled()
  await search.press('Enter')
  await expect.poll(() => page.evaluate(() => window.documentLocalEmbeddingFixture.selected()?.selection?.focus?.offset)).toBe(5)
  await search.press('Escape'); await expect(childInput()).toBeFocused()
  assert.deepEqual(await model(), before); assert.deepEqual((await state()).childHistory, history)
  await page.evaluate(() => window.documentLocalEmbeddingFixture.setCopyDenied(true))
  await childInput().press('Control+c')
  await expect.poll(() => page.evaluate(() => window.documentLocalEmbeddingFixture.copies().length)).toBe(2)
  const copies = await page.evaluate(() => window.documentLocalEmbeddingFixture.copies())
  assert.equal(copies[1].text, ''); assert.equal((await state()).readonly, true)
})

test('readonly Docs can inspect comments and permissions while their model mutations remain unavailable', async () => {
  await load(); await clickText()
  const before = await model(), history = (await state()).childHistory
  await page.evaluate(() => window.documentLocalEmbeddingFixture.invokeRibbon('docs.operation.toggle-comment-panel'))
  const comments = host().locator('.document-comments')
  await expect(comments).toBeVisible(); await expect(comments).toContainText('Existing comment')
  await expect(comments.locator('.document-comments__reply-trigger, .document-comments__more-trigger, .document-comments__composer')).toHaveCount(0)
  await page.evaluate(() => window.documentLocalEmbeddingFixture.invokeRibbon('doc.operation.open-permissions'))
  const dialog = page.getByRole('dialog')
  await expect(dialog).toBeVisible()
  await expect(dialog.getByRole('button', { name: /保存规则|Save rule/u })).toBeDisabled()
  await expect(dialog.getByRole('button', { name: /添加规则|Add rule/u })).toBeDisabled()
  await expect(dialog.locator('textarea')).toBeDisabled()
  await page.evaluate(() => window.documentLocalEmbeddingFixture.tryCommentWrites())
  assert.deepEqual(await model(), before); assert.deepEqual((await state()).childHistory, history)
  await page.keyboard.press('Escape')
})

test('changing local Docs interaction restores editing and preserves the child session and authority history', async () => {
  await load(); await page.evaluate(() => window.documentLocalEmbeddingFixture.authorInsert('A'))
  await expect.poll(text).toBe('Child textA'); const before = await state()
  await page.evaluate(() => window.documentLocalEmbeddingFixture.setMode('interactive'))
  await expect(childInput()).toBeVisible()
  await expect(childInput()).toBeEditable().catch(async error => {
    console.log('Docs raw mode diagnostic', await childInput().evaluate(input => ({ readonly: input.readOnly, markup: input.outerHTML,
      role: input.getAttribute('role'), aria: input.getAttribute('aria-readonly'), owner: input.closest('[data-sheet-embedding]')?.outerHTML.slice(0, 500),
      inputs: [...document.querySelectorAll('[data-sheet-embedding] textarea.document-input-bridge')].map(element => ({ readonly: element.readOnly, markup: element.outerHTML.slice(0, 220) })) })))
    console.log('Docs mode diagnostic', JSON.stringify(await state()), await page.evaluate(() => window.documentLocalEmbeddingFixture.anchor()))
    throw error
  }); await clickText()
  assert.equal((await state()).identity, before.identity)
  await childInput().press('End'); await childInput().press('B'); await expect.poll(text).toBe('Child textAB')
  assert.equal((await state()).childHistory.undo, 2); assert.equal((await state()).parentHistory.undo, before.parentHistory.undo + 1)
  await childInput().press('Control+z'); await expect.poll(text).toBe('Child textA')
  await childInput().press('Control+y'); await expect.poll(text).toBe('Child textAB')
  await page.evaluate(() => window.documentLocalEmbeddingFixture.setMode('readonly'))
  await expect(childInput()).not.toBeEditable()
  const frozen = await model(), after = await state()
  await childInput().press('Control+z'); await childInput().press('Q')
  assert.deepEqual(await model(), frozen); assert.deepEqual((await state()).childHistory, after.childHistory)
  assert.equal(after.identity, before.identity); await expect(authorInput()).toBeEditable()
})

test('local Docs host removal and KeepAlive disposal release scoped views without destroying the author', async () => {
  await load(); await page.evaluate(() => window.documentLocalEmbeddingFixture.authorInsert('A'))
  await expect.poll(text).toBe('Child textA'); const before = await state()
  await page.evaluate(() => window.documentLocalEmbeddingFixture.remove())
  await expect(host()).toHaveCount(0)
  assert.equal((await state()).closed, true); assert.equal((await state()).ownerDisposed, false)
  await expect(authorInput()).toBeEditable(); assert.equal(await text(), 'Child textA')
  await page.evaluate(() => window.documentLocalEmbeddingFixture.undoHost())
  await expect(host()).toBeVisible().catch(async error => {
    console.log('Docs host undo diagnostic', JSON.stringify(await state()), JSON.stringify(await page.evaluate(() => window.documentLocalEmbeddingFixture.host())))
    throw error
  })
  await frame().getByRole('button', { name: '进入嵌入编辑', exact: true }).click()
  await expect(childInput()).toBeVisible(); await expect(childInput()).not.toBeEditable()
  assert.notEqual((await state()).identity, before.identity); assert.deepEqual((await state()).childHistory, before.childHistory)
  await page.evaluate(() => window.documentLocalEmbeddingFixture.setActive(false))
  await expect(host()).toHaveCount(0); assert.equal((await state()).closed, true)
  await expect(authorInput()).toBeEditable(); assert.equal(await text(), 'Child textA')
  await page.evaluate(() => window.documentLocalEmbeddingFixture.setActive(true))
  await expect(host()).toBeVisible()
  await frame().getByRole('button', { name: '进入嵌入编辑', exact: true }).click()
  await expect(childInput()).toBeVisible(); await expect(childInput()).not.toBeEditable()
  assert.deepEqual((await state()).childHistory, before.childHistory)
})
