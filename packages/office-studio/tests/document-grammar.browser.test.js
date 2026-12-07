import { readFile } from 'node:fs/promises'
import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import { createServer } from 'vite'
import vue from '@vitejs/plugin-vue'

// Deferred integration draft. Requires matching built public/compute WASM; no JS grammar substitute.
const route = '/__document-grammar__'


let server, browser, page, base
beforeAll(async () => {
  const fixture = await readFile(new URL('./fixtures/document-grammar.html', import.meta.url), 'utf8')
  server = await createServer({ configFile: false, cacheDir: 'node_modules/.vite-docs/document-grammar', optimizeDeps: { entries: ['packages/office-studio/tests/fixtures/document-grammar.html'], include: ['vue', 'pinia', 'antdv-next'] }, root: process.cwd(), plugins: [vue(), { name: 'document-grammar-fixture', configureServer(server) {
    server.middlewares.use(async (request, response, next) => { if (request.url?.split('?')[0] !== route) return next(); try { response.setHeader('Content-Type', 'text/html; charset=utf-8'); response.end(await server.transformIndexHtml(route, fixture)) } catch (error) { next(error) } })
  } }], server: { host: '127.0.0.1', port: 0, hmr: false, watch: null }, logLevel: 'error' })
  await server.listen(); base = server.resolvedUrls.local[0]; browser = await chromium.launch({ channel: 'msedge', headless: true })
})
afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => { page = await browser.newPage(); await page.goto(new URL(route, base).href, { waitUntil: 'commit', timeout: 90_000 }); await page.waitForFunction(() => window.grammarFixture?.ready, undefined, { timeout: 90_000 }) }, 120_000)

afterEach(async () => { await page?.close() })

test('real Rust grammar flows through Ant panel, source replacement, undo/redo and save/reopen', async () => {
  const original = await page.evaluate(() => window.grammarFixture.model())
  const state = await page.evaluate(() => window.grammarFixture.state())
  assert.equal(state.status, 'ready'); assert.equal(state.grammar.failedLanguages.length, 0)
  assert.ok(state.issues.some(item => item.ruleId === 'RepeatedWords' && item.word === 'the the'))
  await expect(page.getByRole('button', { name: '加入个人词典', exact: true })).toHaveCount(0)
  await page.getByLabel('替换为', { exact: true }).fill('')
  await page.getByRole('button', { name: /^替\s*换$/ }).click()
  assert.equal(await page.evaluate(() => window.grammarFixture.text()), '🙂 This is  example.')
  const edited = await page.evaluate(() => window.grammarFixture.model())
  assert.equal(edited.blocks[0].runs.at(-1).italic, true, 'unrelated source styling survives a grammar deletion')
  assert.equal(await page.evaluate(() => window.grammarFixture.undo()), true)
  assert.deepEqual((await page.evaluate(() => window.grammarFixture.model())).blocks, original.blocks)
  assert.equal(await page.evaluate(() => window.grammarFixture.redo()), true)
  const authored = blocks => blocks.map(({ id, type, level, style, runs }) => ({ id, type, level,
    style: { spacingRule: 'auto', indentStart: 0, indentEnd: 0, indentFirstLine: 0, hanging: 0, ...style },
    // Public save/reopen adds source provenance and drops the deleted empty run.
    // All nonempty run identities, text and author formatting must survive.
    runs: runs.filter(run => run.text).map(({ metadata, ...run }) => ({ verticalAlign: 'baseline', ...run })),
  }))
  assert.deepEqual(authored((await page.evaluate(() => window.grammarFixture.reopen())).blocks), authored(edited.blocks))
})

test('rule ignore and theme changes do not mutate content or create history', async () => {
  const original = await page.evaluate(() => window.grammarFixture.model())
  await page.evaluate(() => window.grammarFixture.dark())
  await page.getByRole('button', { name: '忽略此语法规则', exact: true }).click()
  const state = await page.evaluate(() => window.grammarFixture.state())
  assert.equal(state.issues.some(item => item.ruleId === 'RepeatedWords'), false)
  assert.deepEqual(await page.evaluate(() => window.grammarFixture.model()), original)
  assert.equal(await page.evaluate(() => window.grammarFixture.undo()), false)
})
