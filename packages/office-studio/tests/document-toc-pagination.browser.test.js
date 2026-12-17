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

test('real numbered Canvas insertion keeps marker and page tabs through undo, redo and public snapshot reopening', async () => {
  await page.goto(baseURL + '?numbered=1', { waitUntil: 'commit', timeout: 90_000 })
  await page.waitForFunction(() => window.tocFixture?.ready(), undefined, { timeout: 90_000 })
  await page.getByRole('tab', { name: /^插\s*入$/ }).click()
  await page.getByRole('button', { name: '插入目录', exact: true }).click()
  await page.getByRole('menuitem', { name: '自动目录', exact: true }).click()
  assert.equal((await page.evaluate(() => window.tocFixture.settle())).status, 'settled')
  const entries = await page.evaluate(() => window.tocFixture.tabGeometry())
  assert.equal(entries.length, 12)
  assert.match(entries[0].text, /^3\.\t章节标题 1\t\d+$/)
  assert.match(entries[1].text, /^4\.\t章节标题 2\t\d+$/)
  for (const entry of entries.slice(0, 2)) {
    assert.equal(entry.tabs.length, 2); assert.equal(entry.tabs[0].offset, 2)
    assert.equal(entry.tabs[0].leader, 'none'); assert.equal(entry.tabs[1].leader, 'dots')
    assert.ok(entry.tabs[1].offset > entry.tabs[0].offset)
    assert.ok(entry.tabs[1].destination > entry.tabs[0].destination)
    assert.ok(entry.tabs.every(tab => Number.isFinite(tab.destination) && tab.width >= 0))
  }
  assert.ok(entries.slice(2).every(entry => entry.tabs.length === 1 && entry.tabs[0].leader === 'dots'))
  assert.deepEqual(await page.evaluate(() => window.tocFixture.history()), { undo: 1, redo: 0 })
  await page.evaluate(() => window.tocFixture.undo())
  assert.deepEqual(await page.evaluate(() => window.tocFixture.tocText()), [])
  await page.evaluate(() => window.tocFixture.redo())
  await page.waitForFunction(() => window.tocFixture.ready(), undefined, { timeout: 90_000 })
  assert.deepEqual(await page.evaluate(() => window.tocFixture.tocText()), entries.map(entry => entry.text))
  assert.deepEqual(await page.evaluate(() => window.tocFixture.reopen()), entries.map(entry => entry.text))
  await page.waitForFunction(() => window.tocFixture.ready(), undefined, { timeout: 90_000 })
  assert.deepEqual((await page.evaluate(() => window.tocFixture.tabGeometry())).map(entry => [entry.text, entry.tabs.map(tab => [tab.offset, tab.leader])]),
    entries.map(entry => [entry.text, entry.tabs.map(tab => [tab.offset, tab.leader])]))
  assert.deepEqual(errors, [])
}, 120_000)

test('real native-context Canvas update keeps title tabs and Hyperlink font ranges through Ant, history and public reopening', async () => {
  await page.goto(baseURL + '?numbered=1&nativeFont=1', { waitUntil: 'commit', timeout: 90_000 })
  await page.waitForFunction(() => window.tocFixture?.ready(), undefined, { timeout: 90_000 })
  const before = await page.evaluate(() => ({ fonts: window.tocFixture.runFonts(), history: window.tocFixture.history() }))
  await page.evaluate(() => window.tocFixture.selectToc())
  await page.getByRole('button', { name: '更新目录', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '更新目录', exact: true })
  await dialog.getByRole('radiogroup').getByRole('radio', { name: '更新整个目录', exact: true }).check()
  await dialog.getByRole('button', { name: /^应\s*用$/ }).click()
  await expect(dialog).toBeHidden()
  assert.equal((await page.evaluate(() => window.tocFixture.settle())).status, 'settled')
  const result = await page.evaluate(() => ({ fonts: window.tocFixture.runFonts(), tabs: window.tocFixture.tabGeometry(), history: window.tocFixture.history() }))
  assert.match(result.fonts[0].text, /^3\.\t章节标题 1\t子标题\t\d+$/)
  assert.equal(result.tabs[0].tabs.length, 3)
  assert.ok(result.tabs[0].tabs.every(tab => Number.isFinite(tab.destination) && tab.width >= 0))
  for (const entry of result.fonts) {
    const pageStart = entry.text.lastIndexOf('\t')
    assert.equal(entry.runs.filter(run => run.family === 'Georgia').map(run => run.text).join(''), entry.text.slice(0, pageStart))
    assert.equal(entry.runs.filter(run => run.family === 'Verdana').map(run => run.text).join(''), entry.text.slice(pageStart))
    assert.ok(entry.runs.every(run => run.size === 13 && run.color === '#123456'))
  }
  assert.deepEqual(result.history, { undo: before.history.undo + 1, redo: 0 })
  await page.evaluate(() => window.tocFixture.undo())
  await expect.poll(() => page.evaluate(() => window.tocFixture.ready())).toBe(true)
  assert.deepEqual(await page.evaluate(() => window.tocFixture.runFonts()), before.fonts)
  await page.evaluate(() => window.tocFixture.redo())
  await expect.poll(() => page.evaluate(() => window.tocFixture.ready())).toBe(true)
  assert.deepEqual(await page.evaluate(() => window.tocFixture.runFonts()), result.fonts)
  await page.evaluate(() => window.tocFixture.reopen())
  await page.waitForFunction(() => window.tocFixture.ready(), undefined, { timeout: 90_000 })
  // Public body decoding may split at a PAGEREF boundary. Compare the exact styling per character.
  const characterFonts = entries => entries.map(({ text, runs }) => ({
    text, characters: runs.flatMap(({ text, ...font }) => Array.from(text, char => ({ char, ...font }))),
  }))
  assert.deepEqual(characterFonts(await page.evaluate(() => window.tocFixture.runFonts())), characterFonts(result.fonts))
  assert.deepEqual(errors, [])
}, 120_000)

test('cleared native page separators keep the real Canvas default grid through public snapshot reopening', async () => {
  await page.goto(baseURL + '?nativeClear=1', { waitUntil: 'commit', timeout: 90_000 })
  await page.waitForFunction(() => window.tocFixture?.ready(), undefined, { timeout: 90_000 })
  const before = await page.evaluate(() => ({ tabs: window.tocFixture.tabGeometry(), stops: window.tocFixture.nativeTabStops(),
    history: window.tocFixture.history() }))
  assert.equal(before.tabs.length, 12)
  for (const row of before.tabs) {
    assert.equal(row.tabs.length, 1)
    const tab = row.tabs[0]
    assert.equal(row.text[tab.offset], '\t'); assert.equal(tab.end, tab.offset + 1)
    assert.equal(tab.leader, 'none'); assert.equal(tab.alignment, 'left')
    assert.ok(tab.width > 0 && tab.position > 0 && tab.position < 320)
    assert.ok(Math.abs(tab.position / 48 - Math.round(tab.position / 48)) < 1e-6)
    assert.ok(Math.abs(tab.destination - tab.position) < 1e-6)
  }
  assert.ok(before.stops.every(stops => stops.at(-1).alignment === 'clear' && stops.at(-1).positionTwips === 4800))
  await page.evaluate(() => window.tocFixture.selectToc())
  assert.deepEqual(await page.evaluate(() => window.tocFixture.history()), before.history)
  assert.deepEqual(await page.evaluate(() => window.tocFixture.reopen()), before.tabs.map(row => row.text))
  await page.waitForFunction(() => window.tocFixture.ready(), undefined, { timeout: 90_000 })
  const after = await page.evaluate(() => ({ tabs: window.tocFixture.tabGeometry(), stops: window.tocFixture.nativeTabStops() }))
  assert.deepEqual(after.stops, before.stops)
  const destinations = rows => rows.map(row => [row.text, row.tabs.map(tab => [tab.offset, tab.leader, tab.alignment, tab.position])])
  assert.deepEqual(destinations(after.tabs), destinations(before.tabs))
  assert.deepEqual(errors, [])
}, 120_000)

test.each(['classic', 'grid'])('ordinary %s Canvas tabs preserve an empty native grid through command history and public snapshot reopening', async variant => {
  await page.goto(baseURL + '?ordinaryTabs=1', { waitUntil: 'commit', timeout: 90_000 })
  await page.waitForFunction(() => window.tocFixture?.ready(), undefined, { timeout: 90_000 })
  await page.evaluate(value => window.tocFixture.appearance(value === 'grid', value), variant)
  await expect.poll(() => page.evaluate(() => window.tocFixture.ready())).toBe(true)
  const before = await page.evaluate(() => ({ row: window.tocFixture.bodyTabGeometry(), history: window.tocFixture.history() }))
  const assertGrid = row => {
    assert.equal(row.tabs.length, 1)
    const tab = row.tabs[0]
    assert.equal(row.text[tab.offset], '\t'); assert.equal(tab.end, tab.offset + 1)
    assert.equal(tab.leader, 'none'); assert.equal(tab.alignment, 'left')
    assert.ok(tab.width > 0 && tab.position > 0 && tab.position < 320)
    assert.ok(Math.abs(tab.position / 48 - Math.round(tab.position / 48)) < 1e-6)
    assert.ok(Math.abs(tab.destination - tab.position) < 1e-6)
    assert.deepEqual(row.source.details.officeParagraphTabs.stops, [])
    assert.equal(row.source.details.style.tabStops[0].alignment, 'right')
  }
  assert.equal(before.row.text, '😀Alpha\t9'); assert.equal(before.row.tabs[0].offset, 7); assertGrid(before.row)
  assert.equal(await page.evaluate(() => window.tocFixture.editBody().changed), true)
  await expect.poll(() => page.evaluate(() => window.tocFixture.ready())).toBe(true)
  const edited = await page.evaluate(() => ({ row: window.tocFixture.bodyTabGeometry(), history: window.tocFixture.history() }))
  assert.equal(edited.row.text, '!😀Alpha\t9'); assert.equal(edited.row.tabs[0].offset, 8); assertGrid(edited.row)
  assert.deepEqual(edited.history, { undo: before.history.undo + 1, redo: 0 })
  await page.evaluate(() => window.tocFixture.undo())
  await expect.poll(() => page.evaluate(() => window.tocFixture.ready())).toBe(true)
  assert.deepEqual(await page.evaluate(() => window.tocFixture.bodyTabGeometry()), before.row)
  await page.evaluate(() => window.tocFixture.redo())
  await expect.poll(() => page.evaluate(() => window.tocFixture.ready())).toBe(true)
  assert.deepEqual(await page.evaluate(() => window.tocFixture.bodyTabGeometry()), edited.row)
  assert.equal(await page.evaluate(() => window.tocFixture.reopenBody()), edited.row.text)
  await page.waitForFunction(() => window.tocFixture.ready(), undefined, { timeout: 90_000 })
  assert.deepEqual(await page.evaluate(() => window.tocFixture.bodyTabGeometry()), edited.row)
  assert.deepEqual(errors, [])
}, 120_000)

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
  const modes = dialog.getByRole('radiogroup')
  await modes.getByRole('radio', { name: '更新整个目录', exact: true }).check()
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
