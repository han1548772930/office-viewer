import assert from 'node:assert/strict'
import { execFile, spawn } from 'node:child_process'
import { once } from 'node:events'
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { createServer as createSocket } from 'node:net'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { promisify } from 'node:util'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

const fixturePath = '/__document-embedding-test__', run = promisify(execFile)
let vite, browser, page, baseURL, service, serviceURL, token, directory, errors
beforeAll(async () => {
  const fixture = await readFile(new URL('./fixtures/document-embedding.html', import.meta.url), 'utf8')
  vite = await createServer({ configFile: false, optimizeDeps: { entries: ['packages/office-studio/tests/fixtures/document-embedding.html'], include: ['vue', 'pinia', 'antdv-next'] }, root: process.cwd(), cacheDir: 'node_modules/.vite-docs/document-embedding',
    plugins: [vue(), { name: 'document-embedding-fixture', configureServer(server) {
      server.middlewares.use(fixturePath, async (_request, response, next) => {
        try { response.setHeader('Content-Type', 'text/html; charset=utf-8'); response.end(await server.transformIndexHtml(fixturePath, fixture)) }
        catch (error) { next(error) }
      })
    } }], server: { host: '127.0.0.1', port: 0, hmr: false, watch: null }, logLevel: 'error' })
  await vite.listen(); const address = vite.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('Vite did not allocate a fixture port')
  baseURL = 'http://127.0.0.1:' + address.port + fixturePath
  const socket = createSocket(); socket.listen({ host: '127.0.0.1', port: 0 }); await once(socket, 'listening')
  const serverAddress = socket.address(); await new Promise((complete, fail) => socket.close(error => error ? fail(error) : complete()))
  if (!serverAddress || typeof serverAddress === 'string') throw new Error('Office Server did not allocate a fixture port')
  serviceURL = 'http://127.0.0.1:' + serverAddress.port
  directory = await mkdtemp(join(tmpdir(), 'office-server-docs-embedding-'))
  const binary = process.env.OFFICE_SERVER_TEST_BINARY ?? join(process.cwd(), 'services/office-server/target/debug/office-server.exe')
  const env = { ...process.env, OFFICE_SERVER_BIND: '127.0.0.1:' + serverAddress.port, OFFICE_SERVER_DATA_DIR: directory,
    OFFICE_SERVER_ORIGIN: new URL(baseURL).origin }
  const identity = await run(binary, ['identity', 'create', 'fixture-owner', 'fixture-owner'], { env, timeout: 10_000, windowsHide: true })
  token = JSON.parse(identity.stdout).token
  assert.equal(typeof token, 'string')
  service = spawn(binary, [], { env, stdio: 'ignore', windowsHide: true }); await once(service, 'spawn')
  await expect.poll(async () => {
    try { return (await fetch(serviceURL + '/health', { signal: AbortSignal.timeout(2_000) })).ok }
    catch { return false }
  }, { timeout: 15_000 }).toBe(true)
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
afterAll(async () => {
  await browser?.close(); await vite?.close()
  if (service && service.exitCode === null && service.signalCode === null) { const done = once(service, 'exit'); service.kill(); await done }
  if (directory) {
    assert.ok(resolve(directory).startsWith(resolve(join(tmpdir(), 'office-server-docs-embedding-'))))
    await rm(directory, { recursive: true, force: true })
  }
})
beforeEach(async () => {
  errors = []; page = await browser.newPage({ viewport: { width: 1440, height: 1200 }, deviceScaleFactor: 1.25 })
  page.on('pageerror', error => errors.push(error.message))
}, 120_000)

afterEach(async () => { await page?.close(); assert.deepEqual(errors, []) })
async function load(query = '') {
  await page.goto(baseURL + query); await page.waitForFunction(() => !!window.documentEmbeddingFixture)
  await page.evaluate(config => window.documentEmbeddingFixture.boot(config), { baseUrl: serviceURL, token })
  await page.waitForFunction(() => window.documentEmbeddingFixture.ready())
  await page.evaluate(() => window.documentEmbeddingFixture.scrollToEmbedding())
  await expect(inline()).toBeVisible()
}
const inline = () => page.locator('[data-document-embedding]').first()
const parentHistory = () => page.evaluate(() => window.documentEmbeddingFixture.parentHistory())
const childHistory = () => page.evaluate(() => window.documentEmbeddingFixture.childHistory())
const childText = () => page.evaluate(() => window.documentEmbeddingFixture.childText())
const sessions = () => page.evaluate(() => window.documentEmbeddingFixture.sessions())
const near = (actual, expected, tolerance = 1) => assert.ok(Math.abs(actual - expected) <= tolerance, `${actual} != ${expected}`)
async function clickChildText(caret = 1) {
  await page.waitForFunction(() => window.documentEmbeddingFixture.childCanvasReady())
  const point = await page.evaluate(caret => window.documentEmbeddingFixture.childCanvasPoint(caret), caret)
  await page.mouse.click(point.x, point.y)
  await expect(inline().getByRole('textbox', { name: '文档文字输入', exact: true })).toBeFocused()
}

test('the body reference opens the first visible worksheet when synchronized content has no active sheet', async () => {
  await load(); await expect(inline().getByRole('gridcell')).toContainText('FIRST SOURCE')
  const child = await page.evaluate(() => window.documentEmbeddingFixture.child())
  assert.equal(child.activeSheetId, await page.evaluate(() => window.documentEmbeddingFixture.ids.firstSheet))
  assert.equal(await sessions(), 1); assert.equal((await parentHistory()).undo, 0)
  await expect(inline().locator('canvas')).toBeVisible()

})

test('nested table snapshots retain their actual cell height and the saved active worksheet', async () => {
  await load('?scenario=table&mode=snapshot'); await expect(inline().getByRole('gridcell')).toContainText('ACTIVE SOURCE')
  const [frame] = await page.evaluate(() => window.documentEmbeddingFixture.frames())
  assert.equal(frame.rectangle.height, 420); assert.ok(frame.rectangle.width < 704)
  assert.ok(frame.clip.x >= frame.rectangle.x)
  assert.equal((await parentHistory()).undo, 0)
})

test('repeated header instances preserve one stored identity and open on each physical page', async () => {
  await load('?scenario=header&mode=snapshot'); await expect(inline().getByRole('gridcell')).toContainText('ACTIVE SOURCE')
  const frames = await page.evaluate(() => window.documentEmbeddingFixture.frames())
  assert.equal(frames.length, 2); assert.deepEqual(frames.map(frame => frame.page), [0, 1])
  assert.equal(frames[0].anchor.embeddingId, frames[1].anchor.embeddingId)
  assert.notEqual(frames[0].key, frames[1].key)
  assert.equal(frames[0].host.story, 'header')
  await page.evaluate(() => window.documentEmbeddingFixture.scrollToEmbedding(1))
  await expect(inline().getByRole('gridcell')).toContainText('ACTIVE SOURCE')
})

test('an explicit snapshot target selects the requested source sheet without changing the saved active sheet', async () => {
  await load('?mode=snapshot&target=first'); await expect(inline().getByRole('gridcell')).toContainText('FIRST SOURCE')
  const child = await page.evaluate(() => window.documentEmbeddingFixture.child())
  assert.equal(child.activeSheetId, await page.evaluate(() => window.documentEmbeddingFixture.ids.activeSheet))
})

test('zoom and partial viewport clipping preserve the complete child workbench dimensions', async () => {
  await load('?mode=snapshot'); await expect(inline().getByRole('gridcell')).toContainText('ACTIVE SOURCE')
  const [frame] = await page.evaluate(() => window.documentEmbeddingFixture.frames())
  await page.evaluate(() => { window.documentEmbeddingFixture.setZoom(1.25); window.documentEmbeddingFixture.scrollToEmbedding(0, 80) })
  await expect.poll(() => inline().locator('.document-embedding-child').evaluate(element => getComputedStyle(element).transform)).toBe('matrix(1.25, 0, 0, 1.25, 0, 0)')
  const box = await inline().boundingBox(), projection = await page.evaluate(() => window.documentEmbeddingFixture.entries()[0])
  near(box.width, projection.clip.width); near(box.height, projection.clip.height)
  assert.equal(projection.content.width, frame.rectangle.width); assert.equal(projection.content.height, frame.rectangle.height)
  assert.ok(projection.clip.height < frame.rectangle.height * projection.scale)
  assert.equal((await parentHistory()).undo, 0)
})

test('child Canvas editing, Ctrl+Z and Ctrl+Y stay in child history and sync to an independent service client', async () => {
  await load('?target=active'); const canvas = inline().getByRole('grid')
  await expect(canvas).toBeVisible(); await canvas.focus(); await canvas.press('F2')
  const input = inline().locator('.canvas-cell-input input, .canvas-cell-input textarea')
  await expect(input).toBeVisible(); await input.fill('LIVE EDIT'); await input.press('Enter')
  await expect.poll(childText).toBe('LIVE EDIT'); assert.equal((await childHistory()).undo, 1); assert.equal((await parentHistory()).undo, 0)
  await canvas.press('Control+z'); await expect.poll(childText).toBe('ACTIVE SOURCE')
  assert.equal((await parentHistory()).undo, 0)
  await canvas.press('Control+y'); await expect.poll(childText).toBe('LIVE EDIT')
  await page.evaluate(() => window.documentEmbeddingFixture.flushChild())
  assert.equal(await page.evaluate(() => window.documentEmbeddingFixture.peerValue()), 'LIVE EDIT')
})

test('a nested Docs workbench retains its own hyperlink shortcut and parent history remains unchanged', async () => {
  await load('?child-doc'); const input = inline().getByRole('textbox', { name: '文档文字输入', exact: true })
  await clickChildText(); await input.press('Control+a'); await input.press('Control+k')
  await expect(page.getByRole('dialog', { name: '插入链接', exact: true })).toBeVisible().catch(async error => {
    console.log('Nested Docs diagnostic:', await page.evaluate(() => window.documentEmbeddingFixture.diagnose())); throw error
  })
  await page.keyboard.press('Escape'); await expect(input).toBeFocused()
  assert.equal((await parentHistory()).undo, 0)
  await clickChildText(5); await input.press('End'); await input.press('X'); await expect.poll(childText).toBe('Child textX')
  assert.equal((await childHistory()).undo, 1); assert.equal((await parentHistory()).undo, 0)
})

for (const [label, transform] of [['parent zoom', ''], ['parent rotation and shear', 'rotate(5deg) skewX(7deg)']]) {
  test('a nested Docs caret remains exact under ' + label, async () => {
    await load('?child-doc')
    await page.evaluate(transform => {
      window.documentEmbeddingFixture.setZoom(1.25)
      window.documentEmbeddingFixture.setParentTransform(transform)
    }, transform)
    await expect.poll(() => inline().locator('.document-embedding-child').evaluate(element => getComputedStyle(element).transform))
      .toBe('matrix(1.25, 0, 0, 1.25, 0, 0)')
    await clickChildText(5)
    const location = await page.evaluate(() => window.documentEmbeddingFixture.childSelected())
    assert.equal(location.kind, 'body')
    assert.equal(location.selection.focus.blockId, 'child-body'); assert.equal(location.selection.focus.offset, 5)
    assert.equal(location.selection.anchor.blockId, 'child-body'); assert.equal(location.selection.anchor.offset, 5)
    assert.equal(location.selection.focus.pageAffinity, 0); assert.equal(location.selection.focus.bidiAffinity, 'leading')
    const input = inline().getByRole('textbox', { name: '文档文字输入', exact: true })
    await input.press('Q'); await expect.poll(childText).toBe('ChildQ text')
    assert.equal((await childHistory()).undo, 1); assert.equal((await parentHistory()).undo, 0)
    await input.press('Control+z'); await expect.poll(childText).toBe('Child text')
    await input.press('Control+y'); await expect.poll(childText).toBe('ChildQ text')
    assert.equal((await parentHistory()).undo, 0)
  })
}

test('parent display zoom and chrome stay independent from the nested Docs Canvas and toolbar', async () => {
  await load('?child-doc'); await page.waitForFunction(() => window.documentEmbeddingFixture.childCanvasReady())
  const before = await page.evaluate(() => window.documentEmbeddingFixture.child())
  await page.evaluate(() => window.documentEmbeddingFixture.setParentDisplay({ zoom: 125 }))
  await expect.poll(() => inline().locator('.document-embedding-child').evaluate(element => getComputedStyle(element).transform))
    .toBe('matrix(1.25, 0, 0, 1.25, 0, 0)')
  const display = await page.evaluate(() => window.documentEmbeddingFixture.displayState())
  assert.equal(display.parent.zoom, 125); assert.equal(display.parentZoom, 125)
  assert.equal(display.childZoom, 100); assert.equal(display.childApiZoom, 1)
  await clickChildText(5)
  const location = await page.evaluate(() => window.documentEmbeddingFixture.childSelected())
  assert.equal(location.selection.focus.blockId, 'child-body'); assert.equal(location.selection.focus.offset, 5)
  await page.evaluate(() => window.documentEmbeddingFixture.setParentDisplay({ chrome: 'canvas-only' }))
  await expect(inline().getByRole('region', { name: '文档功能区', exact: true })).toBeVisible()
  await expect(page.locator('.document-workbench').first().locator(':scope > .document-ribbon')).toHaveCount(0)
  assert.deepEqual(await page.evaluate(() => window.documentEmbeddingFixture.child()), before)
  assert.equal((await parentHistory()).undo, 0); assert.equal((await childHistory()).undo, 0)
  await clickChildText(5)
  await inline().getByRole('textbox', { name: '文档文字输入', exact: true }).press('Q')
  await expect.poll(childText).toBe('ChildQ text')
  assert.equal((await childHistory()).undo, 1); assert.equal((await parentHistory()).undo, 0)
})

test('nested Docs find, replace and print shortcuts act on the child and restore its Canvas focus', async () => {
  await load('?child-doc'); await clickChildText()
  const input = inline().getByRole('textbox', { name: '文档文字输入', exact: true })
  const find = inline().locator('[data-document-search-input]'), replacement = inline().locator('[data-document-replace-input]')
  await input.press('Control+f'); await expect(find).toBeFocused()
  await find.fill('Child'); await find.press('Control+h'); await expect(replacement).toBeVisible(); await expect(find).toBeFocused()
  let state = await page.evaluate(() => window.documentEmbeddingFixture.uiState())
  assert.equal(state.childFind, true); assert.equal(state.parentFind, false)
  await find.press('Escape'); await expect(input).toBeFocused(); await expect(find).toHaveCount(0)
  await input.press('Control+h'); await expect(replacement).toBeVisible(); await expect(find).toBeFocused()
  await replacement.press('Escape'); await expect(input).toBeFocused()
  await input.press('Control+p')
  const dialog = page.getByRole('dialog', { name: '打印文档', exact: true })
  await expect(dialog).toBeVisible()
  state = await page.evaluate(() => window.documentEmbeddingFixture.uiState())
  assert.ok(state.childPrint); assert.equal(state.parentPrint, null)
  await dialog.getByRole('button', { name: /^取\s*消$/u }).click()
  await expect(dialog).not.toBeVisible(); await expect(input).toBeFocused()
  assert.equal((await childHistory()).undo, 0); assert.equal((await parentHistory()).undo, 0)
})

test('nested Docs Ctrl+S flushes real child content once and an independent client reopens it', async () => {
  await load('?child-doc'); await clickChildText()
  const input = inline().getByRole('textbox', { name: '文档文字输入', exact: true })
  await input.press('End'); await input.press('S'); await expect.poll(childText).toBe('Child textS')
  await page.evaluate(() => window.documentEmbeddingFixture.observeChildFlush())
  await input.press('Control+s')
  await expect.poll(() => page.evaluate(() => window.documentEmbeddingFixture.childFlushes())).toEqual({ started: 1, completed: 1 })
  assert.equal(await page.evaluate(() => window.documentEmbeddingFixture.peerDocumentText()), 'Child textS')
  assert.equal((await childHistory()).undo, 1); assert.equal((await parentHistory()).undo, 0)
})

test('leaving the viewport releases the live child and scrolling back creates a new session', async () => {
  await load(); await expect(inline().getByRole('gridcell')).toContainText('FIRST SOURCE')
  await page.evaluate(() => window.documentEmbeddingFixture.scrollAway())
  await expect.poll(sessions).toBe(0); await expect(page.locator('[data-document-embedding]')).toHaveCount(0)
  await page.evaluate(() => window.documentEmbeddingFixture.scrollToEmbedding())
  await expect(inline().getByRole('gridcell')).toContainText('FIRST SOURCE'); await expect.poll(sessions).toBe(1)
})

test('KeepAlive deactivation releases child sessions and reactivation restores a real Canvas', async () => {
  await load(); await expect(inline().getByRole('gridcell')).toContainText('FIRST SOURCE')
  await page.evaluate(() => window.documentEmbeddingFixture.setActive(false)); await expect.poll(sessions).toBe(0)
  await page.evaluate(() => window.documentEmbeddingFixture.setActive(true)); await page.waitForFunction(() => window.documentEmbeddingFixture.ready())
  await page.evaluate(() => window.documentEmbeddingFixture.scrollToEmbedding())
  await expect(inline().getByRole('gridcell')).toContainText('FIRST SOURCE'); assert.equal((await parentHistory()).undo, 0)
})

test('host view revocation closes the child while renewed permission restores the source and session', async () => {
  await load(); await expect(inline().getByRole('gridcell')).toContainText('FIRST SOURCE')
  const before = await page.evaluate(() => window.documentEmbeddingFixture.parent())
  await page.evaluate(() => window.documentEmbeddingFixture.denyView(true)); await expect.poll(sessions).toBe(0)
  await expect(page.locator('[data-document-embedding]')).toHaveCount(0)
  const after = await page.evaluate(() => window.documentEmbeddingFixture.parent())
  assert.deepEqual(after.blocks.find(block => block.id === 'embed-main').metadata, before.blocks.find(block => block.id === 'embed-main').metadata)
  await page.evaluate(() => window.documentEmbeddingFixture.denyView(false))
  await expect(inline().getByRole('gridcell')).toContainText('FIRST SOURCE').catch(async error => {
    console.log('Host permission diagnostic:', JSON.stringify(await page.evaluate(() => window.documentEmbeddingFixture.diagnose()))); throw error
  }); await expect.poll(sessions).toBe(1)
})

test('a deleted service relationship disposes the active child and leaves the stored author anchor intact', async () => {
  await load(); await expect(inline().getByRole('gridcell')).toContainText('FIRST SOURCE')
  await page.evaluate(() => window.documentEmbeddingFixture.removeRelation()); await expect.poll(sessions).toBe(0)
  await expect(inline().getByRole('alert')).toBeVisible()
  assert.ok((await page.evaluate(() => window.documentEmbeddingFixture.parent())).blocks.find(block => block.id === 'embed-main').metadata.officeEmbeddedDocBlock)
})

test('replacing a block source releases its old workbook and opens the new child Docs workbench', async () => {
  await load(); await expect(inline().getByRole('gridcell')).toContainText('FIRST SOURCE')
  await page.evaluate(() => window.documentEmbeddingFixture.replaceSource())
  await expect(inline().getByRole('textbox', { name: '文档文字输入', exact: true })).toBeAttached()
  await expect.poll(childText).toBe('Child text'); await expect.poll(sessions).toBe(1)
  assert.equal((await parentHistory()).undo, 1); assert.equal((await childHistory()).undo, 0)
})

test('portable snapshots reopen in an offline parent with the same model, view and author metadata', async () => {
  await load('?mode=snapshot'); await expect(inline().getByRole('gridcell')).toContainText('ACTIVE SOURCE')
  const before = await page.evaluate(() => window.documentEmbeddingFixture.parent())
  await page.evaluate(() => window.documentEmbeddingFixture.saveAndReopen())
  await page.waitForFunction(() => window.documentEmbeddingFixture.ready())
  await page.evaluate(() => window.documentEmbeddingFixture.scrollToEmbedding())
  await expect(inline().getByRole('gridcell')).toContainText('ACTIVE SOURCE')
  const reopened = await page.evaluate(() => window.documentEmbeddingFixture.parent())
  const actual = reopened.blocks.find(block => block.id === 'embed-main').metadata, expected = before.blocks.find(block => block.id === 'embed-main').metadata
  assert.deepEqual(actual.officeEmbeddedDocBlock, expected.officeEmbeddedDocBlock)
  assert.deepEqual(actual.officeEmbeddedDocLayout, expected.officeEmbeddedDocLayout)
  assert.equal((await parentHistory()).undo, 0)
})

test('the inline Ant toolbar follows dark theme and returning to the parent restores the parent input focus', async () => {
  await load('?mode=snapshot'); await expect(inline().getByRole('gridcell')).toContainText('ACTIVE SOURCE')
  const before = await inline().locator('.document-embedding-child').evaluate(element => getComputedStyle(element).backgroundColor)
  await page.evaluate(() => window.documentEmbeddingFixture.setDark(true))
  await expect.poll(() => inline().locator('.document-embedding-child').evaluate(element => getComputedStyle(element).backgroundColor)).not.toBe(before)
  await inline().getByRole('button', { name: '返回文档', exact: true }).click()
  await expect(page.locator('textarea.document-input-bridge').first()).toBeFocused()
  assert.equal((await parentHistory()).undo, 0)

})

test('a footnote embeds the same snapshot Canvas using its auxiliary block address', async () => {
  await load('?scenario=note&mode=snapshot'); await expect(inline().getByRole('gridcell')).toContainText('ACTIVE SOURCE')
  const [frame] = await page.evaluate(() => window.documentEmbeddingFixture.frames())
  assert.equal(frame.host.kind, 'note'); assert.equal(frame.host.noteKind, 'footnote'); assert.equal(frame.rectangle.height, 300)
  assert.equal((await parentHistory()).undo, 0)
})

test('a parent composition makes the child inert and blocks focus theft until composition ends', async () => {
  await load('?mode=snapshot'); await expect(inline().getByRole('gridcell')).toContainText('ACTIVE SOURCE')
  await page.evaluate(() => window.documentEmbeddingFixture.selectParent())
  const input = page.locator('textarea.document-input-bridge').first(); await input.focus()
  await input.evaluate(element => element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' })))
  await expect(inline().locator('.document-embedding-child')).toHaveAttribute('inert', '')
  const box = await inline().boundingBox(); await page.mouse.click(box.x + box.width / 2, box.y + 15)
  await expect(input).toBeFocused()
  await input.evaluate(element => element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '' })))
  await expect(inline().locator('.document-embedding-child')).not.toHaveAttribute('inert', '')
  assert.equal((await parentHistory()).undo, 0)
})

test('moving the parent flow keeps the live child editor and its content history', async () => {
  await load('?target=active')
  await page.waitForFunction(() => !!document.querySelector('[data-document-embedding] [role="grid"]'))
  const canvas = inline().getByRole('grid')
  await expect(canvas).toBeVisible(); await canvas.focus(); await canvas.press('F2')
  const input = inline().locator('.canvas-cell-input input, .canvas-cell-input textarea')
  await input.fill('CHILD HISTORY'); await input.press('Enter'); await expect.poll(childText).toBe('CHILD HISTORY')
  const [before] = await page.evaluate(() => window.documentEmbeddingFixture.frames())
  assert.equal((await childHistory()).undo, 1)
  const preparation = await page.evaluate(() => window.documentEmbeddingFixture.parentLayoutState().preparationOwner)
  assert.ok(preparation)
  await page.evaluate(() => window.documentEmbeddingFixture.moveParent())
  assert.equal(await page.evaluate(() => window.documentEmbeddingFixture.parentLayoutState().preparationOwner), preparation)
  try { await expect.poll(async () => (await page.evaluate(() => window.documentEmbeddingFixture.frames()))[0]?.rectangle.y).not.toBe(before.rectangle.y) }
  catch (error) { throw new Error(error.message + '\nParent flow: ' + JSON.stringify(await page.evaluate(() => ({
    block: window.documentEmbeddingFixture.parent().blocks[0], frames: window.documentEmbeddingFixture.frames(),
    history: window.documentEmbeddingFixture.parentHistory(), layout: window.documentEmbeddingFixture.parentLayoutState(),
  })))) }
  const [after] = await page.evaluate(() => window.documentEmbeddingFixture.frames())
  assert.equal(after.key, before.key); await expect.poll(sessions).toBe(1)
  assert.equal((await childHistory()).undo, 1); assert.equal((await parentHistory()).undo, 1)
  await canvas.press('Control+z'); await expect.poll(childText).toBe('ACTIVE SOURCE')
  assert.equal((await parentHistory()).undo, 1)
})

test('Canvas completion events bubble from each viewport with a raster that can be mirrored immediately', async () => {
  await load('?child-doc')
  await page.waitForFunction(() => window.documentEmbeddingFixture.childCanvasReady())
  const paints = () => page.evaluate(() => window.documentEmbeddingFixture.canvasPaints())
  await expect.poll(async () => (await paints()).parent.count).toBeGreaterThan(0)
  await expect.poll(async () => (await paints()).child.count).toBeGreaterThan(0)
  const before = await paints()
  for (const owner of ['parent', 'child']) {
    assert.ok(before[owner].width > 0 && before[owner].height > 0)
    assert.ok(before[owner].background, 'Each Docs viewport must inherit the shared theme background')
    assert.deepEqual(before[owner].pixel, before[owner].expectedPixel)
  }
  await page.evaluate(() => window.documentEmbeddingFixture.setZoom(1.25))
  await expect.poll(async () => (await paints()).parent.count).toBeGreaterThan(before.parent.count)
  assert.equal((await parentHistory()).undo, 0); assert.equal((await childHistory()).undo, 0)
})
