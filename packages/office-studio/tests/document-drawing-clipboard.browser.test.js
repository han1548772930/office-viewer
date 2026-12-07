import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

const fixturePath = '/__document-drawing-clipboard__'
let server, browser, page, baseURL, errors
beforeAll(async () => {
  const fixture = await readFile(new URL('./fixtures/document-images.html', import.meta.url), 'utf8')
  server = await createServer({ configFile: false, optimizeDeps: { entries: ['packages/office-studio/tests/fixtures/document-images.html'], include: ['vue', 'pinia', 'antdv-next'] }, cacheDir: 'node_modules/.vite-docs/' + fixturePath.slice(1), root: process.cwd(), plugins: [vue(), { name: 'document-drawing-clipboard', configureServer(vite) {
    vite.middlewares.use(fixturePath, async (_request, response, next) => {
      try { response.setHeader('Content-Type', 'text/html; charset=utf-8'); response.end(await vite.transformIndexHtml(fixturePath, fixture)) } catch (error) { next(error) }
    })
  } }], server: { host: '127.0.0.1', port: 0, hmr: false, watch: null }, logLevel: 'error' })
  await server.listen(); const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('Missing fixture server')
  baseURL = 'http://127.0.0.1:' + address.port + fixturePath
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => {
  errors = []; page = await browser.newPage({ viewport: { width: 1440, height: 960 } })
  page.on('pageerror', error => errors.push(error.message))
}, 120_000)

afterEach(async () => { await page?.close(); assert.deepEqual(errors, []) })
const input = () => page.getByRole('textbox', { name: '文档文字输入', exact: true })
const model = () => page.evaluate(() => window.documentImageFixture.snapshot())
async function clickDrawing(kind, id, additive = false) {
  const point = await page.evaluate(({ kind, id }) => window.documentImageFixture.drawingPoint(kind, id), { kind, id })
  if (additive) await page.keyboard.down('Control')
  try { await page.mouse.click(point.x, point.y) } finally { if (additive) await page.keyboard.up('Control') }
}

test('the Draw tab creates and erases one editable stroke per pointer gesture', async () => {
  await page.goto(baseURL + '?drawings&ribbon=classic', { waitUntil: 'domcontentloaded' })
  await page.waitForFunction(() => window.documentImageFixture?.ready())
  await page.getByRole('tab', { name: '绘图', exact: true }).click()
  await page.getByRole('button', { name: '笔', exact: true }).first().click()
  const viewport = await page.getByRole('region', { name: '文档画布编辑区' }).boundingBox()
  assert.ok(viewport)
  const left = viewport.x + viewport.width / 2, top = viewport.y + 180
  const history = await page.evaluate(() => window.documentImageFixture.history())
  await page.mouse.move(left, top); await page.mouse.down()
  await page.mouse.move(left + 95, top + 42, { steps: 12 }); await page.mouse.up()
  const ink = async () => (await model()).shapes.filter(shape => shape.source.kind === 'custom'
    && shape.source.geometry.guides.some(guide => guide.name === 'OfficeStudioFreehand'))
  await expect.poll(async () => (await ink()).length).toBe(1)
  assert.equal((await ink())[0].placement.positionV.relativeFrom, 0)
  assert.equal((await page.evaluate(() => window.documentImageFixture.history())).undo, history.undo + 1)
  await page.waitForFunction(() => window.documentImageFixture?.ready())
  await page.getByRole('button', { name: '橡皮擦', exact: true }).click()
  await page.mouse.move(left + 25, top - 20); await page.mouse.down()
  await page.mouse.move(left + 25, top + 35); await page.mouse.up()
  await expect.poll(async () => (await ink()).length).toBe(0)
  assert.equal((await page.evaluate(() => window.documentImageFixture.history())).undo, history.undo + 2)
  await page.evaluate(() => window.documentImageFixture.undo())
  await expect.poll(async () => (await ink()).length).toBe(1)
  await input().press('Escape')
}, 60_000)

test.each([false, true])('real Canvas mixed drawings copy, cut, undo, paste and public reopen preserve editable authors, grouped=%s', async group => {
  await page.goto(baseURL + '?drawings&ribbon=' + (group ? 'grid' : 'classic'), { waitUntil: 'domcontentloaded' })
  await page.waitForFunction(() => window.documentImageFixture?.ready())
  await clickDrawing('shape', 'shape')
  await expect(page.getByRole('tab', { name: '形状格式', exact: true })).toHaveAttribute('aria-selected', 'true')
  await clickDrawing('image', 'image', true); await clickDrawing('chart', 'chart', true)
  await expect.poll(() => page.evaluate(() => window.documentImageFixture.selectedDrawings().length)).toBe(3)
  await expect(input()).toBeFocused()
  if (group) {
    await input().press('Control+g')
    await expect.poll(async () => (await model()).drawingState?.groups.length ?? 0).toBe(1)
    await page.waitForFunction(() => window.documentImageFixture.ready())
    await clickDrawing('group', (await model()).drawingState.groups[0].id)
  }
  const before = await model(), history = await page.evaluate(() => window.documentImageFixture.history())
  const copied = await page.evaluate(() => window.documentImageFixture.clipboard('copy'))
  assert.ok(copied.html.includes('data-office-document-content=')); assert.ok(copied.html.includes('data-office-document-shapes='))
  assert.equal((copied.html.match(/<img\b/g) ?? []).length, 1)
  assert.equal((await page.evaluate(() => window.documentImageFixture.clipboard('cut'))).html, copied.html)
  await expect.poll(async () => [(await model()).shapes.length, (await model()).charts.length, (await page.evaluate(() => window.documentImageFixture.images())).length]).toEqual([0, 0, 0])
  assert.equal((await page.evaluate(() => window.documentImageFixture.history())).undo, history.undo + 1)
  await page.evaluate(() => window.documentImageFixture.undo())
  assert.deepEqual((await model()).charts[0].data, before.charts[0].data)
  await page.evaluate(() => window.documentImageFixture.redo())
  assert.equal((await model()).charts.length, 0)
  await page.evaluate(() => { window.documentImageFixture.undo(); window.documentImageFixture.select('tail', 0) })
  await input().focus()
  await page.evaluate(data => window.documentImageFixture.clipboard('paste', { 'text/plain': data.text, 'text/html': data.html }), copied)
  await expect.poll(async () => [(await model()).shapes.length, (await model()).charts.length, (await page.evaluate(() => window.documentImageFixture.images())).length]).toEqual([2, 2, 2])
  const pasted = await model(), shape = pasted.shapes.find(shape => shape.id !== 'shape'), chart = pasted.charts.find(chart => chart.id !== 'chart')
  assert.deepEqual(shape.geometry, before.shapes[0].geometry); assert.deepEqual(chart.data, before.charts[0].data)
  assert.notEqual(shape.placement.anchor.runId, before.shapes[0].placement.anchor.runId)
  assert.notEqual(chart.placement.anchor.runId, before.charts[0].placement.anchor.runId)
  assert.equal(pasted.drawingState?.groups.length ?? 0, group ? 2 : 0)
  await page.evaluate(() => window.documentImageFixture.saveAndReopen()); await page.waitForFunction(() => window.documentImageFixture.ready())
  const reopened = await model()
  assert.deepEqual(reopened.charts.map(chart => chart.id), pasted.charts.map(chart => chart.id))
  assert.deepEqual(reopened.charts.find(value => value.id === chart.id).data, chart.data)
  assert.deepEqual(reopened.shapes.find(value => value.id === shape.id).geometry, shape.geometry)
  assert.equal(reopened.drawingState?.groups.length ?? 0, group ? 2 : 0)
}, 60_000)
