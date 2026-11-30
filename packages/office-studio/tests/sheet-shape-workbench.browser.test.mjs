// Deferred real Workbench/Ant/Canvas2D drafts. No Vite server or browser was launched.
// Synthetic composition events here do not claim Windows native IME acceptance.
import assert from 'node:assert/strict'
import { resolve } from 'node:path'
import { beforeAll, beforeEach, afterEach, afterAll, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import { createServer } from 'vite'
import { json, sheetShapeWorkbook } from './fixtures/sheet-shape-model-fixture.mjs'

let server, browser, context, page, url
const failures = []
beforeAll(async () => {
  server = await createServer({ configFile: resolve(process.cwd(), 'vite.config.ts'), root: process.cwd(),
    cacheDir: 'node_modules/.vite-drawing/sheet-shape-workbench',
    server: { host: '127.0.0.1', port: 0, watch: null, hmr: false }, logLevel: 'error' })
  await server.listen(); const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('No fixture port allocated')
  url = `http://127.0.0.1:${address.port}/packages/office-studio/tests/fixtures/sheet-drawing-workbench.html`
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
beforeEach(async () => {
  failures.length = 0; context = await browser.newContext({ viewport: { width: 1600, height: 1000 } }); page = await context.newPage()
  page.on('pageerror', error => failures.push(error.message))
  await page.addInitScript(() => Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined }))
  await page.goto(url); await page.waitForFunction(() => window.sheetDrawingFixture)
  await page.evaluate(model => window.sheetDrawingFixture.mount({ model, currentUserId: 'editor' }), json(sheetShapeWorkbook()))
}, 60_000)
afterEach(async () => { try { await page?.evaluate(() => window.sheetDrawingFixture.dispose()); assert.deepEqual(failures, []) } finally { await context?.close() } })
afterAll(async () => { await browser?.close(); await server?.close() })
const state = () => page.evaluate(() => window.sheetDrawingFixture.state())
const confirm = () => page.getByRole('dialog').getByRole('button', { name: /^(确定|确 定|OK)$/ })
async function clickShape(id, twice = false) {
  const point = await page.evaluate(id => window.sheetDrawingFixture.point('shape', id, { x: .6, y: .6 }), id)
  await page.mouse.click(point.x, point.y, { clickCount: twice ? 2 : 1 })
}

test('double-clicking a different shape edits the hit owner and commits one history entry with undo/reopen', async () => {
  await clickShape('first'); const before = await state()
  await clickShape('second', true)
  const input = page.getByRole('textbox', { name: '形状文字', exact: true }); await expect(input).toHaveValue('Second text')
  await input.fill('第二个形状😀'); await confirm().click()
  await page.waitForFunction(count => window.sheetDrawingFixture.state().history.undo === count + 1, before.history.undo)
  const after = await state(); assert.equal(after.model.sheets[0].shapes.find(shape => shape.id === 'first').shapeData.text.text, 'First text')
  assert.equal(after.model.sheets[0].shapes.find(shape => shape.id === 'second').shapeData.text.text, '第二个形状😀')
  await page.evaluate(() => window.sheetDrawingFixture.undo()); assert.deepEqual((await state()).model, before.model)
  await page.evaluate(() => window.sheetDrawingFixture.redo()); await page.evaluate(() => window.sheetDrawingFixture.reopen())
  assert.deepEqual((await state()).model, { ...after.model, modified: false })
})

test('Ant placement control infers real cell markers after moving to a nonzero row and column', async () => {
  await page.evaluate(() => window.sheetDrawingFixture.transform([{ kind: 'shape', id: 'first' }], { a: 1, b: 0, c: 0, d: 1, e: 160, f: 40 }))
  await clickShape('first')
  await page.getByRole('toolbar', { name: '绘图组合工具', exact: true }).getByRole('button', { name: '形状格式', exact: true }).click()
  await page.getByRole('tab', { name: '大小与属性', exact: true }).click()
  const placement = page.getByRole('combobox', { name: '放置方式', exact: true })
  await placement.click(); await page.locator('.ant-select-dropdown:visible .ant-select-item-option').filter({ hasText: '随单元格移动并缩放' }).click()
  await page.waitForFunction(() => window.sheetDrawingFixture.state().model.sheets[0].shapes.find(shape => shape.id === 'first').placement?.kind === 'both')
  const shape = (await state()).model.sheets[0].shapes.find(shape => shape.id === 'first')
  assert.ok(shape.placement.from.row > 0); assert.ok(shape.placement.from.column > 0)
  assert.ok(shape.placement.to.row > shape.placement.from.row); assert.ok(shape.placement.to.column > shape.placement.from.column)
})

test('composition blocks modal submission and Escape until the existing text draft is committed', async () => {
  await clickShape('first', true); const input = page.getByRole('textbox', { name: '形状文字', exact: true }), before = await state()
  await input.dispatchEvent('compositionstart', { data: '中' }); await input.fill('中文组合输入')
  await page.keyboard.press('Control+Enter'); await page.keyboard.press('Escape')
  await expect(input).toBeVisible(); assert.deepEqual((await state()).model, before.model)
  await input.dispatchEvent('compositionend', { data: '中文组合输入' }); await confirm().click()
  await expect(input).toHaveCount(0)
  assert.equal((await state()).model.sheets[0].shapes.find(shape => shape.id === 'first').shapeData.text.text, '中文组合输入')
})
