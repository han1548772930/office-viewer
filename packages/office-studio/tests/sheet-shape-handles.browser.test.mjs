// Deferred Canvas/Ant/actual command/history increment. No browser, server or screenshot ran.
import assert from 'node:assert/strict'
import { resolve } from 'node:path'
import { beforeAll, beforeEach, afterEach, afterAll, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import { createServer } from 'vite'
import { json, sheetShapeWorkbook } from './fixtures/sheet-shape-model-fixture.mjs'

let server, browser, context, page, url
const failures = []
beforeAll(async () => {
  server = await createServer({ configFile: resolve(process.cwd(), 'vite.config.ts'), root: process.cwd(), server: { host: '127.0.0.1', port: 0 }, logLevel: 'error' })
  await server.listen(); const address = server.httpServer.address(); if (!address || typeof address === 'string') throw new Error('No fixture port allocated')
  url = `http://127.0.0.1:${address.port}/packages/office-studio/tests/fixtures/sheet-drawing-workbench.html`; browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
beforeEach(async () => {
  failures.length = 0; context = await browser.newContext({ viewport: { width: 1600, height: 1000 } }); page = await context.newPage(); page.on('pageerror', reason => failures.push(reason.message))
  await page.addInitScript(() => Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined })); await page.goto(url); await page.waitForFunction(() => window.sheetDrawingFixture)
  await page.evaluate(model => window.sheetDrawingFixture.mount({ model, currentUserId: 'editor' }), json(sheetShapeWorkbook()))
}, 60_000)
afterEach(async () => { try { await page?.evaluate(() => window.sheetDrawingFixture.dispose()); assert.deepEqual(failures, []) } finally { await context?.close() } })
afterAll(async () => { await browser?.close(); await server?.close() })
const state = () => page.evaluate(() => window.sheetDrawingFixture.state())
const select = id => page.evaluate(id => window.sheetDrawingFixture.select([{ kind: 'shape', id }]), id)
async function controlPoint(id, controlId) {
  return page.evaluate(async ({ id, controlId }) => {
    const { shapeEditControls, shapeEditHandleId } = await import('/packages/office-studio/src/features/sheet-shapes/shape-edit-handles.ts'), state = window.sheetDrawingFixture.state(),
      shapes = state.model.sheets[0].shapes.map(shape => ({ ...shape, geometry: state.scene.objects.find(owner => owner.ref.kind === 'shape' && owner.ref.id === shape.id).geometry })), shape = shapes.find(shape => shape.id === id),
      control = shapeEditControls(shape, { shapes }).find(control => shapeEditHandleId(control.handle) === controlId)
    return window.sheetDrawingFixture.point('shape', id, { x: control.local.x / shape.geometry.width, y: control.local.y / shape.geometry.height })
  }, { id, controlId })
}

test('Canvas adjustment preview is transient; pointerup commits once and undo/redo/reopen keep the guide', async () => {
  await select('first'); const before = await state(), point = await controlPoint('first', 'adjust:0')
  await page.mouse.move(point.x, point.y); await page.mouse.down(); await page.mouse.move(point.x + 20, point.y, { steps: 6 })
  assert.deepEqual((await state()).model, before.model); assert.equal((await state()).history.undo, before.history.undo)
  await page.mouse.up(); await page.waitForFunction(count => window.sheetDrawingFixture.state().history.undo === count + 1, before.history.undo)
  const after = await state(); assert.ok(after.model.sheets[0].shapes[0].source.adjustments.adj > 16667)
  await page.evaluate(() => window.sheetDrawingFixture.undo()); assert.deepEqual((await state()).model, before.model)
  await page.evaluate(() => window.sheetDrawingFixture.redo()); await page.evaluate(() => window.sheetDrawingFixture.reopen()); assert.deepEqual((await state()).model, after.model)
})

test('dragging a connector endpoint snaps to a real target site and preserves the opposite binding', async () => {
  await select('connector'); const before = await state(), point = await controlPoint('connector', 'endpoint:start'), target = await page.evaluate(async () => {
    const { resolveSheetShapeConnection } = await import('/packages/office-studio/src/features/sheet-shapes/sheet-shape-connectors.ts'), state = window.sheetDrawingFixture.state(), shapes = state.model.sheets[0].shapes,
      shape = shapes.find(shape => shape.id === 'second'), site = resolveSheetShapeConnection(shape, 1, { shapes })
    return window.sheetDrawingFixture.point('shape', 'second', { x: (site.x - shape.geometry.matrix.e) / shape.geometry.width, y: (site.y - shape.geometry.matrix.f) / shape.geometry.height })
  })
  await page.mouse.move(point.x, point.y); await page.mouse.down(); await page.mouse.move(target.x, target.y, { steps: 8 }); await page.mouse.up()
  await page.waitForFunction(count => window.sheetDrawingFixture.state().history.undo === count + 1, before.history.undo)
  const connector = (await state()).model.sheets[0].shapes.find(shape => shape.id === 'connector').shapeData.connector
  assert.equal(connector.start.shapeId, 'second'); assert.equal(connector.start.connectionIndex, 1); assert.deepEqual(connector.end, before.model.sheets[0].shapes[2].shapeData.connector.end)
})

test('Escape cancels a native captured handle drag and a late pointerup leaves history untouched', async () => {
  await select('first'); const before = await state(), point = await controlPoint('first', 'adjust:0')
  await page.mouse.move(point.x, point.y); await page.mouse.down(); await page.mouse.move(point.x + 25, point.y, { steps: 5 }); await page.keyboard.press('Escape'); await page.mouse.up()
  assert.deepEqual((await state()).model, before.model); assert.deepEqual((await state()).history, before.history)
})

test('Tab/held arrows edit the Canvas adjustment once and announce the focused control', async () => {
  await select('first'); const grid = page.getByRole('grid', { name: '工作表画布', exact: true }), before = await state(); await grid.focus(); await page.keyboard.press('Tab')
  await expect(page.getByRole('status')).toContainText('形状调整点 1')
  await page.keyboard.down('ArrowRight'); await page.keyboard.down('ArrowRight'); await page.keyboard.down('ArrowRight')
  assert.equal((await state()).history.undo, before.history.undo); await page.keyboard.up('ArrowRight')
  await page.waitForFunction(count => window.sheetDrawingFixture.state().history.undo === count + 1, before.history.undo)
  assert.ok((await state()).model.sheets[0].shapes[0].source.adjustments.adj > 16667)
})
