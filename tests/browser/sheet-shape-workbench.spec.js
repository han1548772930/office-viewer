import assert from 'node:assert/strict'
import { fileURLToPath } from 'node:url'
import { test, expect } from '@playwright/test'

const fixturePath=fileURLToPath(new URL('../../packages/office-studio/tests/fixtures/sheet-drawing-workbench.html', import.meta.url))
const url='/@fs/'+fixturePath.replaceAll('\\','/')
let page
const failures=[]
test.use({ viewport:{width:1600,height:1000} })
test.beforeEach(async ({ page: testPage }) => {
  page = testPage
  failures.length = 0;
  page.on('pageerror', error => failures.push(error.message))
  await page.addInitScript(() => Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined }))
  await page.goto(url); await page.waitForFunction(() => window.sheetDrawingFixture)
  await page.evaluate(async () => {
    const { json, sheetShapeWorkbook } = await import('./sheet-shape-model-fixture.js')
    window.sheetDrawingFixture.mount({ model: json(sheetShapeWorkbook()), currentUserId: 'editor' })
  })
})
test.afterEach(async () => { await page.evaluate(() => window.sheetDrawingFixture?.dispose()); assert.deepEqual(failures, []) })
const state = () => page.evaluate(() => window.sheetDrawingFixture.state())
const confirm = () => page.getByRole('dialog').getByRole('button', { name: /^(确定|确 定|OK)$/ })
async function clickShape(id, twice = false) {
  const point = await page.evaluate(id => window.sheetDrawingFixture.point('shape', id, { x: .6, y: .6 }), id)
  await page.mouse.click(point.x, point.y, { clickCount: twice ? 2 : 1 })
}

test('Draw tab commits a pen stroke, erases only the whole stroke, and restores it on undo', async () => {
  await page.getByRole('tab', { name: '绘图', exact: true }).click()
  const pen = page.getByRole('button', { name: '笔', exact: true })
  await pen.click()
  await expect(pen).toHaveAttribute('aria-pressed', 'true')
  const canvas = page.getByRole('grid', { name: '工作表画布', exact: true })
  const bounds = await canvas.boundingBox(), before = await state(), start = { x: bounds.x + 350, y: bounds.y + 290 }
  await page.mouse.move(start.x, start.y)
  await page.mouse.down()
  await page.mouse.move(start.x + 90, start.y + 45, { steps: 9 })
  await page.mouse.up()
  await page.waitForFunction(count => window.sheetDrawingFixture.state().history.undo === count + 1, before.history.undo)
  const written = await state()
  const stroke = written.model.sheets[0].shapes.find(shape => shape.source.kind === 'custom'
    && shape.source.geometry.guides.some(guide => guide.name === 'OfficeStudioFreehand'))
  assert.ok(stroke)
  await page.getByRole('button', { name: '橡皮擦', exact: true }).click()
  await page.mouse.click(start.x + 45, start.y + 22.5)
  await page.waitForFunction(count => window.sheetDrawingFixture.state().history.undo === count + 2, before.history.undo)
  assert.deepEqual((await state()).model.sheets[0].shapes.map(shape => shape.id), before.model.sheets[0].shapes.map(shape => shape.id))
  await page.evaluate(() => window.sheetDrawingFixture.undo())
  assert.ok((await state()).model.sheets[0].shapes.some(shape => shape.id === stroke.id))
  await page.keyboard.press('Escape')
  await expect(page.getByRole('button', { name: '选择', exact: true })).toHaveAttribute('aria-pressed', 'true')
})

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

test('layer details commit once on Enter, with filtered bulk visibility undoable in one command', async () => {
  await page.getByRole('tab', { name: '插入', exact: true }).click()
  await page.getByRole('button', { name: '图层', exact: true }).click()
  const panel = page.locator('.sheet-layers')
  await panel.getByRole('button', { name: 'First', exact: true }).click()
  const name = panel.getByRole('textbox', { name: '对象名称', exact: true })
  const before = await state()
  await name.fill('  Named object  ')
  assert.equal((await state()).history.undo, before.history.undo)
  await name.press('Enter')
  await expect.poll(async () => (await state()).model.sheets[0].shapes.find(item => item.id === 'first').name).toBe('Named object')
  assert.equal((await state()).history.undo, before.history.undo + 1)
  await panel.getByLabel('搜索对象').fill(' Named object ')
  await expect(panel.locator('.layer-row')).toHaveCount(1)
  await panel.getByRole('button', { name: '全部隐藏' }).click()
  await expect.poll(async () => (await state()).model.sheets[0].shapes.every(item => item.visible === false)).toBe(true)
  assert.equal((await state()).history.undo, before.history.undo + 2)
  await page.evaluate(() => window.sheetDrawingFixture.undo())
  assert.ok((await state()).model.sheets[0].shapes.every(item => item.visible !== false))
})
