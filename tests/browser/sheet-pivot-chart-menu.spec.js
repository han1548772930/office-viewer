// Deferred drafts; uses the shared browser workbench service at final validation.
import assert from 'node:assert/strict'
import { fileURLToPath } from 'node:url'
import { expect, test } from '@playwright/test'

const UI = { insert: 'sheet.command.menu-insert-pivot-chart', selector: 'sheet.operation.open-pivot-table-range-selector-panel',
  panel: 'sheet.operation.open-pivot-chart-panel' }
const ids = { unit: 'pivot-chart-ui-book', source: 'data', host: 'reports', other: 'dashboard', primary: 'ui-primary-report', owned: 'ui-owned-chart' }
const url = '/@fs/' + fileURLToPath(new URL('../../packages/office-studio/tests/fixtures/pivot-chart-ui-workbench.html', import.meta.url)).replaceAll('\\', '/')
test.use({ viewport: { width: 1440, height: 1100 } })
let page
const errors = []
test.beforeEach(async ({ page: next }) => {
  page = next; errors.length = 0; page.on('pageerror', error => errors.push(error.message))
  await page.addInitScript(() => Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined }))
  await page.goto(url); await page.waitForFunction(() => window.pivotChartUIFixture?.state().model.charts.length === 3)
})
test.afterEach(async () => {
  if (test.info().status !== 'passed') {
    const snapshot = await page.evaluate(() => {
      const { commands, model, history, notices } = window.pivotChartUIFixture.state()
      return { history, events: commands.map(event => event.id), notices, chartCount: model.charts.length, ranges: model.pivotTables.map(item => item.outputRange), selection: window.pivotChartUIFixture.state().cellSelections[model.activeSheetId],
        tableCount: model.pivotTables.length, focus: document.activeElement?.outerHTML.slice(0, 110),
        panels: [...document.querySelectorAll('aside, [role="complementary"], [role="dialog"], .sheet-context-panel')].map(node =>
          [node.outerHTML.slice(0, 120), node.offsetWidth, node.offsetHeight, node.textContent.slice(0, 60)]) }
    })
    console.log('panel-state', JSON.stringify(snapshot), errors)
  }
  await page.evaluate(() => window.pivotChartUIFixture?.dispose()); assert.deepEqual(errors, [])
})
const state = () => page.evaluate(() => window.pivotChartUIFixture.state())
const selector = () => page.getByRole('dialog', { name: '插入数据透视表', exact: true })
const sidebar = () => page.getByRole('complementary', { name: '数据透视图', exact: true })
const grid = () => page.getByRole('grid', { name: '工作表画布', exact: true })
const button = id => page.locator(`[data-ribbon-item="${id}"]:visible`).getByRole('button').first()
async function source(variant = 'classic', options = {}) {
  await page.evaluate(({ variant, options }) => window.pivotChartUIFixture.mount({ ...options, existing: false, variant }), { variant, options })
  await page.evaluate(() => window.pivotChartUIFixture.selectSourceRange())
  await page.getByRole('tab', { name: '数据', exact: true }).click()
}
async function openMenu(mode = 'chartOnly') {
  await button('sheet.pivot-chart.insert').click()
  const menu = page.locator('.ribbon-command-menu:visible')
  await expect(menu).toBeVisible()
  await menu.locator(`[data-ribbon-item="sheet.pivot-chart.insert.${mode}"]`).click()
}
async function closeSidebar() { await sidebar().getByRole('button', { name: '关闭', exact: true }).first().click(); await expect(sidebar()).not.toBeVisible() }

for (const variant of ['classic', 'grid']) test(`${variant}: the regular pivot-table button uses the canonical selector and creates a single report without a chart`, async () => {
  await source(variant); const before = await state()
  await button(UI.selector).click(); await expect(selector()).toBeVisible()
  await expect(selector().getByRole('textbox', { name: '数据源范围', exact: true })).toHaveValue("'Data'!D3:H7")
  await selector().getByRole('button', { name: /^确\s*定$/ }).click(); await expect(selector()).not.toBeVisible(); await expect(grid()).toBeFocused()
  const after = await state(), pivot = after.model.pivotTables[0]
  assert.equal(after.model.pivotTables.length, 1); assert.equal(after.model.charts.length, 0)
  assert.equal(after.model.sheets.length, before.model.sheets.length + 1); assert.equal(after.model.activeSheetId, pivot.anchor.subUnitId)
  assert.equal(after.history.undo, before.history.undo + 1); assert.equal(after.commands.filter(event => event.id === UI.selector).length, 1)
  assert.equal(after.commands.filter(event => event.id === UI.insert || event.id === UI.panel).length, 0)
  await page.evaluate(() => window.pivotChartUIFixture.undo()); assert.equal((await state()).model.pivotTables.length, 0)
  await page.evaluate(() => window.pivotChartUIFixture.redo()); await page.evaluate(() => window.pivotChartUIFixture.reopen())
  assert.equal((await state()).model.pivotTables[0].id, pivot.id); assert.equal((await state()).model.charts.length, 0)
})

test('cell and column context commands open the pivot selector with their clicked source', async () => {
  await source()
  const address = page.getByRole('textbox', { name: '名称框', exact: true })
  await address.fill('J10'); await address.press('Enter')
  const before = await state(), point = await page.evaluate(() => window.pivotChartUIFixture.cellPoint(2, 3))
  const gridPosition = await grid().boundingBox()
  assert.ok(gridPosition)
  await expect(address).toHaveValue('J10')
  for (const [y, reference] of [[point.y, "'Data'!D3:H7"], [gridPosition.y + 8, "'Data'!D1:D120"]]) {
    await page.mouse.click(point.x, y, { button: 'right' })
    const selected = await state(), addressAtOpen = await address.inputValue()
    assert.equal(selected.cellSelections[ids.source].primary.column, 3)
    await page.locator('.sheet-context-menu:visible').getByRole('menuitem', { name: '数据透视表', exact: true }).click()
    await expect(selector()).toBeVisible()
    await expect(selector().getByRole('textbox', { name: '数据源范围', exact: true })).toHaveValue(reference)
    await selector().getByRole('button', { name: /^取\s*消$/ }).click()
    await expect(selector()).not.toBeVisible(); await expect(grid()).toBeFocused()
    await expect(address).toHaveValue(addressAtOpen)
    assert.deepEqual((await state()).cellSelections, selected.cellSelections)
  }
  const after = await state()
  assert.deepEqual(after.model, before.model)
  assert.equal(after.history.undo, before.history.undo)
})

for (const variant of ['classic', 'grid']) test(`${variant}: chart-only menu publishes the real chart before opening a 360px side panel and narrows Canvas`, async () => {
  await source(variant); const before = await state(), frame = await page.locator('.sheet-canvas-stack').boundingBox()
  await openMenu(); await expect(selector()).not.toBeVisible(); await expect(sidebar()).toBeVisible()
  await page.waitForFunction(count => window.pivotChartUIFixture.state().history.undo === count, before.history.undo + 1)
  const after = await state(), chart = after.model.charts[0], side = await sidebar().boundingBox(), canvas = await page.locator('.sheet-canvas-stack').boundingBox()
  assert.equal(after.model.charts.length, 1); assert.ok(chart.ownedPivot); assert.equal(chart.pivotTableId, undefined); assert.equal(chart.sheetId, ids.source)
  assert.equal(after.model.pivotTables.length, 0); assert.deepEqual(chart.size, { width: 468, height: 369 }); assert.equal(chart.legend.position, 'right')
  assert.ok(Math.abs(side.width - 360) <= 2); assert.ok(frame.width - canvas.width >= 350 && frame.width - canvas.width <= 380)
  assert.equal(after.commands.filter(event => event.id === UI.insert).length, 1); assert.equal(after.commands.filter(event => event.id === UI.panel).length, 1)
  await page.evaluate(() => window.pivotChartUIFixture.appearance(true, 'grid')); await expect(sidebar()).toBeVisible()
  await closeSidebar(); await expect(grid()).toBeFocused()
  await page.evaluate(() => window.pivotChartUIFixture.undo()); assert.equal((await state()).model.charts.length, 0)
  await page.evaluate(() => window.pivotChartUIFixture.redo()); await page.evaluate(() => window.pivotChartUIFixture.reopen())
  assert.equal((await state()).model.charts[0].ownedPivot.id, chart.ownedPivot.id)
})

for (const variant of ['classic', 'grid']) test(`${variant}: table-and-chart uses the default new sheet and two real undo entries`, async () => {
  await source(variant); const before = await state(); await openMenu('withPivotTable'); await expect(selector()).toBeVisible()
  await expect(selector().getByRole('textbox', { name: '数据源范围', exact: true })).toHaveValue("'Data'!D3:H7")
  await expect(selector().getByRole('radio', { name: '新工作表', exact: true })).toBeChecked()
  const confirm = selector().getByRole('button', { name: /^确\s*定$/ }); await expect(confirm).toBeEnabled(); await confirm.click()
  await expect(selector()).not.toBeVisible(); await expect(sidebar()).toBeVisible()
  await page.waitForFunction(count => window.pivotChartUIFixture.state().history.undo === count, before.history.undo + 2)
  const after = await state(), pivot = after.model.pivotTables[0], chart = after.model.charts[0]
  assert.equal(after.model.sheets.length, before.model.sheets.length + 1); assert.equal(after.model.activeSheetId, pivot.anchor.subUnitId)
  assert.equal(chart.sheetId, pivot.anchor.subUnitId); assert.equal(chart.pivotTableId, pivot.id); assert.equal(chart.ownedPivot, undefined)
  assert.equal(after.model.sheets.find(sheet => sheet.id === pivot.anchor.subUnitId).name, '工作表')
  assert.deepEqual(after.model.sheets.find(sheet => sheet.id === ids.source).cells, before.model.sheets.find(sheet => sheet.id === ids.source).cells)
  await closeSidebar(); await page.evaluate(() => window.pivotChartUIFixture.undo()); assert.equal((await state()).model.charts.length, 0)
  assert.equal((await state()).model.pivotTables.length, 1)
  await page.evaluate(() => window.pivotChartUIFixture.undo()); assert.equal((await state()).model.pivotTables.length, 0)
  await page.evaluate(() => window.pivotChartUIFixture.redo()); await page.evaluate(() => window.pivotChartUIFixture.redo())
  await page.evaluate(() => window.pivotChartUIFixture.reopen()); assert.equal((await state()).model.charts[0].pivotTableId, pivot.id)
})

test('existing report primary selection shows the single canonical button and creates no duplicate report', async () => {
  await page.evaluate(() => window.pivotChartUIFixture.selectPivotTableCell()); await page.getByRole('tab', { name: '数据', exact: true }).click()
  const before = await state(); await expect(button(UI.insert)).toBeEnabled(); await expect(button('sheet.pivot-chart.insert')).toHaveCount(0)
  await button(UI.insert).click(); await expect(sidebar()).toBeVisible(); await expect(selector()).not.toBeVisible()
  const after = await state(), chart = after.model.charts.at(-1)
  assert.equal(chart.pivotTableId, ids.primary); assert.equal(chart.sheetId, ids.host)
  assert.equal(after.model.pivotTables.length, before.model.pivotTables.length); assert.equal(after.model.sheets.length, before.model.sheets.length)
  assert.equal(after.history.undo, before.history.undo + 1)
})

test('cancel preserves the cross-sheet destination draft and Escape returns focus without content history', async () => {
  await source(); const before = await state(); await openMenu('withPivotTable'); await expect(selector()).toBeVisible()
  await selector().getByRole('radio', { name: '现有工作表', exact: true }).check()
  const position = selector().getByRole('textbox', { name: '透视表放置位置', exact: true })
  await position.fill("'Reports'!B10"); await selector().getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(selector()).not.toBeVisible(); await expect(grid()).toBeFocused()
  assert.deepEqual((await state()).model, before.model); assert.equal((await state()).history.undo, before.history.undo)
  await openMenu('withPivotTable'); await expect(selector().getByRole('radio', { name: '现有工作表', exact: true })).toBeChecked()
  await expect(selector().getByRole('textbox', { name: '透视表放置位置', exact: true })).toHaveValue("'Reports'!B10")
  await page.keyboard.press('Escape'); await expect(selector()).not.toBeVisible(); await expect(grid()).toBeFocused()
  assert.equal((await state()).history.undo, before.history.undo)
})

test('overlapping placement keeps the draft and accepting a corrected cross-sheet target hosts the chart there', async () => {
  await source(); await openMenu('withPivotTable'); await selector().getByRole('radio', { name: '现有工作表', exact: true }).check()
  const position = selector().getByRole('textbox', { name: '透视表放置位置', exact: true }), confirm = selector().getByRole('button', { name: /^确\s*定$/ })
  await position.fill("'Data'!D3"); await expect(confirm).toBeDisabled(); await expect(selector().getByRole('alert')).toContainText('重叠')
  await expect(position).toHaveValue("'Data'!D3"); await position.fill("'Reports'!B10"); await expect(confirm).toBeEnabled(); await confirm.click()
  await expect(sidebar()).toBeVisible(); const after = await state()
  assert.equal(after.model.activeSheetId, ids.host); assert.equal(after.model.charts[0].sheetId, ids.host)
  assert.deepEqual(after.model.pivotTables[0].anchor, { unitId: ids.unit, subUnitId: ids.host, row: 9, col: 1 })
})

test('synthetic IME blocks confirm, close and Escape until composition ends and repeated confirm publishes once', async () => {
  await source(); await openMenu('withPivotTable'); const input = selector().getByRole('textbox', { name: '数据源范围', exact: true })
  await input.focus(); await input.evaluate(node => node.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' })))
  const confirm = selector().getByRole('button', { name: /^确\s*定$/ }); await expect(confirm).toBeDisabled()
  await expect(selector().getByRole('button', { name: /^取\s*消$/ })).toBeDisabled(); await page.keyboard.press('Escape'); await expect(selector()).toBeVisible()
  await input.evaluate(node => node.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: node.value })))
  await expect(confirm).toBeEnabled(); const captured = await confirm.elementHandle()
  try { await input.press('Enter'); await captured.dispatchEvent('click') } finally { await captured.dispose() }
  await expect(sidebar()).toBeVisible(); const after = await state()
  assert.equal(after.model.pivotTables.length, 1); assert.equal(after.model.charts.length, 1); assert.equal(after.history.undo, 2)
})

test('the unmasked range dialog title drags by pointer displacement', async () => {
  await source(); await openMenu('withPivotTable'); const title = selector().locator('.sheet-pivot-table-insert-title')
  await expect.poll(async () => (await selector().boundingBox())?.width).toBeCloseTo(400, 0)
  const surface = selector().locator('.ant-modal-container')
  const before = await surface.boundingBox(), point = await title.boundingBox()
  await page.mouse.move(point.x + 20, point.y + point.height / 2); await page.mouse.down()
  await page.mouse.move(point.x + 52, point.y + point.height / 2 + 24); await page.mouse.up()
  const after = await surface.boundingBox(); assert.ok(Math.abs(after.x - before.x - 32) <= 2); assert.ok(Math.abs(after.y - before.y - 24) <= 2)
  await selector().getByRole('button', { name: /^取\s*消$/ }).click(); await expect(grid()).toBeFocused()
})

test('canceling the canonical panel command keeps the published chart and history without opening a stale side panel', async () => {
  await source(); await page.evaluate(id => window.pivotChartUIFixture.cancelPivotChartUiOnce(id), UI.panel)
  await openMenu(); await page.waitForFunction(() => window.pivotChartUIFixture.state().model.charts.length === 1)
  await expect(sidebar()).not.toBeVisible(); assert.equal((await state()).history.undo, 1)
  await page.evaluate(() => window.pivotChartUIFixture.undo()); assert.equal((await state()).model.charts.length, 0)
})

async function moveSelector(dx = 440) {
  await expect.poll(async () => (await selector().boundingBox())?.width).toBeCloseTo(400, 0)
  const title = await selector().locator('.sheet-pivot-table-insert-title').boundingBox()
  await page.mouse.move(title.x + 20, title.y + title.height / 2); await page.mouse.down()
  await page.mouse.move(title.x + 20 + dx, title.y + title.height / 2); await page.mouse.up()
}
const cellPoint = (row, column) => page.evaluate(({ row, column }) => window.pivotChartUIFixture.cellPoint(row, column), { row, column })
async function pickCell(row, column) { const point = await cellPoint(row, column); await page.mouse.click(point.x, point.y) }

for (const variant of ['classic', 'grid']) test(`${variant}: Canvas picks source and another-sheet destination while the original selection and navigation stay unchanged`, async () => {
  await source(variant); const before = await state(); await openMenu('withPivotTable'); await moveSelector()
  const input = selector().getByRole('textbox', { name: '数据源范围', exact: true })
  await input.focus(); const start = await cellPoint(2, 3), end = await cellPoint(6, 6)
  await page.mouse.move(start.x, start.y); await page.mouse.down(); await page.mouse.move(end.x, end.y, { steps: 8 })
  await expect(input).toHaveValue("'Data'!D3:G7"); await page.mouse.up()
  await selector().getByRole('radio', { name: '现有工作表', exact: true }).check()
  const target = selector().getByRole('textbox', { name: '透视表放置位置', exact: true })
  await target.focus(); await page.getByRole('tab', { name: 'Reports', exact: true }).click()
  await expect(page.getByRole('tab', { name: 'Reports', exact: true })).toHaveAttribute('aria-selected', 'true')
  await expect(grid()).toHaveAttribute('aria-readonly', 'true'); await pickCell(9, 1)
  await expect(target).toHaveValue("'Reports'!B10")
  const picked = await state()
  assert.deepEqual(picked.model, before.model); assert.deepEqual(picked.cellSelections, before.cellSelections)
  assert.equal(picked.navigationGeneration, before.navigationGeneration); assert.equal(picked.revision, before.revision)
  assert.equal(picked.history.undo, before.history.undo)
  await selector().getByRole('button', { name: /^确\s*定$/ }).click(); await expect(sidebar()).toBeVisible()
  const after = await state(), pivot = after.model.pivotTables[0]
  assert.deepEqual(pivot.source.range, { startRow: 2, endRow: 6, startCol: 3, endCol: 6 })
  assert.deepEqual(pivot.anchor, { unitId: ids.unit, subUnitId: ids.host, row: 9, col: 1 })
  assert.equal(after.model.charts[0].pivotTableId, pivot.id); assert.equal(after.history.undo, before.history.undo + 2)
  await closeSidebar(); await page.evaluate(() => window.pivotChartUIFixture.reopen())
  assert.equal((await state()).model.charts[0].pivotTableId, pivot.id)
})

for (const [sourceZoom, targetZoom] of [[1, 1], [1.3, 1.8]]) test(`cancel restores the original Canvas sheet and scroll across ${sourceZoom}/${targetZoom} zoom while preserving the picked destination draft`, async () => {
  await source('classic', { zoomRatios: { [ids.source]: sourceZoom, [ids.host]: targetZoom } })
  await grid().locator('.canvas-scroll').evaluate(node => { node.scrollTop = 120; node.scrollLeft = 80 })
  const before = await state(), scroll = await grid().locator('.canvas-scroll').evaluate(node => ({ left: node.scrollLeft, top: node.scrollTop }))
  await openMenu('withPivotTable'); await selector().getByRole('radio', { name: '现有工作表', exact: true }).check()
  const target = selector().getByRole('textbox', { name: '透视表放置位置', exact: true })
  await target.focus(); await page.getByRole('tab', { name: 'Reports', exact: true }).click(); await pickCell(9, 1)
  await expect(target).toHaveValue("'Reports'!B10")
  await grid().locator('.canvas-scroll').evaluate(node => { node.scrollTop = 400; node.scrollLeft = 200 })
  await selector().getByRole('button', { name: /^取\s*消$/ }).click(); await expect(selector()).not.toBeVisible(); await expect(grid()).toBeFocused()
  await expect(page.getByRole('tab', { name: 'Data', exact: true })).toHaveAttribute('aria-selected', 'true')
  await expect.poll(() => grid().locator('.canvas-scroll').evaluate(node => ({ left: node.scrollLeft, top: node.scrollTop }))).toEqual(scroll)
  const after = await state()
  assert.deepEqual(after.model, before.model); assert.deepEqual(after.cellSelections, before.cellSelections)
  assert.equal(after.navigationGeneration, before.navigationGeneration); assert.equal(after.history.undo, before.history.undo)
  await openMenu('withPivotTable'); await expect(selector().getByRole('textbox', { name: '透视表放置位置', exact: true })).toHaveValue("'Reports'!B10")
  await page.keyboard.press('Escape'); await expect(selector()).not.toBeVisible(); await expect(grid()).toBeFocused()
})

test('IME releases a cross-sheet preview without changing the authoritative sheet or submitting the draft', async () => {
  await source(); const before = await state(); await openMenu('withPivotTable')
  await selector().getByRole('radio', { name: '现有工作表', exact: true }).check()
  const target = selector().getByRole('textbox', { name: '透视表放置位置', exact: true })
  await target.focus(); await page.getByRole('tab', { name: 'Reports', exact: true }).click(); await pickCell(9, 1)
  await target.evaluate(node => node.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true })))
  await expect(page.getByRole('tab', { name: 'Data', exact: true })).toHaveAttribute('aria-selected', 'true')
  await expect(selector().getByRole('button', { name: /^确\s*定$/ })).toBeDisabled(); await page.keyboard.press('Escape'); await expect(selector()).toBeVisible()
  const current = await state(); assert.deepEqual(current.model, before.model); assert.deepEqual(current.cellSelections, before.cellSelections)
  assert.equal(current.navigationGeneration, before.navigationGeneration); assert.equal(current.history.undo, before.history.undo)
  await target.evaluate(node => node.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: node.value })))
  await selector().getByRole('button', { name: /^取\s*消$/ }).click(); await expect(grid()).toBeFocused()
})

test('a real source edit retires an in-flight Canvas pick and restores the authoritative view', async () => {
  await source(); await openMenu('withPivotTable'); await moveSelector()
  const start = await cellPoint(2, 3), end = await cellPoint(6, 6)
  await page.mouse.move(start.x, start.y); await page.mouse.down(); await page.mouse.move(end.x, end.y, { steps: 5 })
  await page.evaluate(() => window.pivotChartUIFixture.changeSource(99)); await expect(selector()).not.toBeVisible()
  await page.mouse.up(); await expect(page.getByRole('tab', { name: 'Data', exact: true })).toHaveAttribute('aria-selected', 'true')
  const after = await state(); assert.equal(after.model.pivotTables.length, 0); assert.equal(after.model.charts.length, 0)
  assert.equal(after.model.sheets.find(sheet => sheet.id === ids.source).cells['3:4'].value, 99); assert.equal(after.history.undo, 1)
})

for (const paired of [false, true]) test(`nested range accept and Escape preserve the parent selector, paired=${paired}`, async () => {
  await source(); const before = await state()
  if (paired) await openMenu('withPivotTable'); else await button(UI.selector).click()
  const picker = page.getByRole('dialog', { name: '选择一个数据范围', exact: true })
  await selector().getByRole('button', { name: '数据源范围', exact: true }).click()
  await picker.getByRole('textbox').fill('D3:G7'); await page.keyboard.press('Escape')
  await expect(picker).not.toBeVisible()
  await expect(selector().getByRole('button', { name: '数据源范围', exact: true })).toBeFocused()
  await expect(selector().getByRole('textbox', { name: '数据源范围' })).toHaveValue("'Data'!D3:H7")
  await selector().getByRole('radio', { name: '现有工作表' }).check()
  await selector().getByRole('button', { name: '透视表放置位置' }).click()
  await page.getByRole('tab', { name: 'Reports', exact: true }).click()
  await picker.getByRole('textbox').fill('B10')
  await picker.getByRole('button', { name: /^确\s*认$/ }).click()
  await expect(selector().getByRole('textbox', { name: '透视表放置位置' })).toHaveValue("'Reports'!B10")
  const preview = await state()
  assert.deepEqual(preview.model, before.model); assert.deepEqual(preview.cellSelections, before.cellSelections)
  assert.equal(preview.history.undo, before.history.undo)
  await selector().getByRole('button', { name: /^确\s*定$/ }).click()
  if (paired) await expect(sidebar()).toBeVisible(); else await expect(selector()).not.toBeVisible()
  const published = await state()
  assert.equal(published.model.pivotTables[0].anchor.subUnitId, ids.host)
  assert.equal(published.history.undo, before.history.undo + (paired ? 2 : 1))
})

test('desktop source context menu keeps measures when adding a dimension, with one history entry', async () => {
  await source()
  await button(UI.selector).click()
  await selector().getByRole('button', { name: /^确\s*定$/ }).click()
  const panel = page.getByTestId('pivot-table-panel'), areas = panel.getByTestId('pivot-field-areas')
  const fields = panel.getByTestId('pivot-source-field-viewport')
  await expect(areas).toBeVisible()
  const boxes = await areas.locator('.pivot-area').evaluateAll(nodes => nodes.map(node => {
    const { x, y } = node.getBoundingClientRect(); return { x, y }
  }))
  assert.equal(boxes[0].y, boxes[1].y); assert.equal(boxes[2].y, boxes[3].y)
  assert.equal(boxes[0].x, boxes[2].x); assert.ok(boxes[1].x > boxes[0].x)
  const amount = fields.locator('.pivot-source-field').filter({ hasText: 'Amount' }).first()
  await amount.click({ button: 'right' })
  await page.getByRole('menuitem', { name: '添加到值' }).click()
  await expect(areas.locator('.pivot-area').nth(3)).toContainText('Amount')
  const before = await state()
  await amount.click({ button: 'right' })
  await page.getByRole('menuitem', { name: '添加到行' }).click()
  await expect(areas.locator('.pivot-area').nth(2)).toContainText('Amount')
  await expect(areas.locator('.pivot-area').nth(3)).toContainText('Amount')
  assert.equal((await state()).history.undo, before.history.undo + 1)
})
