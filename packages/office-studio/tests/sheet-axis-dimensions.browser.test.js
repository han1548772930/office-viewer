import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

const fixturePath = '/__sheet-axis-dimensions-test__'
const fixture = `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><title>行列尺寸</title><style>body{margin:0}#app{height:100vh}</style></head><body><div id="app"></div><style data-sheets-test-host>html,body,#app{height:100%;margin:0}#app{display:flex;flex-direction:column;min-height:0}</style><script type="module">
import 'antdv-next/dist/reset.css'
import 'antdv-next/dist/antd.css'
import { createApp, h, ref, watch } from 'vue'
import { ConfigProvider, theme } from 'antdv-next'
import { OfficeStudio } from '/packages/office-studio/src/api/office-studio'
import { FOffice } from '/packages/office-studio/src/api/facade'
import ExcelWorkbench from '/packages/office-studio/src/components/ExcelWorkbench.vue'
import { createBlankWorkbook, createCell } from '/packages/office-studio/src/domain/model'
import { applyExcelWorkbookView, toExcelWorkbookView } from '/packages/office-studio/src/services/excelViewAdapter'
import { sheetColumnWidth, sheetRowHeight, sheetRowIsAutoHeight } from '/packages/office-studio/src/domain/sheet-axis'
import { SpreadsheetGeometry } from '/packages/office-studio/src/rendering/spreadsheet/layout'
const copy = value => JSON.parse(JSON.stringify(value))
const original = createBlankWorkbook(); original.id = 'axis-fixture'; original.name = '行列尺寸'; original.calculationMode = 'manual'
original.sheets[0].defaultColumnWidth = 90; original.sheets[0].defaultRowHeight = 26
original.sheets[0].cells['1:0'] = createCell(1, 0, ['第一行', '第二行', '第三行'].join(String.fromCharCode(10)))
original.sheets[0].cells['1:0'].style.wrap = true
original.sheets[0].cells['1:0'].authoredStyle = { wrap: true, wrapStrategy: 'wrap' }
const studio = new OfficeStudio({ workbook: original }), api = FOffice.newAPI(studio)
const standalone = new URLSearchParams(location.search).has('standalone')
let base = copy(original)
const view = ref(toExcelWorkbookView(original)), dark = ref(false), variant = ref('classic'), notifications = [], emitted = []
watch(() => studio.editor.workbook.model, model => { if (!standalone) view.value = toExcelWorkbookView(model) }, { flush: 'sync' })
const current = () => standalone ? base : studio.editor.workbook.model
window.axisFixture = {
  snapshot: () => copy(current()), selection: () => copy(studio.getSelection()),
  history: () => { const value = studio.editor.history.units[studio.activeWorkbookId]; return { undo: value?.undo.length ?? 0, emits: emitted.length } },
  appearance: (value, layout) => { dark.value = value; studio.toggleDarkMode(value); variant.value = layout },
  height: row => sheetRowHeight(current().sheets[0], row), width: column => sheetColumnWidth(current().sheets[0], column),
  automatic: row => sheetRowIsAutoHeight(current().sheets[0], row),
  save: () => JSON.stringify(current()), reopen: value => api.createWorkbook({ ...JSON.parse(value), id: 'axis-reopened' }).save(),
  change: () => api.getActiveWorkbook().getActiveSheet().getRange('D3').setValue('new revision'),
  freeze: () => copy(current().sheets[0].freeze ?? { rows: current().sheets[0].frozenRows ?? 0, columns: current().sheets[0].frozenCols ?? 0 }),
  freezePoint: axis => {
    const element = document.querySelector('.spreadsheet-canvas'), bounds = element.getBoundingClientRect()
    const geometry = new SpreadsheetGeometry(view.value.sheets[0])
    return axis === 'row' ? { x: bounds.left + 20, y: bounds.top + geometry.headerHeight + geometry.frozenHeight - .5 }
      : { x: bounds.left + geometry.headerWidth + geometry.frozenWidth - .5, y: bounds.top + 13 }
  },
  seedZero: () => {
    const model = copy(current()), sheet = model.sheets[0]
    sheet.rowHeightSpans = [{ start: 2, end: 5, value: 0 }]; sheet.rowAutoHeightSpans = [{ start: 2, end: 5, value: false }]
    sheet.columnWidthSpans = [{ start: 1, end: 3, value: 0 }]
    if (standalone) { base = model; view.value = toExcelWorkbookView(model) } else studio.editor.workbook.replace(model)
  },
  point: (axis, index, edge = false) => {
    const element = document.querySelector('.spreadsheet-canvas'), scroll = element.querySelector('.canvas-scroll')
    const bounds = element.getBoundingClientRect(), geometry = new SpreadsheetGeometry(view.value.sheets[0])
    const viewport = { width: bounds.width, height: bounds.height, scrollLeft: scroll.scrollLeft, scrollTop: scroll.scrollTop, zoom: view.value.sheets[0].zoom ?? 1 }
    const rect = geometry.cellRect(axis === 'row' ? index : 0, axis === 'column' ? index : 0, viewport)
    return axis === 'row' ? { x: bounds.left + 20, y: bounds.top + rect.y + (edge ? rect.height - 1 : rect.height / 2) }
      : { x: bounds.left + rect.x + (edge ? rect.width - 1 : rect.width / 2), y: bounds.top + 13 }
  },
}
createApp({ render: () => h(ConfigProvider, { theme: { algorithm: dark.value ? theme.darkAlgorithm : theme.defaultAlgorithm } }, {
  default: () => h(ExcelWorkbench, { modelValue: view.value, studio: standalone ? undefined : studio,
    canUndo: studio.editor.canUndo, canRedo: studio.editor.canRedo, ribbonVariant: variant.value,
    'onUpdate:modelValue': value => { emitted.push(copy(value)); if (standalone) { base = applyExcelWorkbookView(base, value); view.value = value } else studio.editor.replaceWorkbookFromView(value, studio.regionalSettings.region.value) },
    onUndo: () => api.getActiveWorkbook().undo(), onRedo: () => api.getActiveWorkbook().redo(), onNotify: value => notifications.push(copy(value)),
  }),
}) }).mount('#app')
window.addEventListener('pagehide', () => studio.dispose(), { once: true })
</script></body></html>`

let server, browser, page, baseURL, errors
beforeAll(async () => {
  server = await createServer({ cacheDir: 'test-results/vite-cache/sheet-axis-dimensions', configFile: false, root: process.cwd(), plugins: [vue(), {
    name: 'sheet-axis-fixture', configureServer(vite) { vite.middlewares.use(fixturePath, async (_req, res, next) => {
      try { res.setHeader('Content-Type', 'text/html; charset=utf-8'); res.end(await vite.transformIndexHtml(fixturePath, fixture)) } catch (error) { next(error) }
    }) },
  }], server: { host: '127.0.0.1', port: 0, watch: null, hmr: false }, logLevel: 'error' })
  await server.listen(); const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('Vite did not allocate an HTTP port')
  baseURL = 'http://127.0.0.1:' + address.port + fixturePath
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => {
  errors = []; page = await browser.newPage({ viewport: { width: 1800, height: 900 } })
  page.setDefaultTimeout(10_000); page.setDefaultNavigationTimeout(75_000); page.on('pageerror', error => errors.push(error.message))
  await page.addInitScript(() => Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined }))
  await page.goto(baseURL); await expect(grid()).toBeVisible({ timeout: 20_000 })
}, 110_000)
afterEach(async () => { try { assert.deepEqual(errors, []) } finally { await page?.close() } })
const grid = () => page.getByRole('grid', { name: '工作表画布', exact: true })
const dialog = name => page.getByRole('dialog', { name, exact: true })
const height = row => page.evaluate(value => window.axisFixture.height(value), row)
const width = column => page.evaluate(value => window.axisFixture.width(value), column)
const history = () => page.evaluate(() => window.axisFixture.history())
async function select(address) {
  const input = page.getByRole('textbox', { name: '名称框', exact: true })
  await input.fill(address); await input.press('Enter'); await expect(grid()).toBeFocused()
}
async function axisMenu(axis, index, label) {
  const point = await page.evaluate(({ axis, index }) => window.axisFixture.point(axis, index), { axis, index })
  await page.mouse.click(point.x, point.y, { button: 'right' })
  await page.getByRole('menuitem').getByText(label, { exact: true }).click()
}

test('row height dialog preserves the header target, fractional size, shared undo and save/reopen', async () => {
  await select('D7'); await axisMenu('row', 2, '行高')
  await expect(dialog('行高')).toBeVisible(); const input = dialog('行高').getByRole('spinbutton')
  await expect(input).toBeFocused(); assert.equal((await history()).undo, 0)
  await input.fill('31.125'); await dialog('行高').getByRole('button', { name: /^确\s*定$/ }).click()
  await expect(dialog('行高')).toBeHidden(); await expect(grid()).toBeFocused()
  assert.equal(await height(2), 31.125); assert.equal(await height(6), 26); assert.equal((await history()).undo, 1)
  const saved = await page.evaluate(() => window.axisFixture.save())
  await grid().press('Control+z'); assert.equal(await height(2), 26)
  await grid().press('Control+y'); assert.equal(await height(2), 31.125)
  const reopened = await page.evaluate(value => window.axisFixture.reopen(value), saved)
  assert.equal(reopened.sheets[0].rowHeightSpans.find(span => span.start <= 2 && span.end >= 2).value, 31.125)
})

test('manual column widths above the previous UI limit remain editable in dark grid Ribbon', async () => {
  await page.evaluate(() => window.axisFixture.appearance(true, 'grid'))
  await axisMenu('column', 1, '列宽'); const input = dialog('列宽').getByRole('spinbutton')
  await expect(input).toBeFocused(); await input.fill('1050.125'); await input.press('Enter')
  await expect(dialog('列宽')).toBeHidden(); await expect(grid()).toBeFocused()
  assert.equal(await width(1), 1050.125); assert.equal(await width(0), 90)
})

test('composition Enter does not confirm a dimension until composition ends', async () => {
  await axisMenu('row', 3, '行高'); const input = dialog('行高').getByRole('spinbutton')
  await input.evaluate(element => element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '三' })))
  await input.press('Enter'); await expect(dialog('行高')).toBeVisible(); assert.equal((await history()).undo, 0)
  await input.evaluate(element => element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '' })))
  await input.fill('35.75'); await input.press('Enter'); await expect(dialog('行高')).toBeHidden()
  assert.equal(await height(3), 35.75)
})

test('cancel and stale model revisions preserve the dialog or Canvas focus without applying dimensions', async () => {
  await axisMenu('row', 2, '行高'); await dialog('行高').getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(dialog('行高')).toBeHidden(); await expect(grid()).toBeFocused(); assert.equal((await history()).undo, 0)
  await axisMenu('row', 2, '行高'); await dialog('行高').getByRole('spinbutton').fill('45')
  await page.evaluate(() => window.axisFixture.change())
  await dialog('行高').getByRole('button', { name: /^确\s*定$/ }).click()
  await expect(dialog('行高')).toBeVisible(); await expect(dialog('行高')).toContainText('已更改')
  assert.equal(await height(2), 26); assert.equal((await history()).undo, 1)
})

test('double-clicking a row boundary applies natural multiline height and later forced sizes stay manual', async () => {
  const point = await page.evaluate(() => window.axisFixture.point('row', 1, true))
  await page.mouse.dblclick(point.x, point.y)
  await expect.poll(() => height(1)).toBeGreaterThan(26); assert.equal(await page.evaluate(() => window.axisFixture.automatic(1)), true)
  await axisMenu('row', 1, '行高'); await dialog('行高').getByRole('spinbutton').fill('30.5')
  await dialog('行高').getByRole('button', { name: /^确\s*定$/ }).click()
  assert.equal(await height(1), 30.5); assert.equal(await page.evaluate(() => window.axisFixture.automatic(1)), false)
})

test('zero row/column spans participate in keyboard navigation and name-box jumps', async () => {
  await page.evaluate(() => window.axisFixture.seedZero())
  await select('A2'); await grid().press('Tab')
  assert.equal((await page.evaluate(() => window.axisFixture.selection())).startColumn, 4)
  await grid().press('Enter')
  assert.equal((await page.evaluate(() => window.axisFixture.selection())).startRow, 6)
  await select('B3'); const selection = await page.evaluate(() => window.axisFixture.selection())
  assert.equal(selection.startRow, 6); assert.equal(selection.startColumn, 4)
})

test('lost pointer capture cancels a resize preview without committing a history entry', async () => {
  const point = await page.evaluate(() => window.axisFixture.point('row', 2, true))
  await page.mouse.move(point.x, point.y); await page.mouse.down(); await page.mouse.move(point.x, point.y + 40)
  await grid().evaluate(element => element.dispatchEvent(new PointerEvent('lostpointercapture', { bubbles: true, pointerId: 1 })))
  await page.mouse.up(); assert.equal(await height(2), 26); assert.equal((await history()).undo, 0)
})

test('resize publishes only on release and preserves the fractional preview value', async () => {
  const point = await page.evaluate(() => window.axisFixture.point('row', 2, true))
  await page.mouse.move(point.x, point.y); await page.mouse.down(); await page.mouse.move(point.x, point.y + 13.5)
  assert.equal(await height(2), 26); assert.equal((await history()).undo, 0)
  await page.mouse.up(); assert.equal(await height(2), 39.5); assert.equal((await history()).undo, 1)
  await grid().press('Control+z'); assert.equal(await height(2), 26)
})

test('stationary resize and Escape do not convert automatic row height or add history', async () => {
  const point = await page.evaluate(() => window.axisFixture.point('row', 2, true))
  await page.mouse.click(point.x, point.y)
  assert.equal((await history()).undo, 0); assert.equal(await page.evaluate(() => window.axisFixture.automatic(2)), true)
  await page.mouse.move(point.x, point.y); await page.mouse.down(); await page.mouse.move(point.x, point.y + 20)
  await page.keyboard.press('Escape'); await page.mouse.up()
  assert.equal(await height(2), 26); assert.equal((await history()).undo, 0)
})

test('a content revision during resize invalidates the old pointer without another history entry', async () => {
  const point = await page.evaluate(() => window.axisFixture.point('row', 2, true))
  await page.mouse.move(point.x, point.y); await page.mouse.down(); await page.mouse.move(point.x, point.y + 35)
  await page.evaluate(() => window.axisFixture.change()); await page.mouse.up()
  assert.equal(await height(2), 26); assert.equal((await history()).undo, 1)
})

test('freeze header drags retain the other axis, commit once, undo and save/reopen', async () => {
  await page.evaluate(() => window.axisFixture.appearance(true, 'grid'))
  for (const [axis, index] of [['row', 2], ['column', 1]]) {
    const start = await page.evaluate(axis => window.axisFixture.freezePoint(axis), axis)
    const end = await page.evaluate(({ axis, index }) => window.axisFixture.point(axis, index, true), { axis, index })
    const before = await page.evaluate(() => window.axisFixture.freeze())
    await page.mouse.move(start.x, start.y); await page.mouse.down(); await page.mouse.move(end.x, end.y)
    assert.deepEqual(await page.evaluate(() => window.axisFixture.freeze()), before)
    await page.mouse.up()
  }
  assert.deepEqual(await page.evaluate(() => window.axisFixture.freeze()), { rows: 3, columns: 2 })
  assert.equal((await history()).undo, 2)
  const saved = await page.evaluate(() => window.axisFixture.save())
  await grid().press('Control+z'); assert.deepEqual(await page.evaluate(() => window.axisFixture.freeze()), { rows: 3, columns: 0 })
  await grid().press('Control+y'); assert.deepEqual(await page.evaluate(() => window.axisFixture.freeze()), { rows: 3, columns: 2 })
  const reopened = await page.evaluate(value => window.axisFixture.reopen(value), saved)
  assert.equal(reopened.sheets[0].frozenRows, 3); assert.equal(reopened.sheets[0].frozenCols, 2)
})

test('standalone freeze drag emits once and canceled capture leaves the model untouched', async () => {
  await page.goto(baseURL + '?standalone'); await expect(grid()).toBeVisible({ timeout: 20_000 })
  const start = await page.evaluate(() => window.axisFixture.freezePoint('row'))
  const end = await page.evaluate(() => window.axisFixture.point('row', 2, true))
  await page.mouse.move(start.x, start.y); await page.mouse.down(); await page.mouse.move(end.x, end.y)
  await grid().evaluate(element => element.dispatchEvent(new PointerEvent('pointercancel', { bubbles: true, pointerId: 1 })))
  await page.mouse.up(); assert.equal((await history()).emits, 0)
  await page.mouse.move(start.x, start.y); await page.mouse.down(); await page.mouse.move(end.x, end.y); await page.mouse.up()
  assert.deepEqual(await page.evaluate(() => window.axisFixture.freeze()), { rows: 3, columns: 0 }); assert.equal((await history()).emits, 1)
})

test('standalone dimensions use the same sparse model and one emitted workbook update', async () => {
  await page.goto(baseURL + '?standalone'); await expect(grid()).toBeVisible({ timeout: 20_000 })
  await axisMenu('row', 4, '行高'); await dialog('行高').getByRole('spinbutton').fill('0')
  await dialog('行高').getByRole('button', { name: /^确\s*定$/ }).click()
  await expect(dialog('行高')).toBeHidden(); await expect(grid()).toBeFocused()
  assert.equal(await height(4), 0); assert.equal((await history()).emits, 1)
})


test('axis menu changes the anchored row directly, isolates IME termination and returns to the grid', async () => {
  await select('C8')
  const point = await page.evaluate(() => window.axisFixture.point('row', 3))
  await page.mouse.click(point.x, point.y, { button: 'right' })
  const input = page.getByRole('spinbutton', { name: '行高', exact: true })
  await expect(input).toHaveValue('26')
  await input.fill('47')
  await input.evaluate(element => {
    for (const name of ['compositionstart', 'compositionend']) element.dispatchEvent(new CompositionEvent(name, { bubbles: true }))
    for (const key of ['Enter', 'Escape']) element.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }))
  })
  await expect(input).toBeVisible(); assert.equal((await history()).undo, 0)
  await input.press('Enter'); await expect(input).toBeHidden(); await expect(dialog('行高')).toBeHidden()
  await expect(grid()).toBeFocused(); assert.equal(await height(3), 47); assert.equal(await height(7), 26)
  await grid().press('Control+z'); assert.equal(await height(3), 26)
})

test('a clamped menu preview never overwrites an existing fractional column on Enter or Escape', async () => {
  await axisMenu('column', 1, '列宽')
  const input = dialog('列宽').getByRole('spinbutton')
  await input.fill('1050.125'); await input.press('Enter'); await expect(dialog('列宽')).toBeHidden()
  for (const key of ['Enter', 'Escape']) {
    const point = await page.evaluate(() => window.axisFixture.point('column', 1))
    await page.mouse.click(point.x, point.y, { button: 'right' })
    const inline = page.getByRole('spinbutton', { name: '列宽', exact: true })
    await expect(inline).toHaveValue('1000')
    if (key === 'Escape') await inline.fill('92')
    await inline.press(key); await expect(grid()).toBeFocused()
    assert.equal(await width(1), 1050.125); assert.equal((await history()).undo, 1)
  }
})
