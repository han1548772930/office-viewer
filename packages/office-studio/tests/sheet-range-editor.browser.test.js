import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'
import { SHEET_MERGE_COMMAND_IDS } from '../src/features/sheet-workbench/sheet-merge-command.ts'
import { SHEET_CLEAR_COMMAND_IDS } from '../src/features/sheet-workbench/sheet-clear-command.ts'

const fixturePath = '/__sheet-range-editor-test__'
const fixture = `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><title>Sheets range editing</title><style>body{margin:0}#app{height:100vh}</style></head><body><div id="app"></div><style data-sheets-test-host>html,body,#app{height:100%;margin:0}#app{display:flex;flex-direction:column;min-height:0}</style><script type="module">
import 'antdv-next/dist/reset.css'
import 'antdv-next/dist/antd.css'
import { createApp, h, ref, watch } from 'vue'
import { ConfigProvider, theme } from 'antdv-next'
import { OfficeStudio } from '/packages/office-studio/src/api/office-studio'
import { FOffice } from '/packages/office-studio/src/api/facade'
import ExcelWorkbench from '/packages/office-studio/src/components/ExcelWorkbench.vue'
import { createBlankWorkbook, createCell } from '/packages/office-studio/src/domain/model'
import { applyExcelWorkbookView, parseCellKey, toExcelWorkbookView } from '/packages/office-studio/src/services/excelViewAdapter'
import { prepareSheetViewFormulaModels } from '/packages/office-studio/src/features/sheet-workbench/sheet-view-formulas'
import { SpreadsheetGeometry } from '/packages/office-studio/src/rendering/spreadsheet/layout'
import { createSpreadsheetScene } from '/packages/office-studio/src/rendering/spreadsheet/scene'
const copy = value => JSON.parse(JSON.stringify(value))
const initial = createBlankWorkbook()
initial.id = 'range-edit-fixture'; initial.name = '范围编辑'; initial.calculationMode = 'manual'
const sheet = initial.sheets[0]
sheet.defaultColumnWidth = 90; sheet.defaultRowHeight = 26
sheet.cells['0:0'] = createCell(0, 0, null)
sheet.cells['0:1'] = { ...createCell(0, 1, '首项'), richText: [{ text: '首项', style: { italic: true } }], metadata: { vendor: 'kept' } }
sheet.cells['0:1'].style.font.bold = true; sheet.cells['0:1'].style.fill = '#abcdef'
sheet.cells['0:2'] = { ...createCell(0, 2, 11), formula: '=5+6', display: '11', dataType: 'formula', cachedDataType: 'number', hyperlink: 'https://example.test', metadata: { formulaError: 'obsolete', extension: 'kept' } }
sheet.cells['0:2'].style.font.italic = true
for (const cell of Object.values(sheet.cells)) {
  cell.style.wrapStrategy ??= cell.style.wrap ? 'wrap' : 'overflow'
  cell.authoredStyle = copy(cell.style); cell.styleMaterialized = true
}
// A standalone parent has no previous domain model; use its formal DTO path.
Object.assign(initial, prepareSheetViewFormulaModels(toExcelWorkbookView(initial)).workbook)
const studio = new OfficeStudio({ workbook: initial }), api = FOffice.newAPI(studio)
const standalone = new URLSearchParams(location.search).has('standalone')
let base = copy(initial)
let canceledProtection = false
const standaloneUndo = [], standaloneRedo = []
const view = ref(toExcelWorkbookView(initial)), dark = ref(false), variant = ref('classic'), notices = [], requests = [], emitted = [], valueChanges = []
watch(() => studio.editor.workbook.model, model => { if (!standalone) view.value = toExcelWorkbookView(model) }, { flush: 'sync' })
studio.events.addEvent('SheetMergeConfirmationRequested', event => requests.push(copy(event)))
studio.events.addEvent('SheetValueChanged', event => valueChanges.push(copy(event)))
studio.events.addEvent('BeforeCommandExecute', event => {
  if (canceledProtection && ['sheet.command.set-range-protection', 'sheet.command.remove-range-protection', 'sheet.command.add-worksheet-protection', 'sheet.command.delete-worksheet-protection'].includes(event.id)) event.cancel = true
})
const current = () => standalone ? base : studio.editor.workbook.model
window.rangeEditorFixture = {
  snapshot: () => copy(current()), notifications: () => copy(notices), requests: () => copy(requests),
  revision: () => studio.getWorkbookRevision(current().id), valueChanges: () => copy(valueChanges),
  history: () => { const unit = studio.editor.history.units[studio.activeWorkbookId]; return { undo: unit?.undo.length ?? 0, redo: unit?.redo.length ?? 0, emits: emitted.length } },
  appearance: (value, layout) => { dark.value = value; studio.toggleDarkMode(value); variant.value = layout },
  command: (id, ranges, extra = {}) => studio.executeCommandSync(id, { unitId: current().id, sheetId: current().sheets[0].id, ranges, ...extra }),
  apiClear: (method, address) => api.getActiveWorkbook().getActiveSheet().getRange(address)[method](),
  change: () => api.getActiveWorkbook().getActiveSheet().getRange('D3').setValue('new revision'),
  permissions: patch => studio.setWorkbookProtectionPermissions(current().id, patch),
  cancelProtection: value => { canceledProtection = value },
  standaloneHistory: () => ({ undo: standaloneUndo.length, redo: standaloneRedo.length }),
  protect: () => {
    const model = copy(current()); model.sheets[0].rangeProtectionRules = [{ id: 'locked', permissionId: 'locked-p', ownerUserId: 'owner', allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView', ranges: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 2 }] }]
    if (standalone) { base = model; view.value = toExcelWorkbookView(model) } else studio.editor.workbook.replace(model)
  },
  seed: (mode) => {
    const model = copy(initial), sheet = model.sheets[0]
    if (mode === 'merged') {
      sheet.cells = { '0:0': createCell(0, 0, 'first'), '4:4': createCell(4, 4, 'second') }
      sheet.mergedRanges = [{ startRow: 0, endRow: 0, startCol: 0, endCol: 1 }, { startRow: 4, endRow: 4, startCol: 4, endCol: 5 }]
      sheet.cells['0:0'].style.font.bold = true
    }
    if (mode === 'filtered') {
      sheet.cells = {}; for (let row = 0; row < 3; row++) sheet.cells[row + ':0'] = createCell(row, 0, 'row ' + row)
      sheet.hiddenRows = [2]; sheet.autoFilter = { range: { startRow: 0, endRow: 2, startCol: 0, endCol: 0 }, columns: { 0: { kind: 'values', selectedItems: ['row 2'] } }, filteredRows: [1] }
    }
    if (mode === 'hyperlink-selection') {
      sheet.cells['0:2'].hyperlink = null
    }
    if (mode === 'rich-hyperlinks') {
      sheet.defaultColumnWidth = 270
      sheet.cells = { '0:0': createCell(0, 0, 'First  /  Second') }
    }
    if (mode === 'find-column') {
      sheet.cells = { '1:0': createCell(1, 0, 'alpha'), '1:1': createCell(1, 1, 'alpha') }
    }
    if (mode === 'find-workbook') {
      sheet.cells = {}; sheet.name = '空表'
      model.sheets = [
        { ...copy(sheet), id: 'find-before', name: '前表', cells: { '0:0': createCell(0, 0, 'alpha') } },
        sheet,
        { ...copy(sheet), id: 'find-after', name: '后表', cells: { '0:0': createCell(0, 0, 'alpha') } },
      ]
    }
    for (const sheet of model.sheets) for (const cell of Object.values(sheet.cells)) {
      cell.style.wrapStrategy ??= cell.style.wrap ? 'wrap' : 'overflow'
      cell.authoredStyle = copy(cell.style); cell.styleMaterialized = true
    }
    if (standalone) { base = model; view.value = toExcelWorkbookView(model) } else { studio.editor.workbook.replace(model); studio.editor.history.clear(studio.activeWorkbookId) }
    emitted.length = 0
  },
  save: () => JSON.stringify(current()),
  reopen: value => api.createWorkbook({ ...JSON.parse(value), id: 'range-edit-reopened' }),
  switchWorkbook: () => { const model = createBlankWorkbook(); model.id = 'range-other'; model.name = '其他工作簿'; api.createWorkbook(model) },
  rect: address => {
    const position = parseCellKey(address), element = document.querySelector('.spreadsheet-canvas'), scroll = element.querySelector('.canvas-scroll')
    const bounds = element.getBoundingClientRect(), geometry = new SpreadsheetGeometry(view.value.sheets[0])
    const rect = geometry.cellRect(position.row, position.col, { width: bounds.width, height: bounds.height, scrollLeft: scroll.scrollLeft, scrollTop: scroll.scrollTop, zoom: 1 })
    return { x: bounds.left + rect.x + Math.min(12, rect.width / 2), y: bounds.top + rect.y + rect.height / 2 }
  },
  hyperlinkPoint: (key, offset) => {
    const element = document.querySelector('.spreadsheet-canvas'), scroll = element.querySelector('.canvas-scroll'), bounds = element.getBoundingClientRect()
    const scene = createSpreadsheetScene(new SpreadsheetGeometry(view.value.sheets[0]), {
      width: bounds.width, height: bounds.height, scrollLeft: scroll.scrollLeft, scrollTop: scroll.scrollTop, zoom: 1,
    }, { activeCell: key, selectedCells: [] })
    const hit = scene.hyperlinkHits.find(item => item.key === key && item.offset === offset)
    if (!hit) throw new Error('No drawable hyperlink at the requested text offset')
    return { x: bounds.left + hit.x + hit.width / 2, y: bounds.top + hit.y }
  },
}
createApp({ render: () => h(ConfigProvider, { theme: { algorithm: dark.value ? theme.darkAlgorithm : theme.defaultAlgorithm } }, {
  default: () => h(ExcelWorkbench, { modelValue: view.value, studio: standalone ? undefined : studio,
    canUndo: standalone ? standaloneUndo.length > 0 : studio.editor.canUndo, canRedo: standalone ? standaloneRedo.length > 0 : studio.editor.canRedo, ribbonVariant: variant.value,
    'onUpdate:modelValue': value => { emitted.push(copy(value)); if (standalone) { standaloneUndo.push(copy(base)); standaloneRedo.length = 0; base = applyExcelWorkbookView(base, value); view.value = value } else studio.editor.replaceWorkbookFromView(value, studio.regionalSettings.region.value) },
    onUndo: () => { if (!standalone) return api.getActiveWorkbook().undo(); const previous = standaloneUndo.pop(); if (previous) { standaloneRedo.push(copy(base)); base = previous; view.value = toExcelWorkbookView(base) } },
    onRedo: () => { if (!standalone) return api.getActiveWorkbook().redo(); const next = standaloneRedo.pop(); if (next) { standaloneUndo.push(copy(base)); base = next; view.value = toExcelWorkbookView(base) } },
    onNotify: value => notices.push(copy(value)),
  }),
}) }).mount('#app')
window.addEventListener('pagehide', () => studio.dispose(), { once: true })
</script></body></html>`

let server, browser, page, baseURL, errors
beforeAll(async () => {
  server = await createServer({ cacheDir: 'test-results/vite-cache/sheet-range-editor', configFile: false, root: process.cwd(), plugins: [vue(), {
    name: 'sheet-range-editor-fixture', configureServer(vite) { vite.middlewares.use(fixturePath, async (_req, res, next) => {
      try { res.setHeader('Content-Type', 'text/html; charset=utf-8'); res.end(await vite.transformIndexHtml(fixturePath, fixture)) } catch (error) { next(error) }
    }) },
  }], server: { host: '127.0.0.1', port: 0, watch: null, hmr: false }, logLevel: 'error' })
  await server.listen()
  const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('Vite did not allocate an HTTP port')
  baseURL = 'http://127.0.0.1:' + address.port + fixturePath
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => {
  errors = []; page = await browser.newPage({ viewport: { width: 1800, height: 900 } })
  page.setDefaultTimeout(10_000); page.setDefaultNavigationTimeout(30_000); page.on('pageerror', error => errors.push(error.message))
  await page.addInitScript(() => Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined }))
  await page.goto(baseURL); await expect(grid()).toBeVisible()
}, 60_000)
afterEach(async () => { try { assert.deepEqual(errors, []) } finally { await page?.close() } })
const grid = () => page.getByRole('grid', { name: '工作表画布', exact: true })
const modal = () => page.getByRole('dialog', { name: '合并单元格', exact: true })
const snapshot = () => page.evaluate(() => window.rangeEditorFixture.snapshot())
const history = () => page.evaluate(() => window.rangeEditorFixture.history())
async function select(address) {
  const input = page.getByRole('textbox', { name: '名称框', exact: true })
  await input.fill(address); await input.press('Enter'); await expect(grid()).toBeFocused()
}
async function menu(id, label) {
  const item = page.locator('[data-ribbon-item="' + id + '"]:visible').first()
  await expect(item).toBeVisible(); await item.getByRole('button').click()
  await page.locator('.ribbon-command-menu:visible').getByRole('menuitem', { name: label === '全部合并' ? '合并单元格' : label, exact: true }).click()
}
async function command(id) { await page.locator('[data-ribbon-item="' + id + '"]:visible').first().getByRole('button').click() }
async function contextClear(label, address = 'A1') {
  const point = await page.evaluate(value => window.rangeEditorFixture.rect(value), address)
  await page.mouse.click(point.x, point.y, { button: 'right' })
  await page.getByRole('menuitem', { name: /^清\s*除$/ }).hover()
  await page.getByRole('menuitem', { name: label, exact: true }).click()
}

test('protection preserves two disjoint Canvas selections, edits their areas and reopens the same rule through history', async () => {
  await select('D3')
  const point = await page.evaluate(() => window.rangeEditorFixture.rect('F5'))
  await page.keyboard.down('Control'); await page.mouse.click(point.x, point.y); await page.keyboard.up('Control')
  const before = await snapshot()
  await command('sheet.operation.open-range-protection')
  const panel = page.getByRole('dialog', { name: '范围保护', exact: true }), range = panel.getByRole('textbox', { name: '保护应用区域', exact: true })
  await expect(range).toHaveValue('D3, F5'); await range.fill('D3:D4; H8')
  await panel.getByRole('textbox', { name: '说明', exact: true }).fill('分离范围')
  await panel.getByRole('button', { name: '保存规则', exact: true }).click()
  const saved = await snapshot(), rule = saved.sheets[0].rangeProtectionRules[0]
  assert.deepEqual(rule.ranges, [{ startRow: 2, endRow: 3, startCol: 3, endCol: 3 }, { startRow: 7, endRow: 7, startCol: 7, endCol: 7 }])
  assert.deepEqual(saved.sheets[0].cells, before.sheets[0].cells); assert.equal((await history()).undo, 1)
  await panel.locator('.ant-modal-footer').getByRole('button', { name: /^关\s*闭$/ }).click(); await expect(grid()).toBeFocused()
  await command('sheet.command.undo'); assert.deepEqual((await snapshot()).sheets[0].rangeProtectionRules, before.sheets[0].rangeProtectionRules)
  await command('sheet.command.redo'); assert.deepEqual((await snapshot()).sheets[0].rangeProtectionRules, [rule])
  await page.evaluate(value => window.rangeEditorFixture.reopen(value), JSON.stringify(saved))
  assert.deepEqual((await snapshot()).sheets[0].rangeProtectionRules, [rule])
})

test('protection rejects overlapping areas atomically while retaining editable drafts and theme tokens', async () => {
  await page.evaluate(() => window.rangeEditorFixture.protect()); await select('D3')
  const before = await snapshot(), depth = await history()
  await command('sheet.operation.open-range-protection')
  const panel = page.getByRole('dialog', { name: '范围保护', exact: true }), range = panel.getByRole('textbox', { name: '保护应用区域', exact: true })
  const list = panel.locator('.protection-list'), lightBorder = await list.evaluate(element => getComputedStyle(element).borderInlineEndColor)
  await page.evaluate(() => window.rangeEditorFixture.appearance(true, 'grid'))
  await expect.poll(() => list.evaluate(element => getComputedStyle(element).borderInlineEndColor)).not.toBe(lightBorder)
  for (const areas of ['C1:D2', 'D3:E4, E4:F5']) {
    await range.fill(areas); await panel.getByRole('button', { name: '保存规则', exact: true }).click()
    await expect(panel.getByRole('alert')).toContainText('相交'); await expect(range).toHaveValue(areas)
    assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), depth)
  }
  await range.fill('D3'); await panel.getByRole('button', { name: '保存规则', exact: true }).click()
  assert.equal((await snapshot()).sheets[0].rangeProtectionRules.length, 2)
})

test('protection cancellation and subsequent content or capability revisions keep drafts and reject late save events', async () => {
  await select('D3'); await command('sheet.operation.open-range-protection')
  const panel = page.getByRole('dialog', { name: '范围保护', exact: true }), description = panel.getByRole('textbox', { name: '说明', exact: true })
  await description.fill('待保存草稿'); const before = await snapshot(), depth = await history()
  await description.dispatchEvent('compositionstart')
  await expect(panel.getByRole('button', { name: '保存规则', exact: true })).toBeDisabled()
  await description.press('Escape'); await expect(panel).toBeVisible()
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), depth)
  await description.dispatchEvent('compositionend', { data: '待保存草稿' })
  await page.evaluate(() => window.rangeEditorFixture.cancelProtection(true))
  await panel.getByRole('button', { name: '保存规则', exact: true }).click()
  await expect(panel.getByRole('alert')).toContainText('没有应用'); await expect(description).toHaveValue('待保存草稿')
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), depth)
  await page.evaluate(() => { window.rangeEditorFixture.cancelProtection(false); window.rangeEditorFixture.permissions({ createProtect: false }) })
  await expect(panel.getByRole('button', { name: '保存规则', exact: true })).toBeDisabled()
  await expect(description).toHaveValue('待保存草稿')
  await panel.getByRole('button', { name: '保存规则', exact: true }).evaluate(element => element.dispatchEvent(new MouseEvent('click', { bubbles: true })))
  assert.deepEqual((await snapshot()).sheets[0].rangeProtectionRules, before.sheets[0].rangeProtectionRules)
  assert.equal((await history()).undo, depth.undo)
  await panel.locator('.ant-modal-footer').getByRole('button', { name: /^关\s*闭$/ }).click(); await expect(grid()).toBeFocused()
  await page.evaluate(() => window.rangeEditorFixture.permissions({ createProtect: true }))
  await command('sheet.operation.open-range-protection'); await description.fill('旧版本草稿')
  await page.evaluate(() => window.rangeEditorFixture.change())
  await expect(description).toHaveValue('旧版本草稿'); await expect(description).toBeDisabled()
  await expect(panel.getByRole('button', { name: '保存规则', exact: true })).toBeDisabled()
})

test('standalone protection uses the parent view and one undo callback for each rule creation and removal', async () => {
  await page.goto(baseURL + '?standalone=1'); await select('D3')
  const before = await snapshot(); await command('sheet.operation.open-range-protection')
  const panel = page.getByRole('dialog', { name: '范围保护', exact: true })
  await panel.getByRole('textbox', { name: '保护应用区域', exact: true }).fill('D3, H8')
  await panel.getByRole('button', { name: '保存规则', exact: true }).click()
  const saved = await snapshot(); assert.equal((await history()).emits, 1)
  assert.deepEqual(await page.evaluate(() => window.rangeEditorFixture.standaloneHistory()), { undo: 1, redo: 0 })
  await panel.locator('.ant-modal-footer').getByRole('button', { name: /^关\s*闭$/ }).click(); await expect(grid()).toBeFocused()
  await command('sheet.command.undo'); assert.deepEqual((await snapshot()).sheets[0].rangeProtectionRules, before.sheets[0].rangeProtectionRules)
  await command('sheet.command.redo'); assert.deepEqual((await snapshot()).sheets[0].rangeProtectionRules, saved.sheets[0].rangeProtectionRules)
  const point = await page.evaluate(() => window.rangeEditorFixture.rect('D3')); await page.mouse.click(point.x, point.y, { button: 'right' })
  await page.getByRole('menuitem', { name: '保护范围', exact: true }).hover()
  await page.getByRole('menuitem', { name: '查看所有保护范围', exact: true }).click()
  await panel.getByRole('button', { name: '移除所选保护规则', exact: true }).click()
  assert.deepEqual((await snapshot()).sheets[0].rangeProtectionRules, []); assert.equal((await history()).emits, 2)
  assert.deepEqual(await page.evaluate(() => window.rangeEditorFixture.standaloneHistory()), { undo: 2, redo: 0 })
})

test('standalone worksheet footer protection shares owner checks and the existing parent undo redo callbacks', async () => {
  await page.goto(baseURL + '?standalone=1'); await expect(grid()).toBeVisible()
  const before = await snapshot(), tab = page.locator('.sheet-tab[role="tab"]').first()
  await tab.click({ button: 'right' }); await page.getByRole('menuitem', { name: '保护工作表', exact: true }).click()
  const panel = page.getByRole('dialog', { name: '保护工作表', exact: true })
  await panel.getByRole('textbox', { name: '工作表保护说明', exact: true }).fill('整表规则')
  await panel.getByRole('button', { name: '启用保护', exact: true }).click()
  await expect(panel).toBeHidden(); await expect(grid()).toBeFocused()
  const saved = await snapshot(), rule = saved.sheets[0].worksheetProtection
  assert.equal(rule.description, '整表规则'); assert.equal(rule.unitType, 'worksheet')
  assert.deepEqual(saved.sheets[0].cells, before.sheets[0].cells); assert.equal((await history()).emits, 1)
  await command('sheet.command.undo'); assert.equal((await snapshot()).sheets[0].worksheetProtection, undefined)
  await command('sheet.command.redo'); assert.deepEqual((await snapshot()).sheets[0].worksheetProtection, rule)
  await tab.click({ button: 'right' }); await page.getByRole('menuitem', { name: '移除工作表保护', exact: true }).click()
  await expect.poll(async () => (await snapshot()).sheets[0].worksheetProtection).toBeUndefined()
  assert.equal((await snapshot()).sheets[0].worksheetProtection, undefined); assert.equal((await history()).emits, 2)
  assert.deepEqual(await page.evaluate(() => window.rangeEditorFixture.standaloneHistory()), { undo: 2, redo: 0 })
  await expect(grid()).toBeFocused()
})

test('toolbar merge confirmation cancels without history and restores Canvas focus', async () => {
  await select('A1:C1'); await menu('sheet.menu.merge', '全部合并')
  await expect(modal()).toBeVisible(); await expect(modal()).toContainText('其余 1 项内容')
  assert.equal((await history()).undo, 0); assert.equal((await snapshot()).sheets[0].cells['0:2'].formula, '=5+6')
  await modal().getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(modal()).toBeHidden(); await expect(grid()).toBeFocused()
  assert.equal((await history()).undo, 0); assert.deepEqual((await snapshot()).sheets[0].mergedRanges, [])
})

test('accepted merge preserves the donor and non-master styles; undo/redo and internal reopen use one history', async () => {
  await select('A1:C1'); await menu('sheet.menu.merge', '全部合并')
  await modal().getByRole('button', { name: '继续合并', exact: true }).click()
  await expect(modal()).toBeHidden(); await expect(grid()).toBeFocused()
  const saved = await snapshot(), sheet = saved.sheets[0]
  assert.equal(sheet.cells['0:0'].value, '首项'); assert.deepEqual(sheet.cells['0:0'].richText, [{ text: '首项', style: { italic: true } }])
  assert.deepEqual(sheet.cells['0:0'].metadata, { vendor: 'kept' }); assert.equal(sheet.cells['0:2'].style.font.italic, true)
  assert.equal(sheet.cells['0:2'].formula, null); assert.equal(sheet.cells['0:2'].hyperlink, null); assert.equal(sheet.cells['0:2'].metadata.formulaError, undefined)
  assert.equal((await history()).undo, 1)
  await command('sheet.command.undo'); assert.equal((await snapshot()).sheets[0].cells['0:2'].formula, '=5+6')
  await command('sheet.command.redo'); assert.equal((await snapshot()).sheets[0].cells['0:2'].formula, null)
  await page.evaluate(value => window.rangeEditorFixture.reopen(JSON.stringify(value)), saved)
  await select('A1'); assert.equal((await snapshot()).sheets[0].cells['0:0'].value, '首项')
})

test('Delete, right-click format clear and public clear share content, topology and history behavior', async () => {
  await select('C1'); await grid().press('Delete')
  const cleared = (await snapshot()).sheets[0].cells['0:2']
  assert.equal(cleared.value, null); assert.equal(cleared.formula, null); assert.equal(cleared.display, ''); assert.equal(cleared.style.font.italic, true)
  assert.equal((await history()).undo, 1)
  await page.evaluate(() => window.rangeEditorFixture.seed('merged')); await select('A1')
  await contextClear('清除格式')
  assert.deepEqual((await snapshot()).sheets[0].mergedRanges, [{ startRow: 4, endRow: 4, startCol: 4, endCol: 5 }])
  assert.equal((await snapshot()).sheets[0].cells['0:0'].value, 'first'); assert.equal((await history()).undo, 1)
  await page.evaluate(() => window.rangeEditorFixture.apiClear('clear', 'E5:F5'))
  assert.deepEqual((await snapshot()).sheets[0].mergedRanges, []); assert.equal((await snapshot()).sheets[0].cells['4:4'], undefined)
  assert.equal((await history()).undo, 2)
})

test('Home clear-format preserves editing and composing drafts, then clears through the existing history and internal save paths', async () => {
  for (const standalone of [false, true]) for (const host of ['cell', 'formula']) for (const variant of ['classic', 'grid']) {
    await page.goto(baseURL + (standalone ? '?standalone=1' : '')); await expect(grid()).toBeVisible()
    await page.evaluate(value => window.rangeEditorFixture.appearance(false, value), variant); await select('B1')
    const before = await snapshot(), depth = await history(), revision = await page.evaluate(() => window.rangeEditorFixture.revision())
    const input = host === 'cell' ? page.locator('.canvas-cell-input input, .canvas-cell-input textarea') : page.getByRole('textbox', { name: '公式编辑', exact: true })
    if (host === 'cell') await grid().press('F2')
    if (host === 'formula') await input.focus()
    await input.fill('未提交草稿')
    const clear = page.locator('[data-ribbon-item="sheet.command.clear-format"]:visible').first().getByRole('button')
    await expect(clear).toBeDisabled(); await clear.evaluate(element => element.click())
    for (const id of ['sheet.command.clear-format', 'sheet.command.clear-selection-format']) {
      await page.getByTestId('workbench-ribbon').evaluate((element, commandId) => element.__vueParentComponent.emit('execute', commandId), id)
    }
    await expect(input).toHaveValue('未提交草稿'); await expect(grid()).not.toBeFocused()
    assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), depth)
    assert.equal(await page.evaluate(() => window.rangeEditorFixture.revision()), revision)
    await input.dispatchEvent('compositionstart'); await expect(clear).toBeDisabled()
    await page.evaluate(value => window.rangeEditorFixture.appearance(true, value), variant); await expect(clear).toBeDisabled()
    for (const id of ['sheet.command.clear-format', 'sheet.command.clear-selection-format']) {
      await page.getByTestId('workbench-ribbon').evaluate((element, commandId) => element.__vueParentComponent.emit('execute', commandId), id)
    }
    await expect(input).toHaveValue('未提交草稿'); await expect(grid()).not.toBeFocused()
    assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), depth)
    assert.equal(await page.evaluate(() => window.rangeEditorFixture.revision()), revision)
    assert.deepEqual(await page.evaluate(() => window.rangeEditorFixture.valueChanges()), [])
    await input.dispatchEvent('compositionend', { data: '未提交草稿' }); await expect(clear).toBeDisabled()
    await input.press('Escape'); await expect(grid()).toBeFocused(); await expect(clear).toBeEnabled(); await clear.click()
    await expect(grid()).toBeFocused()
    const painted = await snapshot(), cell = painted.sheets[0].cells['0:1']
    assert.equal(cell.value, '首项'); assert.equal(cell.style.font.bold, false); assert.equal(cell.style.fill, null)
    assert.deepEqual(cell.metadata, before.sheets[0].cells['0:1'].metadata)
    assert.deepEqual(painted.sheets[0].cells['0:2'], before.sheets[0].cells['0:2'])
    assert.equal((await history()).undo, depth.undo + (standalone ? 0 : 1))
    assert.deepEqual(await page.evaluate(() => window.rangeEditorFixture.valueChanges()), [])
    const saved = await page.evaluate(() => window.rangeEditorFixture.save())
    if (standalone) {
      assert.equal((await history()).emits, depth.emits + 1)
      assert.deepEqual(JSON.parse(saved).sheets[0].cells, painted.sheets[0].cells)
      continue
    }
    await command('sheet.command.undo'); assert.deepEqual(await snapshot(), before)
    await command('sheet.command.redo'); assert.deepEqual(await snapshot(), painted)
    await page.evaluate(value => window.rangeEditorFixture.reopen(value), saved); await expect(grid()).toBeVisible()
    assert.deepEqual((await snapshot()).sheets[0].cells, painted.sheets[0].cells)
  }
})

test('Home content clear and every clear intent preserve input drafts, then clear values with one history or standalone publication', async () => {
  for (const standalone of [false, true]) for (const host of ['cell', 'formula']) for (const variant of ['classic', 'grid']) {
    await page.goto(baseURL + (standalone ? '?standalone=1' : '')); await expect(grid()).toBeVisible()
    await page.evaluate(value => window.rangeEditorFixture.appearance(false, value), variant); await select('B1')
    const before = await snapshot(), depth = await history(), revision = await page.evaluate(() => window.rangeEditorFixture.revision())
    const input = host === 'cell' ? page.locator('.canvas-cell-input input, .canvas-cell-input textarea') : page.getByRole('textbox', { name: '公式编辑', exact: true })
    if (host === 'cell') await grid().press('F2')
    if (host === 'formula') await input.focus()
    await input.fill('未提交清值草稿')
    const clear = page.locator('[data-ribbon-item="sheet.command.clear-content"]:visible').first().getByRole('button')
    for (const composing of [false, true]) {
      if (composing) {
        await input.dispatchEvent('compositionstart')
        await page.evaluate(value => window.rangeEditorFixture.appearance(true, value), variant)
      }
      await expect(clear).toBeDisabled(); await clear.evaluate(element => element.click())
      for (const intent of [
        ...SHEET_CLEAR_COMMAND_IDS.map(commandId => ({ commandId, params: undefined })),
        { commandId: 'sheet.command.clear-range', params: { options: { contentsOnly: true } } },
        { commandId: 'sheet.command.clear-range', params: { options: { formatOnly: true } } },
      ]) {
        await page.getByTestId('workbench-ribbon').evaluate((element, value) => element.__vueParentComponent.emit('execute', value.commandId, value.params), intent)
      }
      await expect(input).toHaveValue('未提交清值草稿'); await expect(grid()).not.toBeFocused()
      assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), depth)
      assert.equal(await page.evaluate(() => window.rangeEditorFixture.revision()), revision)
      assert.deepEqual(await page.evaluate(() => window.rangeEditorFixture.valueChanges()), [])
    }
    await input.dispatchEvent('compositionend', { data: '未提交清值草稿' }); await expect(clear).toBeDisabled()
    await input.press('Escape'); await expect(grid()).toBeFocused(); await expect(clear).toBeEnabled(); await clear.click()
    await expect(grid()).toBeFocused()
    const cleared = await snapshot(), cell = cleared.sheets[0].cells['0:1']
    assert.equal(cell.value, null); assert.equal(cell.formula, null); assert.equal(cell.dataType, 'blank')
    assert.equal(cell.display, ''); assert.deepEqual(cell.style, before.sheets[0].cells['0:1'].style)
    assert.deepEqual(cell.metadata, before.sheets[0].cells['0:1'].metadata)
    assert.deepEqual(cleared.sheets[0].cells['0:2'], before.sheets[0].cells['0:2'])
    assert.equal((await history()).undo, depth.undo + (standalone ? 0 : 1))
    const saved = await page.evaluate(() => window.rangeEditorFixture.save())
    if (standalone) {
      assert.equal((await history()).emits, depth.emits + 1)
      assert.deepEqual(JSON.parse(saved).sheets[0].cells, cleared.sheets[0].cells)
      continue
    }
    await command('sheet.command.undo'); assert.deepEqual(await snapshot(), before)
    await command('sheet.command.redo'); assert.deepEqual(await snapshot(), cleared)
    await page.evaluate(value => window.rangeEditorFixture.reopen(value), saved); await expect(grid()).toBeVisible()
    assert.deepEqual((await snapshot()).sheets[0].cells, cleared.sheets[0].cells)
  }
})

test('toolbar protection creates a rule for the selected range and preserves existing rules through history and internal reopen', async () => {
  for (const variant of ['classic', 'grid']) {
    await page.goto(baseURL); await expect(grid()).toBeVisible()
    await page.evaluate(value => window.rangeEditorFixture.appearance(false, value), variant)
    await page.evaluate(() => window.rangeEditorFixture.protect()); await select('D3')
    const before = await snapshot(), depth = await history()
    await command('sheet.operation.open-range-protection')
    const panel = page.getByRole('dialog', { name: '范围保护', exact: true })
    await expect(panel).toBeVisible()
    await expect(panel.getByRole('textbox', { name: '保护应用区域', exact: true })).toHaveValue('D3')
    const description = panel.getByRole('textbox', { name: '说明', exact: true })
    await expect(description).toBeEnabled(); await expect(description).toHaveValue('')
    assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), depth)
    await page.evaluate(value => window.rangeEditorFixture.appearance(true, value), variant)
    await description.fill('当前选区保护'); await panel.getByRole('button', { name: '保存规则', exact: true }).click()
    const saved = await snapshot(), rules = saved.sheets[0].rangeProtectionRules
    assert.equal(rules.length, 2); assert.deepEqual(rules[0], before.sheets[0].rangeProtectionRules[0])
    assert.equal(rules[1].description, '当前选区保护')
    assert.deepEqual(rules[1].ranges, [{ startRow: 2, endRow: 2, startCol: 3, endCol: 3 }])
    assert.equal(rules[1].editState, 'onlyMe'); assert.equal(rules[1].viewState, 'othersCanView')
    assert.deepEqual(saved.sheets[0].cells, before.sheets[0].cells)
    assert.equal((await history()).undo, depth.undo + 1)
    const serialized = await page.evaluate(() => window.rangeEditorFixture.save())
    await panel.locator('.ant-modal-footer').getByRole('button', { name: /^关\s*闭$/ }).click(); await expect(panel).toBeHidden()
    await command('sheet.command.undo'); assert.deepEqual(await snapshot(), before)
    await command('sheet.command.redo'); assert.deepEqual(await snapshot(), saved)
    await page.evaluate(value => window.rangeEditorFixture.reopen(value), serialized); await expect(grid()).toBeVisible()
    assert.deepEqual((await snapshot()).sheets[0].rangeProtectionRules, rules)
    await select('D3')
    const point = await page.evaluate(() => window.rangeEditorFixture.rect('D3'))
    await page.mouse.click(point.x, point.y, { button: 'right' })
    await page.getByRole('menuitem', { name: '保护范围', exact: true }).hover()
    await page.getByRole('menuitem', { name: '查看所有保护范围', exact: true }).click()
    await expect(panel).toBeVisible()
    await expect(panel.getByRole('textbox', { name: '保护应用区域', exact: true })).toHaveValue('A1:C1')
    assert.deepEqual((await snapshot()).sheets[0].rangeProtectionRules, rules)
    await panel.locator('.ant-modal-footer').getByRole('button', { name: /^关\s*闭$/ }).click(); await expect(panel).toBeHidden()
  }
})

test('new protection preserves cell and formula drafts and rejects protected selections while existing read-only management remains available', async () => {
  const panel = page.getByRole('dialog', { name: '范围保护', exact: true })
  for (const host of ['cell', 'formula']) for (const variant of ['classic', 'grid']) {
    await page.goto(baseURL); await expect(grid()).toBeVisible()
    await page.evaluate(value => window.rangeEditorFixture.appearance(false, value), variant); await select('D3')
    const before = await snapshot(), depth = await history(), revision = await page.evaluate(() => window.rangeEditorFixture.revision())
    const input = host === 'cell' ? page.locator('.canvas-cell-input input, .canvas-cell-input textarea') : page.getByRole('textbox', { name: '公式编辑', exact: true })
    if (host === 'cell') await grid().press('F2')
    if (host === 'formula') await input.focus()
    await input.fill('未提交保护草稿')
    const protection = page.locator('[data-ribbon-item="sheet.operation.open-range-protection"]:visible').first().getByRole('button')
    for (const composing of [false, true]) {
      if (composing) {
        await input.dispatchEvent('compositionstart')
        await page.evaluate(value => window.rangeEditorFixture.appearance(true, value), variant)
      }
      await expect(protection).toBeDisabled(); await protection.evaluate(element => element.click())
      for (const params of [{ mode: 'add' }, { mode: 'add', sheetId: before.sheets[0].id }]) {
        await page.getByTestId('workbench-ribbon').evaluate((element, value) => element.__vueParentComponent.emit('execute', 'sheet.operation.open-range-protection', value), params)
      }
      await expect(panel).toBeHidden(); await expect(input).toHaveValue('未提交保护草稿'); await expect(grid()).not.toBeFocused()
      assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), depth)
      assert.equal(await page.evaluate(() => window.rangeEditorFixture.revision()), revision)
    }
    await input.dispatchEvent('compositionend', { data: '未提交保护草稿' }); await expect(protection).toBeDisabled()
    await input.press('Escape'); await expect(grid()).toBeFocused(); await expect(protection).toBeEnabled(); await protection.click()
    await expect(panel).toBeVisible()
    await expect(panel.getByRole('textbox', { name: '保护应用区域', exact: true })).toHaveValue('D3')
    assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), depth)
    await panel.locator('.ant-modal-footer').getByRole('button', { name: /^关\s*闭$/ }).click(); await expect(panel).toBeHidden()
  }
  await page.goto(baseURL); await expect(grid()).toBeVisible()
  await page.evaluate(() => window.rangeEditorFixture.protect()); await select('B1')
  const before = await snapshot(), depth = await history()
  const protection = page.locator('[data-ribbon-item="sheet.operation.open-range-protection"]:visible').first().getByRole('button')
  await expect(protection).toBeDisabled()
  await page.getByTestId('workbench-ribbon').evaluate(element => element.__vueParentComponent.emit('execute', 'sheet.operation.open-range-protection', { mode: 'add' }))
  await expect(panel).toBeHidden(); assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), depth)
  await page.getByTestId('workbench-ribbon').evaluate((element, sheetId) => element.__vueParentComponent.emit('execute', 'sheet.operation.open-range-protection', { sheetId }), before.sheets[0].id)
  await expect(panel).toBeVisible()
  await expect(panel.getByRole('textbox', { name: '保护应用区域', exact: true })).toHaveValue('A1:C1')
  await expect(panel.getByRole('textbox', { name: '说明', exact: true })).toBeDisabled()
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), depth)
  await panel.locator('.ant-modal-footer').getByRole('button', { name: /^关\s*闭$/ }).click(); await expect(panel).toBeHidden()
})

test('merge commands preserve cell and formula drafts until Escape, then confirm through the existing history and internal save paths', async () => {
  for (const standalone of [false, true]) for (const host of ['cell', 'formula']) for (const variant of ['classic', 'grid']) {
    await page.goto(baseURL + (standalone ? '?standalone=1' : '')); await expect(grid()).toBeVisible()
    await page.evaluate(value => window.rangeEditorFixture.appearance(false, value), variant); await select('A1:C1')
    const before = await snapshot(), depth = await history(), revision = await page.evaluate(() => window.rangeEditorFixture.revision())
    const requests = await page.evaluate(() => window.rangeEditorFixture.requests())
    const input = host === 'cell' ? page.locator('.canvas-cell-input input, .canvas-cell-input textarea') : page.getByRole('textbox', { name: '公式编辑', exact: true })
    if (host === 'cell') await grid().press('F2')
    if (host === 'formula') await input.focus()
    await input.fill('未提交合并草稿')
    const merge = page.locator('[data-ribbon-item="sheet.menu.merge"]:visible').first().getByRole('button')
    for (const composing of [false, true]) {
      if (composing) {
        await input.dispatchEvent('compositionstart')
        await page.evaluate(value => window.rangeEditorFixture.appearance(true, value), variant)
      }
      await expect(merge).toBeDisabled(); await merge.evaluate(element => element.click())
      for (const id of SHEET_MERGE_COMMAND_IDS) {
        await page.getByTestId('workbench-ribbon').evaluate((element, commandId) => element.__vueParentComponent.emit('execute', commandId), id)
      }
      await expect(input).toHaveValue('未提交合并草稿'); await expect(grid()).not.toBeFocused(); await expect(modal()).toBeHidden()
      assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), depth)
      assert.equal(await page.evaluate(() => window.rangeEditorFixture.revision()), revision)
      assert.deepEqual(await page.evaluate(() => window.rangeEditorFixture.requests()), requests)
      assert.deepEqual(await page.evaluate(() => window.rangeEditorFixture.valueChanges()), [])
    }
    await input.dispatchEvent('compositionend', { data: '未提交合并草稿' }); await expect(merge).toBeDisabled()
    await input.press('Escape'); await expect(grid()).toBeFocused(); await expect(merge).toBeEnabled()
    await select('A1:C1'); await menu('sheet.menu.merge', '全部合并'); await expect(modal()).toBeVisible()
    assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), depth)
    await modal().getByRole('button', { name: '继续合并', exact: true }).click()
    await expect(modal()).toBeHidden(); await expect(grid()).toBeFocused()
    const merged = await snapshot(), cell = merged.sheets[0].cells['0:0']
    assert.equal(cell.value, '首项'); assert.deepEqual(cell.metadata, { vendor: 'kept' })
    assert.deepEqual(cell.richText, before.sheets[0].cells['0:1'].richText)
    assert.equal(merged.sheets[0].cells['0:2'].formula, null)
    assert.deepEqual(merged.sheets[0].mergedRanges, [{ startRow: 0, endRow: 0, startCol: 0, endCol: 2 }])
    assert.equal((await history()).undo, depth.undo + (standalone ? 0 : 1))
    assert.equal((await page.evaluate(() => window.rangeEditorFixture.requests())).length, requests.length + (standalone ? 0 : 1))
    const saved = await page.evaluate(() => window.rangeEditorFixture.save())
    if (standalone) {
      assert.equal((await history()).emits, depth.emits + 1)
      assert.deepEqual(JSON.parse(saved).sheets[0], merged.sheets[0])
      continue
    }
    await command('sheet.command.undo'); assert.deepEqual(await snapshot(), before)
    await command('sheet.command.redo'); assert.deepEqual(await snapshot(), merged)
    await page.evaluate(value => window.rangeEditorFixture.reopen(value), saved); await expect(grid()).toBeVisible()
    assert.deepEqual((await snapshot()).sheets[0], merged.sheets[0])
  }
})

test('range clearing skips filter-hidden rows and processes manually hidden rows using the pre-edit filter scope', async () => {
  await page.evaluate(() => window.rangeEditorFixture.seed('filtered')); await select('A1:A3'); await grid().press('Delete')
  const sheet = (await snapshot()).sheets[0]
  assert.equal(sheet.cells['1:0'].value, 'row 1'); assert.equal(sheet.cells['2:0'].value, null)
  assert.deepEqual(sheet.hiddenRows, [2]); assert.equal((await history()).undo, 1)
})

test('a content revision arriving during confirmation rejects the original request with visible feedback', async () => {
  await select('A1:C1'); await menu('sheet.menu.merge', '全部合并')
  await page.evaluate(() => window.rangeEditorFixture.change())
  await modal().getByRole('button', { name: '继续合并', exact: true }).click()
  await expect(modal().getByRole('alert')).toContainText('工作簿已更改')
  assert.deepEqual((await snapshot()).sheets[0].mergedRanges, []); assert.equal((await history()).undo, 1)
  await modal().getByRole('button', { name: /^取\s*消$/ }).click(); await expect(grid()).toBeFocused()
})

test('a permission change during confirmation never clears the protected contents', async () => {
  await select('A1:C1'); await menu('sheet.menu.merge', '全部合并')
  await page.evaluate(() => window.rangeEditorFixture.protect())
  await modal().getByRole('button', { name: '继续合并', exact: true }).click()
  await expect(modal().getByRole('alert')).toContainText('工作簿已更改')
  assert.equal((await snapshot()).sheets[0].cells['0:1'].value, '首项'); assert.equal((await history()).undo, 0)
  await modal().getByRole('button', { name: /^取\s*消$/ }).click()
  const item = page.locator('[data-ribbon-item="sheet.menu.merge"]:visible').first()
  await expect(item.getByRole('button')).toBeDisabled()
  const before = await snapshot(), depth = await history(), revision = await page.evaluate(() => window.rangeEditorFixture.revision())
  await expect(page.locator('[data-ribbon-item="sheet.command.clear-format"]:visible').first().getByRole('button')).toBeDisabled()
  await page.getByTestId('workbench-ribbon').evaluate(element => element.__vueParentComponent.emit('execute', 'sheet.command.clear-format'))
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), depth)
  assert.equal(await page.evaluate(() => window.rangeEditorFixture.revision()), revision)
})

test('unmerge handles two disjoint selections instead of only the active master', async () => {
  await page.evaluate(() => window.rangeEditorFixture.seed('merged')); await select('A1')
  const point = await page.evaluate(() => window.rangeEditorFixture.rect('E5'))
  await page.keyboard.down('Control'); await page.mouse.click(point.x, point.y); await page.keyboard.up('Control')
  await menu('sheet.menu.merge', '取消合并')
  assert.deepEqual((await snapshot()).sheets[0].mergedRanges, []); assert.equal((await history()).undo, 1)
  assert.equal((await snapshot()).sheets[0].cells['0:1'].style.font.bold, true)
})

test('switching workbooks closes the old confirmation and does not mutate either workbook', async () => {
  await select('A1:C1'); await menu('sheet.menu.merge', '全部合并')
  await page.evaluate(() => window.rangeEditorFixture.switchWorkbook())
  await expect(modal()).toBeHidden(); await expect(grid()).toBeVisible()
  assert.equal((await snapshot()).id, 'range-other'); assert.deepEqual((await snapshot()).sheets[0].mergedRanges, [])
  assert.equal((await history()).undo, 0)
})

test('the controlled confirmation inherits the dark theme in both Ribbon layouts and returns focus after Escape', async () => {
  for (const variant of ['classic', 'grid']) {
    await page.evaluate(value => window.rangeEditorFixture.appearance(true, value), variant)
    await select('A1:C1'); await menu('sheet.menu.merge', '全部合并'); await expect(modal()).toBeVisible()
    const color = await modal().evaluate(element => getComputedStyle(element.querySelector('.ant-modal-container') ?? element.querySelector('.ant-modal-content') ?? element).backgroundColor)
    assert.notEqual(color, 'rgb(255, 255, 255)')
    await modal().press('Escape'); await expect(modal()).toBeHidden(); await expect(grid()).toBeFocused()
  }
  assert.equal((await history()).undo, 0)
})

for (const variant of ['classic', 'grid']) test('standalone ' + variant + ' merge cancellation keeps the actual primary and successful unmerge returns editing to the range start', async () => {
  await page.goto(baseURL + '?standalone=1')
  await page.evaluate(variant => window.rangeEditorFixture.appearance(false, variant), variant)
  await select('A1:C1')
  await grid().press('Tab')
  await menu('sheet.menu.merge', '全部合并')
  const before = await snapshot()
  await modal().getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(grid()).toBeFocused()
  assert.deepEqual(await snapshot(), before)
  assert.equal((await history()).emits, 0)
  await grid().press('F2')
  const input = page.locator('.canvas-cell-input input, .canvas-cell-input textarea')
  await expect(input).toHaveValue('首项')
  await input.press('Escape')
  await menu('sheet.menu.merge', '全部合并')
  await modal().getByRole('button', { name: '继续合并', exact: true }).click()
  await expect(grid()).toBeFocused()
  assert.equal((await history()).emits, 1)
  await menu('sheet.menu.merge', '取消合并')
  assert.equal((await history()).emits, 2)
  assert.deepEqual((await snapshot()).sheets[0].mergedRanges, [])
  await grid().press('F2')
  await expect(input).toHaveValue('首项')
  await input.press('Escape')
  const unmerged = await snapshot()
  await page.evaluate(() => window.rangeEditorFixture.protect())
  const denied = await snapshot(), beforeDenied = await history()
  await expect(page.locator('[data-ribbon-item="sheet.menu.merge"]:visible').first().getByRole('button')).toBeDisabled()
  assert.deepEqual(await snapshot(), denied)
  assert.deepEqual(await history(), beforeDenied)
  assert.equal(unmerged.sheets[0].cells['0:0'].value, '首项')
})

test('standalone confirmation and clear keep explicit rich-text and style reset markers through the parent adapter', async () => {
  await page.goto(baseURL + '?standalone=1'); await expect(grid()).toBeVisible()
  await select('A1:C1'); await menu('sheet.menu.merge', '全部合并')
  await modal().getByRole('button', { name: '继续合并', exact: true }).click(); await expect(grid()).toBeFocused()
  assert.equal((await snapshot()).sheets[0].cells['0:0'].value, '首项'); assert.equal((await snapshot()).sheets[0].cells['0:1'].richText, undefined)
  await select('A1'); await grid().press('Delete')
  assert.equal((await snapshot()).sheets[0].cells['0:0'].richText, undefined)
  await contextClear('清除格式')
  assert.equal((await snapshot()).sheets[0].cells['0:0'].style.font.bold, false)
  assert.deepEqual((await snapshot()).sheets[0].mergedRanges, [])
})

test.each(['classic', 'grid'])('%s single replacement from an unmatched cell follows column order through history and internal reopen', async variant => {
  await page.evaluate(value => { window.rangeEditorFixture.seed('find-column'); window.rangeEditorFixture.appearance(false, value) }, variant)
  await select('B1')
  const before = await snapshot()
  await page.getByRole('tab', { name: '数据', exact: true }).click(); await command('sheet.operation.find')
  const panel = page.getByRole('search'), query = panel.getByRole('textbox', { name: '查找', exact: true }), replacement = panel.getByRole('textbox', { name: '替换', exact: true })
  await expect(panel).toHaveClass(/ant-form-inline/); assert.equal(await panel.evaluate(element => element.tagName), 'FORM')
  const lightBackground = await panel.evaluate(element => getComputedStyle(element).backgroundColor)
  await expect(query).toBeFocused(); await query.fill('alpha'); await replacement.fill('beta')
  await panel.getByRole('combobox', { name: '查找方向', exact: true }).click()
  await page.locator('.ant-select-dropdown:visible').getByText('按列查找', { exact: true }).click()
  await expect(panel).toContainText('2 个匹配项'); await replacement.focus()
  await page.evaluate(value => window.rangeEditorFixture.appearance(true, value), variant)
  await expect.poll(() => panel.evaluate(element => getComputedStyle(element).backgroundColor)).not.toBe(lightBackground)
  await expect(replacement).toBeFocused(); await expect(replacement).toHaveValue('beta'); await expect(query).toHaveValue('alpha')
  assert.deepEqual(await snapshot(), before); assert.equal((await history()).undo, 0)
  await replacement.press('Enter')
  await expect.poll(async () => (await snapshot()).sheets[0].cells['1:1'].value).toBe('beta')
  assert.deepEqual((await snapshot()).sheets[0].cells['1:0'], before.sheets[0].cells['1:0'])
  assert.equal((await history()).undo, 1)
  await query.press('Escape'); await expect(panel).toBeHidden(); await expect(grid()).toBeFocused()
  await page.getByRole('tab', { name: '开始', exact: true }).click(); await command('sheet.command.undo')
  assert.deepEqual((await snapshot()).sheets[0].cells, before.sheets[0].cells)
  await command('sheet.command.redo'); assert.equal((await snapshot()).sheets[0].cells['1:1'].value, 'beta')
  const saved = await page.evaluate(() => window.rangeEditorFixture.save())
  await page.evaluate(value => window.rangeEditorFixture.reopen(value), saved); await select('B1')
  assert.equal((await snapshot()).sheets[0].cells['1:1'].value, 'beta')
  assert.deepEqual((await snapshot()).sheets[0].cells['1:0'], before.sheets[0].cells['1:0'])
})

test.each(['classic', 'grid'])('%s single replacement from an unmatched sheet follows workbook order through history and internal reopen', async variant => {
  await page.evaluate(value => { window.rangeEditorFixture.seed('find-workbook'); window.rangeEditorFixture.appearance(false, value) }, variant)
  await select('A1')
  const before = await snapshot()
  assert.equal(before.activeSheetId, before.sheets[1].id)
  await page.getByRole('tab', { name: '数据', exact: true }).click(); await command('sheet.operation.find')
  const panel = page.getByRole('search'), query = panel.getByRole('textbox', { name: '查找', exact: true }), replacement = panel.getByRole('textbox', { name: '替换', exact: true })
  await expect(query).toBeFocused(); await query.fill('alpha'); await replacement.fill('beta')
  await panel.getByRole('combobox', { name: '查找范围', exact: true }).click()
  await page.locator('.ant-select-dropdown:visible').getByText('工作簿', { exact: true }).click()
  await expect(panel).toContainText('2 个匹配项'); await replacement.focus()
  await page.evaluate(value => window.rangeEditorFixture.appearance(true, value), variant)
  await expect(replacement).toBeFocused(); await expect(replacement).toHaveValue('beta'); await expect(query).toHaveValue('alpha')
  assert.deepEqual(await snapshot(), before); assert.equal((await history()).undo, 0)
  await panel.getByRole('button', { name: '替换', exact: true }).click()
  await expect.poll(async () => (await snapshot()).sheets[2].cells['0:0'].value).toBe('beta')
  assert.deepEqual((await snapshot()).sheets[0].cells, before.sheets[0].cells); assert.deepEqual((await snapshot()).sheets[1].cells, {})
  assert.equal((await history()).undo, 1)
  await panel.getByRole('button', { name: '关闭查找和替换', exact: true }).click(); await expect(panel).toBeHidden(); await expect(grid()).toBeFocused()
  await page.getByRole('tab', { name: '开始', exact: true }).click(); await command('sheet.command.undo')
  assert.deepEqual((await snapshot()).sheets.map(sheet => sheet.cells), before.sheets.map(sheet => sheet.cells))
  await command('sheet.command.redo'); assert.equal((await snapshot()).sheets[2].cells['0:0'].value, 'beta')
  const saved = await page.evaluate(() => window.rangeEditorFixture.save())
  await page.evaluate(value => window.rangeEditorFixture.reopen(value), saved); await select('A1')
  assert.equal((await snapshot()).sheets[2].cells['0:0'].value, 'beta')
  assert.deepEqual((await snapshot()).sheets[0].cells, before.sheets[0].cells); assert.deepEqual((await snapshot()).sheets[1].cells, {})
})

test('Find All lists workbook hits and jumps across sheets without editing content', async () => {
  await page.evaluate(() => window.rangeEditorFixture.seed('find-workbook'))
  await select('A1')
  await page.getByRole('tab', { name: '数据', exact: true }).click(); await command('sheet.operation.find')
  const panel = page.getByRole('search'), query = panel.getByRole('textbox', { name: '查找', exact: true })
  await query.fill('alpha')
  await panel.getByRole('combobox', { name: '查找范围', exact: true }).click()
  await page.locator('.ant-select-dropdown:visible').getByText('工作簿', { exact: true }).click()
  await expect(panel).toContainText('2 个匹配项')
  await panel.getByRole('button', { name: '查找全部', exact: true }).click()
  const results = panel.getByRole('region', { name: '查找结果' })
  const first = results.getByRole('button', { name: '前表!A1 alpha' }), last = results.getByRole('button', { name: '后表!A1 alpha' })
  await expect(first).toBeFocused(); await first.press('End'); await expect(last).toBeFocused(); await last.press('Enter')
  await expect(last).toHaveAttribute('aria-current', 'true')
  assert.equal((await snapshot()).activeSheetId, 'find-after')
  assert.equal((await history()).undo, 0)
  await query.fill('no longer a match')
  await expect(results).toBeHidden()
})

test('cell input selects two independent hyperlink spans and Canvas opens the intended target', async () => {
  await page.evaluate(() => {
    window.rangeEditorFixture.seed('rich-hyperlinks')
    window.openedCellLinks = []
    window.open = url => { window.openedCellLinks.push(url); return null }
  })
  await select('A1')
  for (const [from, arrow, length, label, target] of [
    ['Home', 'ArrowRight', 5, 'First', 'https://example.test/first'],
    ['End', 'ArrowLeft', 6, 'Second', 'https://example.test/second'],
  ]) {
    await grid().press('F2')
    const editor = page.locator('.canvas-cell-input input, .canvas-cell-input textarea')
    await expect(editor).toBeFocused(); await editor.press(from)
    for (let index = 0; index < length; index++) await editor.press(`Shift+${arrow}`)
    await editor.press('Control+k')
    const dialog = page.getByRole('dialog', { name: '插入超链接' })
    await expect(dialog.getByRole('textbox', { name: '显示文字' })).toHaveValue(label)
    await dialog.getByRole('textbox', { name: '链接地址' }).fill(target)
    await dialog.getByRole('textbox', { name: '屏幕提示' }).fill(`${label} tooltip`)
    await dialog.getByRole('button', { name: /^确\s*定$/ }).click()
    await expect(dialog).toBeHidden()
  }
  const current = (await snapshot()).sheets[0].cells['0:0']
  assert.deepEqual(current.richText.map(run => [run.text, run.hyperlink]), [
    ['First', 'https://example.test/first'], ['  /  ', undefined], ['Second', 'https://example.test/second'],
  ])
  for (const offset of [10, 0]) {
    const location = await page.evaluate(value => window.rangeEditorFixture.hyperlinkPoint('A1', value), offset)
    await page.mouse.move(location.x, location.y)
    await expect(page.locator('.canvas-hyperlink-popup')).toContainText(offset === 10 ? 'Second tooltip' : 'First tooltip')
    await page.keyboard.down('Control'); await page.mouse.click(location.x, location.y); await page.keyboard.up('Control')
  }
  assert.deepEqual(await page.evaluate(() => window.openedCellLinks), ['https://example.test/second', 'https://example.test/first'])
  const firstPoint = await page.evaluate(() => window.rangeEditorFixture.hyperlinkPoint('A1', 0))
  await page.mouse.move(firstPoint.x, firstPoint.y)
  await page.locator('.canvas-hyperlink-popup').getByRole('button', { name: '编辑超链接' }).click()
  const edit = page.getByRole('dialog', { name: '编辑超链接' })
  await expect(edit.getByRole('textbox', { name: '链接地址' })).toHaveValue('https://example.test/first')
  await edit.getByRole('textbox', { name: '屏幕提示' }).fill('Edited from popup')
  await edit.getByRole('button', { name: /^确\s*定$/ }).click()
  const edited = (await snapshot()).sheets[0].cells['0:0']
  assert.equal(edited.richText[0].hyperlinkTooltip, 'Edited from popup')
  assert.equal(edited.richText[2].hyperlinkTooltip, 'Second tooltip')
  await expect(grid()).toBeFocused()
})

test.each(['classic', 'grid'])('%s hyperlinks use the active range for restrictions and labels through history and internal reopen', async variant => {
  await page.evaluate(value => { window.rangeEditorFixture.seed('hyperlink-selection'); window.rangeEditorFixture.appearance(false, value) }, variant)
  const before = await snapshot()
  await page.getByRole('tab', { name: /^插\s*入$/ }).click(); await select('A1')
  const formulaPoint = await page.evaluate(() => window.rangeEditorFixture.rect('C1'))
  await page.keyboard.down('Control'); await page.mouse.click(formulaPoint.x, formulaPoint.y); await page.keyboard.up('Control')
  const insert = page.locator('[data-ribbon-item="sheet.operation.insert-hyperlink"]:visible').first().getByRole('button')
  await expect(insert).toBeDisabled(); assert.deepEqual(await snapshot(), before); assert.equal((await history()).undo, 0)
  await select('A1')
  const textPoint = await page.evaluate(() => window.rangeEditorFixture.rect('B1'))
  await page.keyboard.down('Control'); await page.mouse.click(textPoint.x, textPoint.y); await page.keyboard.up('Control')
  await expect(insert).toBeEnabled(); await insert.click()
  const dialog = page.getByRole('dialog', { name: '插入超链接', exact: true })
  await expect(dialog).toBeVisible(); await expect(dialog.locator('.ant-form')).toBeVisible()
  await expect(dialog.getByRole('textbox', { name: '显示文字', exact: true })).toHaveValue('首项')
  const target = dialog.getByRole('textbox', { name: '链接地址', exact: true })
  await target.fill('https://example.test/report')
  await page.evaluate(value => window.rangeEditorFixture.appearance(true, value), variant)
  await expect(target).toBeFocused(); await expect(target).toHaveValue('https://example.test/report')
  await dialog.getByRole('button', { name: /^确\s*定$/ }).click(); await expect(dialog).toBeHidden(); await expect(grid()).toBeFocused()
  await expect.poll(async () => (await snapshot()).sheets[0].cells['0:1'].hyperlink).toBe('https://example.test/report')
  const linked = (await snapshot()).sheets[0].cells['0:1']
  assert.equal(linked.value, '首项'); assert.deepEqual(linked.richText, before.sheets[0].cells['0:1'].richText)
  assert.deepEqual(linked.metadata, before.sheets[0].cells['0:1'].metadata); assert.deepEqual(linked.style, before.sheets[0].cells['0:1'].style)
  assert.deepEqual((await snapshot()).sheets[0].cells['0:0'], before.sheets[0].cells['0:0'])
  assert.deepEqual((await snapshot()).sheets[0].cells['0:2'], before.sheets[0].cells['0:2']); assert.equal((await history()).undo, 1)
  await page.getByRole('tab', { name: '开始', exact: true }).click(); await command('sheet.command.undo')
  assert.deepEqual((await snapshot()).sheets[0].cells, before.sheets[0].cells)
  await command('sheet.command.redo'); assert.deepEqual((await snapshot()).sheets[0].cells['0:1'], linked)
  const saved = await page.evaluate(() => window.rangeEditorFixture.save())
  await page.evaluate(value => window.rangeEditorFixture.reopen(value), saved); await select('B1')
  assert.deepEqual((await snapshot()).sheets[0].cells['0:1'], linked)
  assert.deepEqual((await snapshot()).sheets[0].cells['0:0'], before.sheets[0].cells['0:0'])
  assert.deepEqual((await snapshot()).sheets[0].cells['0:2'], before.sheets[0].cells['0:2'])
})
