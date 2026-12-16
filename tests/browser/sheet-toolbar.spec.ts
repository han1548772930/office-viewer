import { evaluateWorkbench } from './helpers/workbench-runtime'
import { expect, test, type Page, type Locator } from '@playwright/test'
import type { WorkbookModel } from '../../packages/office-studio/src/domain/model'
import { installCanvasFrameProbe, readCanvasFrame } from '../../packages/office-studio/tests/canvas-frame-probe'
type RuntimeModule = typeof import('../../examples/workbench/src/runtime')

const ribbon = (page: Page): Locator => page.getByTestId('workbench-ribbon')
async function state(page: Page): Promise<WorkbookModel> {
  return evaluateWorkbench(page, ({ studio }) => {
    return JSON.parse(JSON.stringify(studio.getWorkbookModel(studio.activeWorkbookId)))
  })
}
async function cell(page: Page, key = '0:0') { const workbook = await state(page); return workbook.sheets.find(sheet => sheet.id === workbook.activeSheetId)?.cells[key] }
async function address(page: Page, text: string) {
  await page.getByRole('textbox', { name: '名称框', exact: true }).fill(text)
  await page.getByRole('textbox', { name: '名称框', exact: true }).press('Enter')
}
async function control(page: Page, name: string, role: 'button' | 'combobox' = 'button'): Promise<Locator> {
  let target = ribbon(page).getByRole(role, { name, exact: true })
  if (await target.count() && await target.isVisible()) return target
  const menu = page.getByRole('dialog', { name: '更多', exact: true })
  if (!await menu.isVisible()) await ribbon(page).getByRole('button', { name: '更多', exact: true }).click()
  target = menu.getByRole(role, { name, exact: true })
  await expect(target).toBeVisible()
  return target
}
async function click(page: Page, name: string) { await (await control(page, name)).click() }
async function format(page: Page, name: string) {
  await click(page, '数字格式')
  await page.getByRole('menu', { name: '数字格式', exact: true }).getByText(name, { exact: true }).click()
}
async function menu(page: Page, name: string, item: string) {
  await click(page, name)
  await page.getByRole('menu', { name, exact: true }).getByRole('menuitem', { name: item, exact: true }).click()
}
async function functionParameters(page: Page, name: string): Promise<Locator> {
  await click(page, '常用与统计')
  await page.getByRole('menu', { name: '常用与统计', exact: true }).getByRole('menuitem', { name: '插入函数', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '插入函数', exact: true })
  await dialog.getByRole('combobox', { name: '函数名称', exact: true }).click()
  await dialog.getByRole('combobox', { name: '函数名称', exact: true }).fill(name)
  const exactFunction = new RegExp(`^${name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')} · `)
  await page.locator('.ant-select-dropdown:visible .ant-select-item-option').filter({ hasText: exactFunction }).click()
  await dialog.getByRole('tab', { name: '参数表达式', exact: true }).click()
  return dialog
}

test.beforeEach(async ({ page }) => {
  await page.addInitScript(() => performance.setResourceTimingBufferSize(10000))
  await page.goto('/')
  await expect(page.getByRole('grid', { name: '工作表画布', exact: true })).toBeVisible()
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const workbook = officeAPI.createWorkbook({ id: 'sheet-toolbar-workbook', name: '格式与顶部交互' })
    const sheet = workbook.getActiveSheet()!
    sheet.getRange('A1:B4').setValues([[1234.5, 10], [.25, 20], [61.5, 30], ['1234.5', 40]])
  })
  await address(page, 'A1')
})

test('cell context note visibility and removal share undo and survive native XLSX reopen', async ({ page }) => {
  const text = 'Notes follow the saved workbook'
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  const menu = page.getByRole('menu', { name: '单元格上下文菜单', exact: true })
  const pinnedNote = page.locator('.cell-note-preview[data-sheet-note="A1"][data-pinned="true"] textarea')
  const countHistory = () => evaluateWorkbench(page, ({ studio }) => studio.editor.history.units[studio.activeWorkbookId!]!.undo.length)
  const activeNote = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveWorkbook()!.getActiveSheet()!.getCellNote(0, 0) ?? null)
  await evaluateWorkbench(page, ({ officeAPI }, value) => officeAPI.getActiveWorkbook()!.getActiveSheet()!.setCellNote(0, 0, { text: value }), text)
  const initial = await countHistory()
  await page.mouse.move(1, 1)
  await expect(pinnedNote).not.toBeVisible()
  await grid.press('Shift+F10')
  await menu.getByRole('menuitem', { name: '显示/隐藏批注', exact: true }).click()
  await expect(pinnedNote).toBeVisible()
  await expect(pinnedNote).toHaveValue(text)
  await expect(grid).toBeFocused()
  expect(await countHistory()).toBe(initial + 1)
  expect((await activeNote())?.visible).toBe(true)

  await grid.press('Shift+F10')
  await menu.getByRole('menuitem', { name: '删除批注', exact: true }).click()
  await expect(pinnedNote).not.toBeVisible()
  expect(await activeNote()).toBeNull()
  expect(await countHistory()).toBe(initial + 2)
  await grid.press('Control+z')
  await expect(pinnedNote).toBeVisible()
  expect((await activeNote())?.visible).toBe(true)
  await grid.press('Control+z')
  await expect(pinnedNote).not.toBeVisible()
  expect((await activeNote())?.visible).toBe(false)
  await grid.press('Control+y')
  await expect(pinnedNote).toBeVisible()

  const snapshot = await state(page)
  const reopened = await page.evaluate(async (model) => {
    const studioResource = performance.getEntriesByType('resource').find(entry => /\/api\/office-studio\.ts(?:\?|$)/u.test(entry.name))
    if (!studioResource) throw new Error('OfficeStudio source module has not loaded')
    const exportUrl = new URL('../services/exportService.ts', studioResource.name).href
    const parserUrl = new URL('../services/wasmAdapter.ts', studioResource.name).href
    const { exportOfficeModel } = await import(exportUrl) as typeof import('../../packages/office-studio/src/services/exportService')
    const { parseOfficeFile } = await import(parserUrl) as typeof import('../../packages/office-studio/src/services/wasmAdapter')
    const exported = await exportOfficeModel('workbook', model)
    const result = await parseOfficeFile(new File([exported.bytes], 'notes-reopen.xlsx'), { unitId: 'notes-reopen' })
    if (result.kind !== 'workbook') throw new Error('Native XLSX reopen did not return a workbook')
    return result.model.sheets[0]?.cellNotes
  }, snapshot)
  expect(reopened?.[0]).toMatchObject({ row: 0, col: 0, text, visible: true })
})

test('history grid and continuous painter preserve data across two applications and cancel on Escape', async ({ page }) => {
  const errors: string[] = []; page.on('pageerror', error => errors.push(error.message))
  const painter = await control(page, '格式刷')
  const undo = ribbon(page).getByRole('button', { name: /^撤\s*销$/ })
  await expect(undo.locator('svg')).toHaveCSS('width', '18px')
  await expect(painter).toHaveText('')
  await click(page, '加粗')
  await painter.dblclick()
  await expect(painter).toHaveAttribute('aria-pressed', 'true')
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  await grid.press('ArrowRight')
  // The shared v1.6.0 painter session commits completed pointer gestures;
  // keyboard selection keeps the session armed without applying a target.
  expect(Boolean((await cell(page, '0:1'))?.style.font.bold)).toBe(false)
  await expect(painter).toHaveAttribute('aria-pressed', 'true')
  const bounds = await grid.boundingBox()
  expect(bounds).not.toBeNull()
  if (!bounds) return
  const points = await page.evaluate(async () => {
    const resources = performance.getEntriesByType('resource')
    const loaded = (suffix: string) => resources.filter(entry => new URL(entry.name).pathname.replace(/\.ts$/, '').endsWith(suffix)).at(-1)!.name
    const { studio } = await import(loaded('/src/runtime')) as RuntimeModule
    const { toExcelWorkbookView } = await import(loaded('/services/excelViewAdapter')) as typeof import('../../packages/office-studio/src/services/excelViewAdapter')
    const { SpreadsheetGeometry } = await import(loaded('/rendering/spreadsheet/layout')) as typeof import('../../packages/office-studio/src/rendering/spreadsheet/layout')
    const sheet = toExcelWorkbookView(studio.getWorkbookModel(studio.activeWorkbookId)!).sheets[0]!
    const scroll = document.querySelector<HTMLElement>('.excel-workbench .canvas-scroll')!, geometry = new SpreadsheetGeometry(sheet)
    const viewport = { width: scroll.clientWidth, height: scroll.clientHeight, scrollLeft: scroll.scrollLeft, scrollTop: scroll.scrollTop, zoom: 1 }
    return [geometry.cellRect(0, 1, viewport), geometry.cellRect(1, 1, viewport)]
      .map(rect => ({ x: rect.x + rect.width / 2, y: rect.y + rect.height / 2 }))
  })
  await page.mouse.click(bounds.x + points[0]!.x, bounds.y + points[0]!.y)
  await expect.poll(async () => (await cell(page, '0:1'))?.style.font.bold).toBe(true)
  await page.mouse.click(bounds.x + points[1]!.x, bounds.y + points[1]!.y)
  await expect.poll(async () => (await cell(page, '1:1'))?.style.font.bold).toBe(true)
  expect((await cell(page, '1:1'))?.value).toBe(20)
  await grid.press('Escape')
  await expect(painter).toHaveAttribute('aria-pressed', 'false')
  await undo.click()
  await expect.poll(async () => Boolean((await cell(page, '1:1'))?.style.font.bold)).toBe(false)
  expect((await cell(page, '0:1'))?.style.font.bold).toBe(true)
  expect(errors).toEqual([])
})

test('View tab separates display and visibility tools and toggles real fullscreen state', async ({ page }) => {
  await ribbon(page).getByRole('tab', { name: '视图', exact: true }).click()
  await expect(ribbon(page).getByRole('group', { name: '显示', exact: true })).toBeVisible()
  await expect(ribbon(page).getByRole('group', { name: '可见性', exact: true })).toBeVisible()
  await expect(ribbon(page).getByRole('button', { name: '冻结窗格', exact: true })).toBeVisible()
  await expect(ribbon(page).getByRole('button', { name: '网格线', exact: true })).toBeVisible()
  await expect(ribbon(page).getByRole('combobox', { name: '缩放', exact: true })).toBeVisible()
  await click(page, '全屏')
  await expect.poll(() => page.evaluate(() => document.fullscreenElement?.classList.contains('excel-workbench') ?? false)).toBe(true)
  await click(page, '全屏')
  await expect.poll(() => page.evaluate(() => document.fullscreenElement === null)).toBe(true)
  await expect(ribbon(page).getByRole('button', { name: /^全\s*屏$/ })).toBeVisible()
})

test('toolbar applies strike, font stepping, vertical alignment and range borders with undo/redo', async ({ page }) => {
  const errors: string[] = []; page.on('pageerror', error => errors.push(error.message))
  await click(page, '删除线')
  await expect.poll(async () => (await cell(page))?.style.font.strike).toBe(true)
  await click(page, '增大字号')
  await expect.poll(async () => (await cell(page))?.style.font.size).toBe(12)
  await click(page, '减小字号')
  await expect.poll(async () => (await cell(page))?.style.font.size).toBe(11)
  await menu(page, '垂直对齐', '底部对齐')
  await expect.poll(async () => (await cell(page))?.style.vertical).toBe('bottom')
  await address(page, 'A1:B2')
  await click(page, '边框选项')
  await page.getByRole('button', { name: '边界外', exact: true }).click()
  await expect.poll(async () => Object.keys((await cell(page))?.style.border ?? {}).sort()).toEqual(['left', 'top'])
  await expect.poll(async () => Object.keys((await cell(page, '1:1'))?.style.border ?? {}).sort()).toEqual(['bottom', 'right'])
  await click(page, '撤销')
  await expect.poll(async () => Object.keys((await cell(page))?.style.border ?? {}).length).toBe(0)
  await click(page, '重做')
  await expect.poll(async () => Object.keys((await cell(page))?.style.border ?? {}).length).toBe(2)
  await click(page, '清除格式')
  await expect.poll(async () => (await cell(page))?.style.font.strike).toBe(false)
  expect((await cell(page))?.value).toBe(1234.5)
  expect(errors).toEqual([])
})

test('format painter applies once to the completed drag range and participates in history', async ({ page }) => {
  await click(page, '加粗')
  await address(page, 'A1')
  await click(page, '格式刷')

  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  const bounds = await grid.boundingBox()
  expect(bounds).not.toBeNull()
  if (!bounds) return
  const points = await page.evaluate(async () => {
    const resources = performance.getEntriesByType('resource')
    const loaded = (suffix: string) => resources.filter(entry => new URL(entry.name).pathname.replace(/\.ts$/, '').endsWith(suffix)).at(-1)!.name
    const { studio } = await import(loaded('/src/runtime')) as RuntimeModule
    const { toExcelWorkbookView } = await import(loaded('/services/excelViewAdapter')) as typeof import('../../packages/office-studio/src/services/excelViewAdapter')
    const { SpreadsheetGeometry } = await import(loaded('/rendering/spreadsheet/layout')) as typeof import('../../packages/office-studio/src/rendering/spreadsheet/layout')
    const sheet = toExcelWorkbookView(studio.getWorkbookModel(studio.activeWorkbookId)!).sheets[0]!
    const scroll = document.querySelector<HTMLElement>('.excel-workbench .canvas-scroll')!, geometry = new SpreadsheetGeometry(sheet)
    return [geometry.cellRect(1, 1, { width: scroll.clientWidth, height: scroll.clientHeight, scrollLeft: scroll.scrollLeft, scrollTop: scroll.scrollTop, zoom: 1 }),
      geometry.cellRect(2, 2, { width: scroll.clientWidth, height: scroll.clientHeight, scrollLeft: scroll.scrollLeft, scrollTop: scroll.scrollTop, zoom: 1 })]
      .map(rect => ({ x: rect.x + rect.width / 2, y: rect.y + rect.height / 2 }))
  })
  const start = { x: bounds.x + points[0]!.x, y: bounds.y + points[0]!.y }, end = { x: bounds.x + points[1]!.x, y: bounds.y + points[1]!.y }
  await page.mouse.move(start.x, start.y)
  await page.mouse.down()
  await page.mouse.move(end.x, end.y, { steps: 4 })
  await page.mouse.up()

  for (const key of ['1:1', '2:1', '1:2', '2:2']) {
    await expect.poll(async () => (await cell(page, key))?.style.font.bold).toBe(true)
  }
  await click(page, '撤销')
  await expect.poll(async () => (await cell(page, '1:1'))?.style.font.bold).not.toBe(true)
  await click(page, '重做')
  await expect.poll(async () => (await cell(page, '2:2'))?.style.font.bold).toBe(true)
})

test('number-format controls change rendered domain display, decimal places and persisted raw values', async ({ page }) => {
  await format(page, '货币')
  await expect.poll(async () => (await cell(page))?.display).toBe('¥1,234.50 ')
  await click(page, '增加小数位')
  await expect.poll(async () => (await cell(page))?.display).toBe('¥1,234.500 ')
  await click(page, '减少小数位')
  await expect.poll(async () => (await cell(page))?.display).toBe('¥1,234.50 ')
  await format(page, '会计')
  await expect.poll(async () => (await cell(page))?.display).toBe('¥ 1,234.50 ')
  await address(page, 'A2')
  await format(page, '百分比')
  await expect.poll(async () => (await cell(page, '1:0'))?.display).toBe('25.00%')
  await address(page, 'A3')
  await format(page, '日期时间')
  await expect.poll(async () => (await cell(page, '2:0'))?.display).toBe('1900-3-1 下午 12:00')
  await address(page, 'A4')
  await format(page, '货币')
  await expect.poll(async () => (await cell(page, '3:0'))?.value).toBe('1234.5')
  await expect.poll(async () => (await cell(page, '3:0'))?.display).toBe('1234.5')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const saved = JSON.parse(JSON.stringify(officeAPI.getActiveWorkbook()!.save())) as WorkbookModel
    officeAPI.disposeUnit(saved.id!)
    officeAPI.createWorkbook(saved)
  })
  await expect.poll(async () => (await cell(page))?.style.numberFormat).toContain('¥')
  expect((await cell(page))?.value).toBe(1234.5)
})

test('narrow Ribbon keeps new format controls executable through overflow and Pro insert controls reachable', async ({ page }) => {
  await page.setViewportSize({ width: 900, height: 900 })
  await click(page, '删除线')
  await expect.poll(async () => (await cell(page))?.style.font.strike).toBe(true)
  await format(page, '货币')
  await expect.poll(async () => (await cell(page))?.display).toBe('¥1,234.50 ')
  await ribbon(page).getByRole('tab', { name: '数据', exact: true }).click()
  await expect(await control(page, '切片器')).toBeDisabled()
  await page.keyboard.press('Escape')
  await evaluateWorkbench(page, async ({ officeAPI }) => {
    const sheet = officeAPI.getActiveWorkbook()!.getActiveSheet()!
    sheet.getRange('D1:E3').setValues([['Region', 'Sales'], ['West', 10], ['East', 20]])
    await sheet.addTable('SalesData', { startRow: 0, endRow: 2, startColumn: 3, endColumn: 4 }, 'sales-table')
  })
  await address(page, 'D2')
  await ribbon(page).getByRole('tab', { name: '数据', exact: true }).click()
  await click(page, '切片器')
  await expect(page.getByRole('dialog', { name: '插入切片器', exact: true })).toBeVisible()
})

test('all functions opens the catalog sidebar and starts the selected uncommitted formula', async ({ page }) => {
  await address(page, 'C1')
  const before = await cell(page, '0:2')
  await ribbon(page).getByRole('tab', { name: '公式', exact: true }).click()
  await menu(page, '常用与统计', '全部函数')
  const catalog = page.getByRole('complementary', { name: '函数', exact: true })
  const search = catalog.getByRole('textbox', { name: '搜索函数', exact: true })
  await expect(search).toBeFocused(); await search.fill('LEFT')
  await catalog.getByRole('menuitem', { name: 'LEFT', exact: true }).click()
  await expect(catalog.getByText('语法', { exact: false })).toContainText('LEFT(')
  await catalog.getByRole('button', { name: /^应\s*用$/ }).click()
  const editor = page.getByRole('textbox', { name: '公式编辑', exact: true })
  await expect(editor).toBeFocused(); await expect(editor).toHaveValue('=LEFT(')
  expect(await cell(page, '0:2')).toEqual(before)
  await editor.press('Escape')
  await expect(catalog).toBeVisible()
  await catalog.getByRole('button', { name: '关闭', exact: true }).click()
  await expect(catalog).toBeHidden()
  await expect(page.getByRole('grid', { name: '工作表画布', exact: true })).toBeFocused()
})

test('the explicit function picker preserves parameter validation and saves the confirmed formula through history', async ({ page }) => {
  await address(page, 'C1')
  await ribbon(page).getByRole('tab', { name: '公式', exact: true }).click()
  await click(page, '常用与统计')
  const commonMenu = page.getByRole('menu', { name: '常用与统计', exact: true })
  await expect(commonMenu.getByRole('menuitem')).toHaveText(['SUMIF', 'SUMAlt+=', 'AVERAGE', 'IF', 'COUNT', 'SIN', 'MAX', '全部函数', '插入函数'])
  await commonMenu.getByRole('menuitem', { name: '插入函数', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '插入函数', exact: true })
  await expect(dialog.getByText('SUM · 求和', { exact: true })).toBeVisible()
  await expect(dialog.locator('.function-description')).toContainText('相加')
  await dialog.getByRole('tab', { name: '参数表达式', exact: true }).click()
  await dialog.getByRole('button', { name: '插入到公式栏', exact: true }).click()
  await expect(dialog.getByRole('alert')).toContainText('请输入函数参数')
  await dialog.getByRole('textbox', { name: '函数参数表达式', exact: true }).fill('A1:A2')
  await dialog.getByRole('button', { name: '插入到公式栏', exact: true }).click()
  await expect(dialog).toBeHidden()
  await expect(page.getByRole('textbox', { name: '公式编辑', exact: true })).toHaveValue('=SUM(A1:A2)')
  expect((await cell(page, '0:2'))?.formula).not.toBe('=SUM(A1:A2)')
  await page.getByRole('button', { name: '确认编辑', exact: true }).click()
  await expect.poll(async () => (await cell(page, '0:2'))?.formula).toBe('=SUM(A1:A2)')
  await expect.poll(async () => (await cell(page, '0:2'))?.value).toBe(1234.75)
  await ribbon(page).getByRole('tab', { name: '开始', exact: true }).click()
  await click(page, '撤销')
  await expect.poll(async () => (await cell(page, '0:2'))?.formula).not.toBe('=SUM(A1:A2)')
  await click(page, '重做')
  await expect.poll(async () => (await cell(page, '0:2'))?.value).toBe(1234.75)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const saved = JSON.parse(JSON.stringify(officeAPI.getActiveWorkbook()!.save())) as WorkbookModel
    officeAPI.disposeUnit(saved.id!)
    officeAPI.createWorkbook(saved)
  })
  await expect.poll(async () => (await cell(page, '0:2'))?.formula).toBe('=SUM(A1:A2)')
  await expect.poll(async () => (await cell(page, '0:2'))?.value).toBe(1234.75)
})

test('function argument fields reject missing required values and commit each confirmed argument', async ({ page }) => {
  await address(page, 'C1')
  await ribbon(page).getByRole('tab', { name: '公式', exact: true }).click()
  const dialog = await functionParameters(page, 'IF')
  await dialog.getByRole('tab', { name: '函数参数', exact: true }).click()
  await dialog.getByRole('button', { name: '插入到公式栏', exact: true }).click()
  await expect(dialog.getByText(/^请输入/).first()).toBeVisible()
  await dialog.getByRole('textbox', { name: /^函数参数 1 / }).fill('A1>0')
  await dialog.getByRole('textbox', { name: /^函数参数 2 / }).fill('"yes"')
  await dialog.getByRole('textbox', { name: /^函数参数 3 / }).fill('"no"')
  await dialog.getByRole('button', { name: '插入到公式栏', exact: true }).click()
  await expect(dialog).toBeHidden()
  await expect(page.getByRole('textbox', { name: '公式编辑', exact: true })).toHaveValue('=IF(A1>0,"yes","no")')
  await page.getByRole('button', { name: '确认编辑', exact: true }).click()
  await expect.poll(async () => (await cell(page, '0:2'))?.value).toBe('yes')
})

test('function categories insert batch totals in one reversible history action and retain the selected source cells', async ({ page }) => {
  await address(page, 'A1:B4')
  const before = await state(page)
  const depth = await evaluateWorkbench(page, ({ studio }) => {
    return studio.editor.history.units[studio.activeWorkbookId]!.undo.length
  })
  await ribbon(page).getByRole('tab', { name: '公式', exact: true }).click()
  await click(page, '常用与统计')
  await page.getByRole('menu', { name: '常用与统计', exact: true }).getByRole('menuitem', { name: /^SUM\s*Alt\+=$/ }).click()
  await expect(page.getByRole('dialog', { name: '插入函数', exact: true })).toBeHidden()
  await expect.poll(async () => (await cell(page, '4:0'))?.formula).toBe('=SUM(A1:A4)')
  await expect.poll(async () => (await cell(page, '4:1'))?.formula).toBe('=SUM(B1:B4)')
  await expect.poll(async () => (await cell(page, '4:1'))?.value).toBe(100)
  expect((await state(page)).sheets[0]!.cells['3:0']?.value).toBe(before.sheets[0]!.cells['3:0']?.value)
  expect(await evaluateWorkbench(page, ({ studio }) => {
    return studio.editor.history.units[studio.activeWorkbookId]!.undo.length
  })).toBe(depth + 1)
  await ribbon(page).getByRole('tab', { name: '开始', exact: true }).click()
  await click(page, '撤销')
  await expect.poll(async () => (await cell(page, '4:0'))?.formula).toBeUndefined()
  await click(page, '重做')
  await expect.poll(async () => (await cell(page, '4:1'))?.value).toBe(100)
})

test('calculation options validates the iteration draft and saves one reversible workbook change', async ({ page }) => {
  await ribbon(page).getByRole('tab', { name: '公式', exact: true }).click()
  await click(page, '计算选项')
  const dialog = page.getByRole('dialog', { name: '计算选项', exact: true })
  const toggle = dialog.getByRole('checkbox', { name: '启用迭代计算', exact: true })
  const count = dialog.getByRole('spinbutton', { name: '最大迭代次数', exact: true })
  const change = dialog.getByRole('spinbutton', { name: '最大误差', exact: true })
  const confirm = dialog.getByRole('button', { name: /^确\s*定$/ })
  await expect(count).toBeDisabled()
  await toggle.check()
  await count.fill('1.5')
  await change.fill('0')
  await confirm.click()
  await expect(dialog.getByText('请输入 1 到 32767 的整数。')).toBeVisible()
  await expect(dialog.getByText('请输入大于 0 的有限数值。')).toBeVisible()
  expect((await state(page)).calculationSettings).toEqual({ iterativeCalculation: false, maxIterations: 100, maxChange: 0.001 })
  await count.fill('12')
  await change.fill('0.0001')
  await confirm.click()
  await expect(dialog).toBeHidden()
  await expect(page.getByRole('grid', { name: '工作表画布', exact: true })).toBeFocused()
  const enabled = { iterativeCalculation: true, maxIterations: 12, maxChange: 0.0001 }
  await expect.poll(async () => (await state(page)).calculationSettings).toEqual(enabled)
  await click(page, '计算选项')
  await count.fill('32768')
  await toggle.uncheck()
  await confirm.click()
  const disabled = { ...enabled, iterativeCalculation: false }
  await expect.poll(async () => (await state(page)).calculationSettings).toEqual(disabled)
  await ribbon(page).getByRole('tab', { name: '开始', exact: true }).click()
  await click(page, '撤销')
  await expect.poll(async () => (await state(page)).calculationSettings).toEqual(enabled)
  await click(page, '重做')
  await expect.poll(async () => (await state(page)).calculationSettings).toEqual(disabled)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const saved = officeAPI.getActiveWorkbook()!.save()
    officeAPI.createWorkbook({ ...saved, id: 'calculation-options-reopened' })
  })
  await expect.poll(async () => (await state(page)).calculationSettings).toEqual(disabled)
})

test('Alt equals opens an uncommitted automatic sum in the formula input and commits through its existing input session', async ({ page }) => {
  await address(page, 'B5')
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  await grid.focus(); await grid.press('Alt+=')
  const formula = page.getByRole('textbox', { name: '公式编辑', exact: true })
  await expect(formula).toHaveValue('=SUM(B1:B4')
  expect((await cell(page, '4:1'))?.formula).toBeUndefined()
  await formula.fill('=SUM(B1:B4)')
  await page.getByRole('button', { name: '确认编辑', exact: true }).click()
  await expect.poll(async () => (await cell(page, '4:1'))?.value).toBe(100)
  await click(page, '撤销')
  await expect.poll(async () => (await cell(page, '4:1'))?.formula).toBeUndefined()
})

test('function categories start automatic range editing while the explicit picker retains scalar and zero-argument parameters', async ({ page }) => {
  // This single UI transaction matrix exercises more than 90 function forms.
  test.setTimeout(600_000)
  await address(page, 'C1')
  await ribbon(page).getByRole('tab', { name: '公式', exact: true }).click()
  await click(page, '数学')
  await page.getByRole('menu', { name: '数学', exact: true }).getByRole('menuitem', { name: 'ABS', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '插入函数', exact: true })
  await expect(dialog).toBeHidden()
  await expect(page.getByRole('textbox', { name: '公式编辑', exact: true })).toHaveValue('=ABS(A1:B1')
  await page.getByRole('button', { name: '取消编辑', exact: true }).click()
  await expect(page.getByRole('button', { name: '确认编辑', exact: true })).toBeDisabled()
  expect((await cell(page, '0:2'))?.formula).toBeUndefined()

  await functionParameters(page, 'IF')
  await expect(dialog.getByText('IF · 条件判断', { exact: true })).toBeVisible()
  await expect(dialog.locator('.function-description')).not.toBeEmpty()
  await dialog.getByRole('textbox', { name: '函数参数表达式', exact: true }).fill('A1>0,"yes","no"')
  await dialog.getByRole('button', { name: '插入到公式栏', exact: true }).click()
  await expect(dialog).toBeHidden()
  await expect(page.getByRole('textbox', { name: '公式编辑', exact: true })).toHaveValue('=IF(A1>0,"yes","no")')
  await page.getByRole('button', { name: '确认编辑', exact: true }).click()
  await expect.poll(async () => (await cell(page, '0:2'))?.value).toBe('yes')
  await ribbon(page).getByRole('tab', { name: '开始', exact: true }).click()
  await click(page, '撤销')
  await expect.poll(async () => (await cell(page, '0:2'))?.formula).toBeUndefined()
  await ribbon(page).getByRole('tab', { name: '公式', exact: true }).click()

  for (const [category, name, label, argumentsText, expected] of [
    ['文本', 'LEFT', '截取左侧文本', '"Univer",3', 'Uni'],
    ['文本', 'MID', '按位置截取文本', '"Univer",2,3', 'niv'],
    ['文本', 'RIGHT', '截取右侧文本', '"Univer",3', 'ver'],
    ['文本', 'VALUE', '文本转数值', '"25%"', 0.25],
    ['逻辑', 'PERCENTOF', '子集占比', '2,5', 0.4],
    ['统计', 'AVEDEV', '平均绝对偏差', '2,4', 1],
    ['统计', 'DEVSQ', '偏差平方和', '2,4', 2],
    ['统计', 'GEOMEAN', '几何平均值', '4,9', 6],
    ['统计', 'HARMEAN', '调和平均值', '2,6', 3],
    ['统计', 'MODE.SNGL', '单一众数', '2,4,4', 4],
    ['日期与时间', 'WEEKDAY', '星期序号', '"2008-2-14",2', 4],
    ['数学', 'DEGREES', '弧度转角度', 'PI()', 180],
    ['数学', 'RADIANS', '角度转弧度', '270', 4.71238898038469],
    ['数学', 'ACOS', '反余弦', '0.5', 1.0471975511965979],
    ['数学', 'ACOSH', '反双曲余弦', '2', 1.3169578969248166],
    ['数学', 'ACOT', '反余切', '-2', 2.677945044588987],
    ['数学', 'ACOTH', '反双曲余切', '2', 0.5493061443340549],
    ['数学', 'ASIN', '反正弦', '0.5', 0.5235987755982989],
    ['数学', 'ASINH', '反双曲正弦', '10', 2.99822295029797],
    ['数学', 'ATAN', '反正切', '1', 0.7853981633974483],
    ['数学', 'ATANH', '反双曲正切', '0.5', 0.5493061443340548],
    ['数学', 'SIN', '正弦', '1', 0.8414709848078965],
    ['数学', 'COS', '余弦', '1', 0.5403023058681398],
    ['数学', 'TAN', '正切', '1', 1.5574077246549023],
    ['数学', 'COT', '余切', '1', 0.642092615934331],
    ['数学', 'SEC', '正割', '1', 1.8508157176809255],
    ['数学', 'CSC', '余割', '1', 1.188395105778121],
    ['数学', 'SINH', '双曲正弦', '1', 1.1752011936438014],
    ['数学', 'COSH', '双曲余弦', '1', 1.5430806348152437],
    ['数学', 'TANH', '双曲正切', '1', 0.7615941559557649],
    ['数学', 'COTH', '双曲余切', '1', 1.3130352854993315],
    ['数学', 'SECH', '双曲正割', '1', 0.6480542736638855],
    ['数学', 'CSCH', '双曲余割', '1', 0.8509181282393216],
    ['数学', 'EXP', '自然指数', '1', 2.718281828459045],
    ['数学', 'LN', '自然对数', 'EXP(3)', 3],
    ['数学', 'LOG', '指定底数对数', '8,2', 3],
    ['数学', 'LOG10', '常用对数', '100000', 5],
    ['数学', 'SIGN', '数值符号', '-10', -1],
    ['数学', 'ATAN2', '坐标反正切', '4,3', 0.6435011087932844],
    ['数学', 'EVEN', '向外取偶数', '1.5', 2],
    ['数学', 'ODD', '向外取奇数', '1.5', 3],
    ['数学', 'QUOTIENT', '整数商', '5,2', 2],
    ['数学', 'SQRTPI', 'π 倍数的平方根', '1', 1.7724538509055159],
    ['数学', 'FACT', '阶乘', '5', 120],
    ['数学', 'FACTDOUBLE', '双阶乘', '6', 48],
    ['数学', 'COMBIN', '组合数', '8,2', 28],
    ['数学', 'COMBINA', '可重复组合数', '8,2', 36],
    ['数学', 'ROUND', '四舍五入', '2.15,1.9', 2.2],
    ['数学', 'ROUNDBANK', '舍入到最近偶数', '2.345,2', 2.34],
    ['数学', 'ROUNDDOWN', '向零舍入', '3.2,0', 3],
    ['数学', 'ROUNDUP', '向外舍入', '3.2,0', 4],
    ['数学', 'TRUNC', '截去小数', '0.45,1', 0.4],
    ['数学', 'CEILING', '向上舍入到倍数', '2.5,1', 3],
    ['数学', 'CEILING.MATH', '按方向向上舍入', '-5.5,2,-1', -6],
    ['数学', 'CEILING.PRECISE', '向上舍入到绝对倍数', '4.3,2', 6],
    ['数学', 'FLOOR', '向下舍入到倍数', '3.7,2', 2],
    ['数学', 'FLOOR.MATH', '按方向向下舍入', '-5.5,2,-1', -4],
    ['数学', 'FLOOR.PRECISE', '向下舍入到绝对倍数', '-3.2,-1', -4],
    ['数学', 'ISO.CEILING', 'ISO 向上舍入', '-4.3,2', -4],
    ['数学', 'GCD', '最大公约数', '5,2', 1],
    ['数学', 'LCM', '最小公倍数', '5,2', 10],
    ['数学', 'MULTINOMIAL', '多项式系数', '5,2', 21],
    ['数学', 'MROUND', '舍入到最近倍数', '10,3', 9],
    ['数学', 'ABS', '绝对值', '"-5"', 5],
    ['数学', 'SQRT', '平方根', '"16"', 4],
    ['数学', 'INT', '向下取整', '5.999999999999999', 6],
    ['数学', 'MOD', '余数', '"5","2"', 1],
    ['数学', 'POWER', '乘方', '"5","2"', 25],
    ['数学', 'SUMSQ', '平方和', '3,4', 25],
    ['数学', 'SUMX2MY2', '平方差之和', '3,4', -7],
    ['数学', 'SUMX2PY2', '平方和之和', '3,4', 25],
    ['数学', 'SUMXMY2', '差平方之和', '3,4', 1],
    ['数学', 'SUMPRODUCT', '乘积求和', '3,4', 12],
    ['数学', 'SERIESSUM', '幂级数求和', '2,1,1,3', 6],
    ['数学', 'ARABIC', '罗马数字转数值', '"MCMXII"', 1912],
    ['数学', 'ROMAN', '数值转罗马数字', '499,0', 'CDXCIX'],
    ['数学', 'BASE', '数值转进制文本', '15,2,10', '0000001111'],
    ['数学', 'DECIMAL', '进制文本转数值', '"FF",16', 255],
    ['数学', 'RANDBETWEEN', '区间随机整数', '7,7', 7],
    ['数学', 'MDETERM', '矩阵行列式', '5', 5],
    ['信息', 'ERROR.TYPE', '错误类型编号', '"#NULL!"', 1],
    ['信息', 'ISBETWEEN', '检查区间', '7.9,1.2,12.45', true],
    ['信息', 'ISDATE', '检查日期和时间', '"2012-2-2"', true],
    ['信息', 'N', '值转数值', '7', 7],
    ['信息', 'TYPE', '值类型编号', 'A1', 1],
    ['信息', 'ISREF', '检查引用', 'A1', true],
    ['信息', 'ISEVEN', '检查偶数', '2.5', true],
    ['信息', 'ISODD', '检查奇数', '-3.9', true],
    ['信息', 'ISFORMULA', '检查公式', 'A1', false],
    ['信息', 'SHEET', '工作表序号', 'A1', 1],
    ['信息', 'ISEMAIL', '检查邮件地址', '"developer@univer.ai"', true],
    ['信息', 'ISURL', '检查网址', '"univer.ai"', true],
  ] as const) {
    await functionParameters(page, name)
    await expect(dialog.getByText(`${name} · ${label}`, { exact: true })).toBeVisible()
    await expect(dialog.locator('.function-description')).not.toBeEmpty()
    await dialog.getByRole('textbox', { name: '函数参数表达式', exact: true }).fill(argumentsText)
    await dialog.getByRole('button', { name: '插入到公式栏', exact: true }).click()
    await expect(page.getByRole('textbox', { name: '公式编辑', exact: true })).toHaveValue(`=${name}(${argumentsText})`)
    expect((await cell(page, '0:2'))?.formula).toBeUndefined()
    await page.getByRole('button', { name: '确认编辑', exact: true }).click()
    if (typeof expected === 'number') await expect.poll(async () => (await cell(page, '0:2'))?.value).toBeCloseTo(expected, 12)
    if (typeof expected !== 'number') await expect.poll(async () => (await cell(page, '0:2'))?.value).toBe(expected)
    await ribbon(page).getByRole('tab', { name: '开始', exact: true }).click()
    await click(page, '撤销')
    await expect.poll(async () => (await cell(page, '0:2'))?.formula).toBeUndefined()
    await ribbon(page).getByRole('tab', { name: '公式', exact: true }).click()
  }

  for (const name of ['TRUE', 'FALSE', 'NOW', 'TODAY', 'NA', 'PI', 'RAND', 'SHEETS']) {
    await functionParameters(page, name)
    await dialog.getByRole('button', { name: '插入到公式栏', exact: true }).click()
    await expect(dialog).toBeHidden()
    await expect(page.getByRole('textbox', { name: '公式编辑', exact: true })).toHaveValue(`=${name}()`)
    if (name === 'PI' || name === 'SHEETS') {
      await page.getByRole('button', { name: '确认编辑', exact: true }).click()
      await expect.poll(async () => (await cell(page, '0:2'))?.value).toBe(name === 'PI' ? Math.PI : 1)
      await ribbon(page).getByRole('tab', { name: '开始', exact: true }).click()
      await click(page, '撤销')
      await expect.poll(async () => (await cell(page, '0:2'))?.formula).toBeUndefined()
      await ribbon(page).getByRole('tab', { name: '公式', exact: true }).click()
      continue
    }
    if (name === 'RAND') {
      await page.getByRole('button', { name: '确认编辑', exact: true }).click()
      await expect.poll(async () => (await cell(page, '0:2'))?.value).toBeGreaterThanOrEqual(0)
      await expect.poll(async () => (await cell(page, '0:2'))?.value).toBeLessThan(1)
      await ribbon(page).getByRole('tab', { name: '开始', exact: true }).click()
      await click(page, '撤销')
      await expect.poll(async () => (await cell(page, '0:2'))?.formula).toBeUndefined()
      await ribbon(page).getByRole('tab', { name: '公式', exact: true }).click()
      continue
    }
    await page.getByRole('button', { name: '取消编辑', exact: true }).click()
    expect((await cell(page, '0:2'))?.formula).toBeUndefined()
  }
})

test('information menu evaluates its selected predicate through editing, history and reopening', async ({ page }) => {
  await address(page, 'C1')
  await ribbon(page).getByRole('tab', { name: '公式', exact: true }).click()
  await click(page, '信息')
  const functions = page.getByRole('menu', { name: '信息', exact: true })
  await expect(functions.getByRole('menuitem')).toHaveText([
    'ERROR.TYPE', 'ISBETWEEN', 'ISBLANK', 'ISDATE', 'ISEMAIL', 'ISERR', 'ISERROR', 'ISEVEN', 'ISFORMULA', 'ISLOGICAL', 'ISNA', 'ISNONTEXT', 'ISNUMBER', 'ISODD', 'ISREF', 'ISTEXT', 'ISURL', 'N', 'NA', 'SHEET', 'SHEETS', 'TYPE', 'CELL',
  ])
  await functions.getByRole('menuitem', { name: 'ISERROR', exact: true }).click()
  await expect(page.getByRole('textbox', { name: '公式编辑', exact: true })).toHaveValue('=ISERROR(A1:B1')
  await page.getByRole('button', { name: '取消编辑', exact: true }).click()
  await functionParameters(page, 'ISERROR')
  const dialog = page.getByRole('dialog', { name: '插入函数', exact: true })
  await expect(dialog.getByText('ISERROR · 检查错误', { exact: true })).toBeVisible()
  await dialog.getByRole('textbox', { name: '函数参数表达式', exact: true }).fill('1/0')
  await dialog.getByRole('button', { name: '插入到公式栏', exact: true }).click()
  await expect(page.getByRole('textbox', { name: '公式编辑', exact: true })).toHaveValue('=ISERROR(1/0)')
  expect((await cell(page, '0:2'))?.formula).toBeUndefined()
  await page.getByRole('button', { name: '确认编辑', exact: true }).click()
  await expect.poll(async () => (await cell(page, '0:2'))?.value).toBe(true)
  await expect.poll(async () => (await cell(page, '0:2'))?.cachedDataType).toBe('boolean')
  await ribbon(page).getByRole('tab', { name: '开始', exact: true }).click()
  await click(page, '撤销')
  await expect.poll(async () => (await cell(page, '0:2'))?.formula).toBeUndefined()
  await click(page, '重做')
  await expect.poll(async () => (await cell(page, '0:2'))?.value).toBe(true)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const saved = JSON.parse(JSON.stringify(officeAPI.getActiveWorkbook()!.save())) as WorkbookModel
    officeAPI.disposeUnit(saved.id!)
    officeAPI.createWorkbook(saved)
  })
  await expect.poll(async () => (await cell(page, '0:2'))?.formula).toBe('=ISERROR(1/0)')
  await expect.poll(async () => (await cell(page, '0:2'))?.value).toBe(true)
})

test('formula insertion retains its original target while menus follow the whole selection permission', async ({ page }) => {
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const saved = JSON.parse(JSON.stringify(officeAPI.getActiveWorkbook()!.save())) as WorkbookModel
    saved.sheets[0]!.rangeProtectionRules = [{ id: 'formula-locked', permissionId: 'formula-locked-permission', ownerUserId: 'owner',
      editState: 'onlyMe', viewState: 'othersCanView', allowedUserIds: [],
      ranges: [{ startRow: 0, endRow: 0, startCol: 3, endCol: 3 }] }]
    officeAPI.disposeUnit(saved.id!)
    officeAPI.createWorkbook(saved)
  })
  await address(page, 'C1')
  await ribbon(page).getByRole('tab', { name: '公式', exact: true }).click()
  await functionParameters(page, 'ABS')
  const dialog = page.getByRole('dialog', { name: '插入函数', exact: true })
  await dialog.getByRole('textbox', { name: '函数参数表达式', exact: true }).fill('-5')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('C1:D1').activate()
  })
  await expect(dialog.getByRole('textbox', { name: '函数参数表达式', exact: true })).toBeEnabled()
  await expect(dialog.getByRole('button', { name: '插入到公式栏', exact: true })).toBeEnabled()
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(ribbon(page).getByRole('button', { name: /^数\s*学$/ })).toBeDisabled()
  await expect(ribbon(page).getByRole('button', { name: '编辑公式', exact: true })).toBeDisabled()
  expect((await cell(page, '0:2'))?.formula).toBeUndefined()
  await address(page, 'C1')
  await expect(ribbon(page).getByRole('button', { name: /^数\s*学$/ })).toBeEnabled()
})

test('Data Ribbon applies STOP validation and blocks invalid cell entry without changing the model', async ({ page }) => {
  await address(page, 'A1:A2')
  await ribbon(page).getByRole('tab', { name: '数据', exact: true }).click()
  await click(page, '数据验证')

  await page.getByRole('menuitem', { name: '管理验证规则', exact: true }).click()
  const panel = page.getByRole('complementary', { name: '数据验证', exact: true })
  await expect(panel).toBeVisible()
  expect((await state(page)).sheets[0]?.dataValidations ?? []).toHaveLength(0)
  // An empty selection opens an uncommitted rule draft.
  await expect(panel.locator('#sheet-validation-range')).toHaveValue('A1:A2')
  await panel.locator('#sheet-validation-type').click()
  await page.locator('.ant-select-dropdown:visible').getByText('整数', { exact: true }).click()
  await panel.locator('#sheet-validation-operator').click()
  await page.locator('.ant-select-dropdown:visible').getByText('大于', { exact: true }).click()
  await panel.getByRole('textbox', { name: '数据验证规则值', exact: true }).fill('10')
  await panel.getByRole('button', { name: /应\s*用/ }).click()
  await expect(panel.getByRole('button', { name: '添加规则', exact: true })).toBeVisible()
  await expect.poll(async () => (await state(page)).sheets[0]?.dataValidations?.length).toBe(1)

  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  const cellEditor = page.locator('.canvas-cell-input input')
  await address(page, 'A1')
  await grid.press('7')
  await cellEditor.fill('12')
  await cellEditor.press('Enter')
  await expect.poll(async () => (await cell(page, '0:0'))?.value).toBe(12)

  await address(page, 'A2')
  await grid.press('5')
  await cellEditor.fill('5')
  await cellEditor.press('Enter')
  await expect(page.getByRole('alert')).toContainText('数据验证失败')
  await expect.poll(async () => (await cell(page, '1:0'))?.value).toBe(0.25)
})

test('data-validation cell popup replaces the input draft and retains list choices after save/reopen', async ({ page }) => {
  await address(page, 'B1:B2')
  await ribbon(page).getByRole('tab', { name: '数据', exact: true }).click()
  await click(page, '数据验证')
  await page.getByRole('menuitem', { name: '管理验证规则', exact: true }).click()
  const panel = page.getByRole('complementary', { name: '数据验证', exact: true })
  await expect(panel).toBeVisible()
  expect((await state(page)).sheets[0]?.dataValidations ?? []).toHaveLength(0)
  await panel.locator('#sheet-validation-type').click()
  await page.locator('.ant-select-dropdown:visible').getByText('下拉列表', { exact: true }).click()
  await panel.getByRole('textbox', { name: '数据验证列表选项', exact: true }).fill('Draft,Review,Approved')
  await panel.getByRole('button', { name: /应\s*用/ }).click()
  await expect(panel.getByRole('button', { name: '添加规则', exact: true })).toBeVisible()

  await address(page, 'B1')
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  await grid.press('A')
  const input = page.locator('.canvas-cell-input')
  await expect(input).toHaveCSS('border-top-left-radius', '0px')
  await expect(input).not.toHaveCSS('border-top-color', 'rgba(0, 0, 0, 0)')
  const cellEditor = input.locator('input')
  await expect(cellEditor).toBeFocused()
  await expect(input).toHaveCSS('outline-style', 'none')
  await expect(cellEditor).toHaveCSS('outline-style', 'none')
  await cellEditor.press('Alt+ArrowDown')
  const popup = page.getByRole('dialog', { name: '选择列表项 B1', exact: true })
  await expect(popup.getByRole('checkbox', { name: 'Draft', exact: true })).toBeVisible()
  await popup.getByRole('checkbox', { name: 'Draft', exact: true }).click()
  await expect.poll(async () => (await cell(page, '0:1'))?.value).toBe('Draft')

  await evaluateWorkbench(page, ({ officeAPI }) => {
    const saved = JSON.parse(JSON.stringify(officeAPI.getActiveWorkbook()!.save())) as WorkbookModel
    officeAPI.disposeUnit(saved.id!)
    officeAPI.createWorkbook(saved)
  })
  await address(page, 'B1')
  await grid.press('A')
  await expect(page.locator('.canvas-cell-input input')).toBeVisible()
  await page.locator('.canvas-cell-input input').press('Alt+ArrowDown')
  await expect(popup.getByRole('checkbox', { name: 'Draft', exact: true })).toBeChecked()
})

test('validation picks a sheet range into the draft before applying it to the existing rule', async ({ page }) => {
  const pageErrors: string[] = []
  page.on('pageerror', error => pageErrors.push(error.message))
  await address(page, 'A1')
  await ribbon(page).getByRole('tab', { name: '数据', exact: true }).click()
  await click(page, '数据验证')
  await page.getByRole('menuitem', { name: '管理验证规则', exact: true }).click()
  const panel = page.getByRole('complementary', { name: '数据验证', exact: true })
  await panel.locator('#sheet-validation-type').click()
  await page.locator('.ant-select-dropdown:visible').getByText('整数', { exact: true }).click()
  await panel.locator('#sheet-validation-operator').click()
  await page.locator('.ant-select-dropdown:visible').getByText('大于', { exact: true }).click()
  await panel.getByRole('textbox', { name: '数据验证规则值', exact: true }).fill('10')
  await panel.getByRole('button', { name: /应\s*用/ }).click()
  await panel.locator('.validation-rule-main').click()
  const picker = panel.locator('[data-pick-target="range"]')
  const firstRule = async () => (await state(page)).sheets[0]?.dataValidations?.[0]
  const original = await firstRule()
  expect(original?.id).toBeTruthy()
  await picker.click()
  await address(page, 'D4:E5')
  await expect(panel.getByRole('textbox', { name: '画布选区' })).toHaveValue('D4:E5')
  await panel.getByRole('button', { name: '使用选区' }).click()
  await expect(picker).toBeFocused()
  await expect(panel.locator('#sheet-validation-range')).toHaveValue('D4:E5')
  expect(await firstRule()).toEqual(original)
  await panel.getByRole('button', { name: /应\s*用/ }).click()
  await expect.poll(firstRule).toMatchObject({ id: original!.id, ranges: [{ startRow: 3, startCol: 3, endRow: 4, endCol: 4 }] })
  expect(pageErrors).toEqual([])
})

test('text rotation, vertical text and shrink-to-fit redraw and participate in undo/redo', async ({ page }) => {
  await page.evaluate(installCanvasFrameProbe, '.canvas-surface canvas')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('A1').setValues([['A long heading that should be compressed to fit this worksheet column']])
  })
  await address(page, 'A1')
  const canvas = page.locator('.canvas-surface canvas')
  await expect(canvas).toBeVisible()
  const frame = async () => {
    const result = await readCanvasFrame(canvas)
    expect(result.distinctColors).toBeGreaterThan(5)
    return result.digest
  }
  const initialPixels = await frame()

  await menu(page, '文字方向', '向左旋转 45°')
  await expect.poll(async () => (await cell(page))?.style.rotation).toBe(-45)
  const rotatedPixels = await frame()
  expect(rotatedPixels).not.toBe(initialPixels)
  await click(page, '撤销')
  await expect.poll(async () => (await cell(page))?.style.rotation ?? 0).toBe(0)
  expect(await frame()).toBe(initialPixels)
  await click(page, '重做')
  await expect.poll(async () => (await cell(page))?.style.rotation).toBe(-45)
  expect(await frame()).toBe(rotatedPixels)

  await menu(page, '文字方向', '竖排文字')
  await expect.poll(async () => (await cell(page))?.style.rotationVertical).toBe(true)
  const verticalPixels = await frame()
  expect(verticalPixels).not.toBe(rotatedPixels)
  await click(page, '撤销')
  await expect.poll(async () => (await cell(page))?.style.rotationVertical ?? false).toBe(false)
  expect(await frame()).toBe(rotatedPixels)
  await click(page, '重做')
  await expect.poll(async () => (await cell(page))?.style.rotationVertical).toBe(true)
  expect(await frame()).toBe(verticalPixels)

  await menu(page, '自动换行', '自动换行')
  await expect.poll(async () => (await cell(page))?.style.wrap).toBe(true)
  const shrink = await control(page, '缩小字体填充')
  await expect(shrink).toBeDisabled()
  await click(page, '撤销')
  await expect.poll(async () => (await cell(page))?.style.wrap ?? false).toBe(false)
  await click(page, '重做')
  await expect.poll(async () => (await cell(page))?.style.wrap).toBe(true)
  await menu(page, '自动换行', '溢出')
  await expect.poll(async () => (await cell(page))?.style.wrap).toBe(false)
  await menu(page, '文字方向', '卧式')
  await expect.poll(async () => (await cell(page))?.style.rotationVertical ?? false).toBe(false)
  const horizontalPixels = await frame()
  await click(page, '缩小字体填充')
  await expect.poll(async () => (await cell(page))?.style.shrinkToFit).toBe(true)
  const fittedPixels = await frame()
  expect(fittedPixels).not.toBe(horizontalPixels)
  await click(page, '撤销')
  await expect.poll(async () => (await cell(page))?.style.shrinkToFit ?? false).toBe(false)
  expect(await frame()).toBe(horizontalPixels)
  await click(page, '重做')
  await expect.poll(async () => (await cell(page))?.style.shrinkToFit).toBe(true)
  expect(await frame()).toBe(fittedPixels)
})

test('cell links use the keyboard context menu, Canvas preview and a single undoable removal', async ({ page }) => {
  const url = 'https://example.test/reports/weekly', label = 'Weekly'
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  const context = page.getByRole('menu', { name: '单元格上下文菜单', exact: true })
  const popup = page.locator('.canvas-hyperlink-popup')
  const history = () => evaluateWorkbench(page, ({ studio }) => studio.editor.history.units[studio.activeWorkbookId!]!.undo.length)
  await page.context().grantPermissions(['clipboard-read', 'clipboard-write'])
  await address(page, 'C1')
  await grid.press('Shift+F10')
  await expect(context).toBeVisible()
  await page.keyboard.press('Escape')
  await expect(grid).toBeFocused()
  const initial = await history()
  await grid.press('Shift+F10')
  await context.getByRole('menuitem', { name: '添加链接', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '插入超链接' })
  await dialog.getByLabel('链接地址').fill(url)
  await expect(dialog.getByLabel('显示文字')).toHaveValue(url)
  await dialog.getByLabel('显示文字').fill(label)
  await dialog.getByRole('button', { name: /^确\s*认$/ }).click()
  await expect(dialog).not.toBeVisible()
  await expect.poll(async () => (await cell(page, '0:2'))?.hyperlink).toBe(url)
  expect(await history()).toBe(initial + 1)
  const position = await page.evaluate(async () => {
    const resources = performance.getEntriesByType('resource')
    const loaded = (suffix: string) => resources.filter(entry => new URL(entry.name).pathname.replace(/\.ts$/, '').endsWith(suffix)).at(-1)!.name
    const { studio } = await import(loaded('/src/runtime')) as RuntimeModule
    const { toExcelWorkbookView } = await import(loaded('/services/excelViewAdapter')) as typeof import('../../packages/office-studio/src/services/excelViewAdapter')
    const { SpreadsheetGeometry } = await import(loaded('/rendering/spreadsheet/layout')) as typeof import('../../packages/office-studio/src/rendering/spreadsheet/layout')
    const sheet = toExcelWorkbookView(studio.getWorkbookModel(studio.activeWorkbookId)!).sheets[0]!
    const scroll = document.querySelector<HTMLElement>('.excel-workbench .canvas-scroll')!
    const rect = new SpreadsheetGeometry(sheet).cellRect(0, 2, { width: scroll.clientWidth, height: scroll.clientHeight,
      scrollLeft: scroll.scrollLeft, scrollTop: scroll.scrollTop, zoom: 1 })
    return { x: rect.x + 10, y: rect.y + rect.height / 2 }
  })
  const preview = async () => {
    await page.mouse.move(1, 1)
    await grid.hover({ position })
    await expect(popup).toBeVisible()
  }
  await preview()
  await popup.getByRole('button', { name: '复制', exact: true }).click()
  await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toBe(url)
  expect(await history()).toBe(initial + 1)
  await preview()
  await popup.getByRole('button', { name: '编辑', exact: true }).click()
  const edit = page.getByRole('dialog', { name: '编辑超链接' })
  await expect(edit.getByLabel('链接地址')).toHaveValue(url)
  await page.keyboard.press('Escape')
  await expect(edit).not.toBeVisible()
  await preview()
  await popup.getByRole('button', { name: '取消链接', exact: true }).click()
  await expect.poll(async () => (await cell(page, '0:2'))?.hyperlink).toBeNull()
  expect((await cell(page, '0:2'))?.value).toBe(label)
  expect(await history()).toBe(initial + 2)
  await grid.press('Control+z')
  await expect.poll(async () => (await cell(page, '0:2'))?.hyperlink).toBe(url)
  const reopened = await page.evaluate(async model => {
    const source = performance.getEntriesByType('resource').find(entry => /\/api\/office-studio\.ts(?:\?|$)/u.test(entry.name))!
    const { exportOfficeModel } = await import(new URL('../services/exportService.ts', source.name).href) as typeof import('../../packages/office-studio/src/services/exportService')
    const { parseOfficeFile } = await import(new URL('../services/wasmAdapter.ts', source.name).href) as typeof import('../../packages/office-studio/src/services/wasmAdapter')
    const exported = await exportOfficeModel('workbook', model)
    const result = await parseOfficeFile(new File([exported.bytes], 'links.xlsx'), { unitId: 'reopened-links' })
    if (result.kind !== 'workbook') throw new Error('Expected a workbook after XLSX reopen')
    return result.model.sheets[0]?.cells['0:2']
  }, await state(page))
  expect(reopened).toMatchObject({ value: label, hyperlink: url })
  await grid.press('Control+y')
  await expect.poll(async () => (await cell(page, '0:2'))?.hyperlink).toBeNull()
})

test('a stale hyperlink editor cannot write to a newly activated workbook', async ({ page }) => {
  await address(page, 'C1')
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  await grid.press('Control+k')
  const editor = page.getByRole('dialog', { name: '插入超链接' })
  await editor.getByLabel('链接地址').fill('https://example.test/old')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.createWorkbook({ id: 'other-link-book', sheets: [{ id: 'another', name: 'Another' }] })
  })
  await expect(editor).not.toBeVisible()
  const values = await evaluateWorkbench(page, ({ studio }) => ['sheet-toolbar-workbook', 'other-link-book'].map(id =>
    studio.getWorkbookModel(id)?.sheets[0]?.cells['0:2']?.hyperlink ?? null))
  expect(values).toEqual([null, null])
})

test('anchored link form follows the frozen row, hides behind the split and restores the draft', async ({ page }) => {
  await page.setViewportSize({ width: 1440, height: 900 })
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  const scroll = grid.locator('.canvas-scroll')
  const dialog = page.getByRole('dialog', { name: '插入超链接' })
  const anchor = grid.locator('[data-sheet-link-cell="C1"]')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.getActiveWorkbook()!.getActiveSheet()!.setFreeze({ rows: 1, columns: 1 })
  })
  await address(page, 'C1')
  await grid.press('Control+k')
  await expect(dialog).toBeVisible()
  await expect(dialog.getByLabel('显示文字')).toBeFocused()
  await expect.poll(async () => (await dialog.boundingBox())?.width).toBeCloseTo(296, 0)
  const original = (await anchor.boundingBox())!, popup = (await dialog.boundingBox())!
  expect(popup.y).toBeGreaterThanOrEqual(original.y + original.height - 1)
  const draft = 'https://example.test/keep-me'
  await dialog.getByLabel('链接地址').fill(draft)
  await scroll.evaluate(el => el.scrollTo(24, 200))
  await expect.poll(async () => (await anchor.boundingBox())?.x).toBeCloseTo(original.x - 24, 0)
  expect((await anchor.boundingBox())!.y).toBeCloseTo(original.y, 0)
  await expect.poll(async () => (await dialog.boundingBox())?.x).toBeCloseTo(popup.x - 24, 0)
  await scroll.evaluate(el => el.scrollTo(700, 200))
  await expect(dialog).not.toBeVisible()
  await scroll.evaluate(el => el.scrollTo(0, 0))
  await expect(dialog.getByLabel('链接地址')).toHaveValue(draft)
  await dialog.getByLabel('链接地址').press('Escape')
  await expect(grid).toBeFocused()
  expect((await cell(page, '0:2'))?.hyperlink).toBeFalsy()
  await grid.press('Control+k')
  await expect(dialog).toBeVisible()
  await page.getByRole('textbox', { name: '名称框', exact: true }).click()
  await expect(dialog).not.toBeVisible()
  await expect(page.getByRole('textbox', { name: '名称框', exact: true })).toBeFocused()
})

test('a rotated cell lists both same-address links and removes only the requested text range', async ({ page }) => {
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  const previews = page.locator('.canvas-hyperlink-popup')
  const links = () => evaluateWorkbench(page, ({ officeAPI }) =>
    officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('C3').getRichTextHyperLinks().map(link => ({ id: link.id, display: link.display })))
  await evaluateWorkbench(page, async ({ officeAPI }) => {
    const range = officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('C3')
    range.setValue('One Two')
    await range.setRichTextHyperLink({ start: 0, end: 3 }, 'https://example.test/shared')
    await range.setRichTextHyperLink({ start: 4, end: 7 }, 'https://example.test/shared')
    range.setTextRotation(45)
  })
  const before = await links()
  expect(before.map(link => link.display)).toEqual(['One', 'Two'])
  await address(page, 'C3')
  await grid.press('Control+k')
  const owner = (await grid.locator('[data-sheet-link-cell="C3"]').boundingBox())!
  await page.keyboard.press('Escape')
  await expect(grid).toBeFocused()
  await page.mouse.move(owner.x + owner.width - 8, owner.y + owner.height / 2)
  await expect(previews).toHaveCount(2)
  await expect(previews.nth(1)).toContainText('Two')
  await previews.nth(1).getByRole('button', { name: '编辑', exact: true }).click()
  const editor = page.getByRole('dialog', { name: '编辑超链接' })
  await expect(editor.getByLabel('显示文字')).toHaveValue('Two')
  await editor.getByRole('button', { name: '取消链接', exact: true }).click()
  await expect.poll(links).toEqual([before[0]])
  await grid.press('Control+z')
  await expect.poll(links).toEqual(before)
})

test('choosing a second same-address link edits its label without disturbing the first and undoes once', async ({ page }) => {
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  await evaluateWorkbench(page, async ({ officeAPI }) => {
    const range = officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('D4')
    range.setValue('LinkLink')
    for (const start of [0, 4]) await range.setRichTextHyperLink({ start, end: start + 4 }, 'https://example.test/shared')
  })
  const links = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('D4')
    .getRichTextHyperLinks().map(link => ({ id: link.id, display: link.display })))
  const before = await links()
  await address(page, 'D4')
  await grid.press('Control+k')
  const editor = page.getByRole('dialog', { name: '编辑超链接' })
  await editor.locator('.ant-select').first().click()
  await editor.locator('.ant-select-item-option').filter({ hasText: '2. Link' }).click()
  await editor.getByLabel('显示文字').fill('Updated')
  await editor.getByRole('button', { name: '确认', exact: true }).click()
  await expect.poll(links).toEqual([before[0], { ...before[1], display: 'Updated' }])
  await grid.press('Control+z')
  await expect.poll(links).toEqual(before)
})

test('cross-sheet link preview restores the source and requires a separate editor commit', async ({ page }) => {
  const ids = await evaluateWorkbench(page, ({ officeAPI }) => {
    const book = officeAPI.getActiveWorkbook()!, first = book.getActiveSheet()!, peer = book.insertSheet("Peer's data")
    book.setActiveSheet(first)
    return { first: first.getSheetId(), peer: peer.getSheetId() }
  })
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  await address(page, 'C1'); await grid.press('Control+k')
  const editor = page.getByRole('dialog', { name: '插入超链接' })
  await editor.getByLabel('显示文字').fill('Visit')
  await editor.locator('.ant-select').last().click()
  await editor.locator('.ant-select-item-option').filter({ hasText: '单元格' }).click()
  const picker = page.getByRole('dialog', { name: '选择一个数据范围' })
  for (const accept of [false, true]) {
    await editor.getByRole('button', { name: '选择数据范围' }).click()
    await page.getByTestId('sheet-footer').getByRole('tab', { name: "Peer's data", exact: true }).click()
    await picker.getByRole('textbox').fill('B2:C4')
    expect((await state(page)).activeSheetId).toBe(ids.first)
    await picker.getByRole('button', { name: accept ? '确认' : '取消', exact: true }).click()
    await expect(editor).toBeVisible()
    await expect(editor.getByLabel('单元格', { exact: true })).toHaveValue(accept ? "'Peer''s data'!B2:C4" : '')
    expect((await cell(page, '0:2'))?.hyperlink).toBeFalsy()
  }
  await editor.getByRole('button', { name: '确认', exact: true }).click()
  await expect.poll(async () => (await cell(page, '0:2'))?.hyperlink).toBe(`#gid=${encodeURIComponent(ids.peer)}&range=B2%3AC4`)
  await grid.press('Control+z'); await expect.poll(async () => (await cell(page, '0:2'))?.hyperlink).toBeFalsy()
})

test('selection previews a note and only forwards the wheel while its text is unfocused', async ({ page }) => {
  const text = 'Long note\n'.repeat(16) + 'End'
  await evaluateWorkbench(page, ({ officeAPI }, value) => officeAPI.getActiveWorkbook()!.getActiveSheet()!.setCellNote(0, 0, { text: value }), text)
  await page.mouse.move(1, 1)
  const preview = page.locator('.cell-note-preview[data-sheet-note="A1"]')
  const area = preview.locator('textarea'), scroll = page.locator('.excel-workbench .canvas-scroll')
  await address(page, 'B2')
  await address(page, 'A1')
  await expect(area).toHaveValue(text)
  await expect(area).toHaveJSProperty('readOnly', true)
  await expect(preview).toHaveCSS('width', '160px')
  await expect(preview).toHaveCSS('height', '72px')
  await address(page, 'A1:B2')
  await expect(preview).toHaveCount(0)
  await address(page, 'A1')
  const top = () => scroll.evaluate(element => element.scrollTop)
  const before = await top()
  const wheel = () => area.dispatchEvent('wheel', { deltaY: 60, cancelable: true, bubbles: true })
  await area.focus()
  await wheel()
  expect(await top()).toBe(before)
  await area.blur()
  await wheel()
  await expect.poll(top).toBeGreaterThan(before)
  await expect(preview).toHaveCount(0)
})
