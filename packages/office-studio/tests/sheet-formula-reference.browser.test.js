import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

const fixturePath = '/__sheet-formula-reference-test__'
const fixture = readFileSync(new URL('./fixtures/sheet-selection-input.html', import.meta.url), 'utf8')
  .replace("['First', 'Second']", '["First", "O\'Neil Data"]')
  .replace('window.selectionInputFixture = {', `
let referenceReadGuard
let previewRegistration, previewCalls = 0, previewResolvers = []
window.functionPreviewFixture = {
  registerPending: () => {
    previewRegistration?.dispose(); previewCalls = 0; previewResolvers = []
    previewRegistration = studio.registerAsyncFormulaFunction('PENDING_PREVIEW', () => {
      previewCalls++
      return new Promise(resolve => previewResolvers.push(resolve))
    })
  },
  calls: () => previewCalls,
  release: value => { const pending = previewResolvers; previewResolvers = []; for (const resolve of pending) resolve(value) },
  reopenCurrent: () => {
    const id = studio.activeWorkbookId, model = copy(studio.getWorkbookModel(id))
    studio.disposeUnit(id); studio.createWorkbook(model, true)
  },
}
window.formulaReferenceAuthorityFixture = {
  setSourceReadable: readable => {
    referenceReadGuard?.dispose(); referenceReadGuard = undefined
    const owner = foreignSource, unitId = owner?.activeWorkbookId
    if (!owner || !unitId) throw new Error('Open an independent reference source first')
    if (!readable) referenceReadGuard = owner.registerContentReadGuard(unitId, () => { throw new Error('Reference source read denied') })
    owner.notifyContentReadPermissionChanged(unitId)
  },
}
window.selectionInputFixture = {`)
let server, browser, page, baseURL, errors
beforeAll(async () => {
  server = await createServer({ cacheDir: 'test-results/vite-cache/sheet-formula-reference',
    configFile: false, root: process.cwd(), plugins: [vue(), {
      name: 'sheet-formula-reference-fixture', configureServer(vite) {
        vite.middlewares.use(fixturePath, async (_req, res, next) => {
          try { res.setHeader('Content-Type', 'text/html; charset=utf-8'); res.end(await vite.transformIndexHtml(fixturePath, fixture)) }
          catch (error) { next(error) }
        })
      },
    }], server: { host: '127.0.0.1', port: 0, watch: null, hmr: false }, logLevel: 'error' })
  await server.listen()
  const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('Vite did not allocate an HTTP port')
  baseURL = `http://127.0.0.1:${address.port}${fixturePath}`
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => {
  errors = []; page = await browser.newPage({ viewport: { width: 1440, height: 900 } })
  page.setDefaultTimeout(12_000); page.setDefaultNavigationTimeout(30_000)
  page.on('pageerror', error => errors.push(error.message))
  await page.addInitScript(() => Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined }))
  await page.goto(baseURL); await expect(grid()).toBeVisible()
  await page.evaluate(() => window.selectionInputFixture.seed())
})
afterEach(async () => { try { assert.deepEqual(errors, []) } finally { await page?.close() } })

const grid = () => page.getByRole('grid', { name: '工作表画布', exact: true })
const formula = () => page.getByRole('textbox', { name: '公式编辑', exact: true })
const peer = () => page.getByRole('tab', { name: "O'Neil Data", exact: true })
const author = () => page.getByRole('tab', { name: 'First', exact: true })
const snapshot = () => page.evaluate(() => window.selectionInputFixture.snapshot())
const history = () => page.evaluate(() => window.selectionInputFixture.history())
async function select(address) {
  await page.getByRole('textbox', { name: '名称框', exact: true }).fill(address)
  await page.getByRole('textbox', { name: '名称框', exact: true }).press('Enter')
  await expect(grid()).toBeFocused()
}
async function point(row, column) {
  const rect = await page.evaluate(({ row, column }) => window.selectionInputFixture.rect(row, column, false), { row, column })
  return { x: rect.x + rect.width / 2, y: rect.y + rect.height / 2 }
}
async function clickCell(row, column) {
  const cell = await point(row, column); await page.mouse.click(cell.x, cell.y)
}
async function dragRange(firstRow, firstColumn, lastRow, lastColumn) {
  const first = await point(firstRow, firstColumn), last = await point(lastRow, lastColumn)
  await page.mouse.move(first.x, first.y); await page.mouse.down()
  await page.mouse.move(last.x, last.y, { steps: 8 }); await page.mouse.up()
}

test('cross-sheet formula picking quotes sheet names, preserves absolute axes and commits only to its author', async () => {
  await select('A5'); await grid().press('F2'); await formula().fill('=$B$2')
  await formula().evaluate(input => { input.setSelectionRange(1, input.value.length); input.dispatchEvent(new Event('select', { bubbles: true })) })
  const before = await snapshot(), depth = await history()
  await peer().click(); await expect(peer()).toHaveAttribute('aria-selected', 'true')
  await expect(page.locator('.canvas-cell-input')).toHaveCount(0)
  await clickCell(2, 2)
  await expect(formula()).toHaveValue("='O''Neil Data'!$C$3")
  assert.deepEqual((await snapshot()).sheets.map(sheet => sheet.cells), before.sheets.map(sheet => sheet.cells))
  assert.deepEqual(await history(), depth)
  await formula().press('Enter'); await expect(author()).toHaveAttribute('aria-selected', 'true')
  await expect.poll(async () => (await snapshot()).sheets[0].cells['4:0']?.formula).toBe("='O''Neil Data'!$C$3")
  assert.deepEqual((await snapshot()).sheets[1].cells, {})
  assert.equal((await history()).undo, depth.undo + 1)
  await grid().press('Control+z'); assert.equal((await snapshot()).sheets[0].cells['4:0'], undefined)
  await grid().press('Control+y'); assert.equal((await snapshot()).sheets[0].cells['4:0'].formula, "='O''Neil Data'!$C$3")
})

test('Escape on a peer sheet restores the author without publishing the reference draft or history', async () => {
  await select('D6'); await grid().press('F2'); await formula().fill('=SUM(')
  const before = await snapshot(), depth = await history()
  await peer().click(); await dragRange(0, 0, 1, 1)
  await expect(formula()).toHaveValue("=SUM('O''Neil Data'!A1:B2")
  await formula().press('Escape'); await expect(author()).toHaveAttribute('aria-selected', 'true')
  assert.deepEqual((await snapshot()).sheets.map(sheet => sheet.cells), before.sheets.map(sheet => sheet.cells))
  assert.deepEqual(await history(), depth)
  await expect(page.locator('.canvas-cell-input')).toHaveCount(0)
})

test('external formula pointer picking keeps the author active and saves the native relationship on the same edit', async () => {
  const sourceId = await page.evaluate(() => window.selectionInputFixture.openReferenceSource())
  const before = await snapshot(), depth = await history()
  const sourceBefore = await page.evaluate(id => window.selectionInputFixture.snapshot(id), sourceId)
  await select('C4'); await grid().press('F2'); await formula().fill('=SUM()')
  await formula().evaluate(input => { input.setSelectionRange(5, 5); input.dispatchEvent(new Event('select', { bubbles: true })) })
  const button = page.getByRole('button', { name: '选择外部工作簿引用', exact: true })
  const picker = page.getByRole('dialog', { name: '选择外部工作簿引用', exact: true })
  await button.click(); await expect(picker.getByRole('grid')).toBeVisible()
  await picker.getByRole('textbox', { name: '引用区域', exact: true }).fill('B1')
  await picker.getByRole('button', { name: '取消', exact: true }).click()
  await expect(formula()).toHaveValue('=SUM()'); await expect(formula()).toBeFocused()
  assert.deepEqual(await history(), depth)
  await button.click(); await expect(picker.getByRole('grid')).toBeVisible()
  const rect = row => page.evaluate(({ row, sourceId }) => window.selectionInputFixture.rect(row, 0, false, sourceId), { row, sourceId })
  const start = await rect(0), end = await rect(1)
  await page.mouse.move(start.x + start.width / 2, start.y + start.height / 2)
  await page.mouse.down(); await page.mouse.move(end.x + end.width / 2, end.y + end.height / 2, { steps: 8 }); await page.mouse.up()
  await expect(picker.getByRole('textbox', { name: '引用区域', exact: true })).toHaveValue('A1:A2')
  await picker.getByRole('button', { name: '插入引用', exact: true }).click()
  await expect(formula()).toHaveValue("=SUM('[Quarter''s Source.xlsx]Peer Data'!$A$1:$A$2)")
  assert.equal((await snapshot()).id, before.id)
  assert.equal((await snapshot()).externalLinks, undefined)
  await formula().press('Enter')
  const expression = "=SUM('[1]Peer Data'!$A$1:$A$2)"
  await expect.poll(async () => (await snapshot()).sheets[0].cells['3:2']?.formula).toBe(expression)
  assert.equal((await history()).undo, depth.undo + 1)
  assert.deepEqual(await page.evaluate(id => window.selectionInputFixture.snapshot(id), sourceId), sourceBefore)
  await grid().press('Control+z'); assert.equal((await snapshot()).externalLinks, undefined)
  await grid().press('Control+y')
  assert.deepEqual((await snapshot()).externalLinks.links[0].sheets[0].cells.map(cell => cell.value), ['41', '1'])
  const reopened = await page.evaluate(id => window.selectionInputFixture.nativeReferenceRoundtrip(id), sourceId)
  assert.equal(reopened.sheets[0].cells['3:2'].formula, expression)
  assert.deepEqual(reopened.externalLinks.links[0].sheets[0].cells.map(cell => cell.value), ['41', '1'])
}, 40_000)

test('function argument range picking keeps canceled parameters and inserts an accepted peer range into the original cell', async () => {
  await select('E7')
  await page.getByRole('tab', { name: '公式', exact: true }).click()
  await page.getByRole('button', { name: '常用与统计', exact: true }).click()
  await page.getByRole('menuitem', { name: '插入函数', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '插入函数', exact: true })
  await expect(dialog).toBeVisible()
  const argument = dialog.getByRole('textbox', { name: /^函数参数 1 / })
  await argument.fill('5')
  const depth = await history(), before = await snapshot()
  await dialog.getByRole('button', { name: '选择参数 1 区域', exact: true }).click()
  const picker = page.getByRole('dialog', { name: '选择函数参数区域', exact: true })
  await expect(picker).toBeVisible(); await peer().click(); await dragRange(0, 0, 1, 1)
  await expect(picker.getByRole('textbox', { name: '函数区域引用', exact: true })).toHaveValue("'O''Neil Data'!A1:B2")
  await picker.getByRole('button', { name: '取消区域选择', exact: true }).click()
  await expect(picker).toBeHidden()
  await expect(dialog).toBeVisible(); await expect(argument).toHaveValue('5')
  assert.deepEqual(await history(), depth)
  await dialog.getByRole('button', { name: '选择参数 1 区域', exact: true }).click()
  await expect(picker).toBeVisible(); await dragRange(0, 0, 1, 1)
  await picker.getByRole('button', { name: '完成区域选择', exact: true }).click()
  await expect(argument).toHaveValue("'O''Neil Data'!A1:B2")
  await dialog.getByRole('button', { name: '插入到公式栏', exact: true }).click()
  await expect(author()).toHaveAttribute('aria-selected', 'true')
  await expect(formula()).toHaveValue("=SUM('O''Neil Data'!A1:B2)")
  assert.deepEqual((await snapshot()).sheets.map(sheet => sheet.cells), before.sheets.map(sheet => sheet.cells))
  assert.deepEqual(await history(), depth)
  await formula().press('Enter')
  await expect.poll(async () => (await snapshot()).sheets[0].cells['6:4']?.formula).toBe("=SUM('O''Neil Data'!A1:B2)")
  assert.deepEqual((await snapshot()).sheets[1].cells, {})
  assert.equal((await history()).undo, depth.undo + 1)
})

test('the function wizard keeps shared-source picks with the parameter draft and commits only accepted ranges', async () => {
  await page.evaluate(() => window.selectionInputFixture.openReferenceSource(true))
  const before = await snapshot(), depth = await history()
  await select('E7')
  await page.getByRole('tab', { name: '公式', exact: true }).click()
  await page.getByRole('button', { name: '常用与统计', exact: true }).click()
  await page.getByRole('menuitem', { name: '插入函数', exact: true }).click()
  const wizard = page.getByRole('dialog', { name: '插入函数', exact: true })
  const parameter = wizard.getByRole('textbox', { name: /^函数参数 1 / })
  const rangePicker = page.getByRole('dialog', { name: '选择函数参数区域', exact: true })
  const reference = rangePicker.getByRole('textbox', { name: '函数区域引用', exact: true })
  const externalPicker = page.getByRole('dialog', { name: '选择外部工作簿引用', exact: true })
  await parameter.fill('5')
  const pick = async address => {
    await wizard.getByRole('button', { name: '选择参数 1 区域', exact: true }).click()
    await rangePicker.getByRole('button', { name: '选择外部工作簿引用', exact: true }).click()
    await externalPicker.getByRole('textbox', { name: '引用区域', exact: true }).fill(address)
    await externalPicker.getByRole('button', { name: '插入引用', exact: true }).click()
    await expect(externalPicker).toBeHidden()
    await expect(reference).toBeFocused()
  }
  await pick('B1')
  await expect(reference).toHaveValue("'[Quarter''s Source.xlsx]Peer Data'!$B$1")
  await rangePicker.getByRole('button', { name: '取消区域选择', exact: true }).click()
  await expect(parameter).toHaveValue('5')
  assert.equal((await snapshot()).externalLinks, undefined)

  await pick('A1:A2')
  const operand = "'[Quarter''s Source.xlsx]Peer Data'!$A$1:$A$2"
  await expect(reference).toHaveValue(operand)
  await rangePicker.getByRole('button', { name: '完成区域选择', exact: true }).click()
  await expect(parameter).toHaveValue(operand)
  await expect(wizard.locator('[data-function-result]')).toHaveText('函数结果：42')
  await expect(wizard.locator('[data-formula-result]')).toHaveText('公式结果：42')
  await expect(wizard.locator('[data-function-argument-result]').first()).toContainText('41, 1')
  assert.equal((await snapshot()).externalLinks, undefined)
  assert.deepEqual(await history(), depth)
  await wizard.getByRole('button', { name: '插入到公式栏', exact: true }).click()
  await expect(formula()).toHaveValue(`=SUM(${operand})`)
  assert.equal((await snapshot()).id, before.id)
  assert.equal((await snapshot()).externalLinks, undefined)
  assert.deepEqual(await history(), depth)

  await formula().press('Enter')
  await expect.poll(async () => (await snapshot()).sheets[0].cells['6:4']?.formula).toBe("=SUM('[1]Peer Data'!$A$1:$A$2)")
  assert.deepEqual((await snapshot()).externalLinks.links[0].sheets[0].cells.map(cell => cell.value), ['41', '1'])
  assert.equal((await history()).undo, depth.undo + 1)
  await grid().press('Control+z'); assert.equal((await snapshot()).externalLinks, undefined)
  await grid().press('Control+y'); assert.equal((await snapshot()).externalLinks.links.length, 1)
}, 40_000)

test('source read permission changes clear a shared preview and require a fresh selection after access returns', async () => {
  await page.evaluate(() => window.selectionInputFixture.openReferenceSource(true))
  await select('C4'); await grid().press('F2'); await formula().fill('=SUM()')
  await formula().evaluate(input => { input.setSelectionRange(5, 5); input.dispatchEvent(new Event('select', { bubbles: true })) })
  const depth = await history(), picker = page.getByRole('dialog', { name: '选择外部工作簿引用', exact: true })
  await page.getByRole('button', { name: '选择外部工作簿引用', exact: true }).click()
  await expect(picker.getByRole('grid')).toBeVisible()
  const address = picker.getByRole('textbox', { name: '引用区域', exact: true })
  await address.fill('A1:A2')
  await expect(picker.getByRole('button', { name: '插入引用', exact: true })).toBeEnabled()
  await page.evaluate(() => window.formulaReferenceAuthorityFixture.setSourceReadable(false))
  await expect(picker.getByRole('grid')).toHaveCount(0)
  await expect(picker.getByRole('button', { name: '插入引用', exact: true })).toBeDisabled()
  assert.deepEqual(await history(), depth)
  await page.evaluate(() => window.formulaReferenceAuthorityFixture.setSourceReadable(true))
  await expect(picker.getByRole('grid')).toBeVisible()
  await expect(address).toHaveValue('')
  await expect(picker.getByRole('button', { name: '插入引用', exact: true })).toBeDisabled()
  await picker.getByRole('button', { name: '取消', exact: true }).click()
  await expect(formula()).toHaveValue('=SUM()'); await expect(formula()).toBeFocused()
  assert.equal((await snapshot()).externalLinks, undefined)
  assert.deepEqual(await history(), depth)
})

test('IME confirmation in the main function parameters cannot submit or discard an unfinished argument', async () => {
  await select('E7'); await page.getByRole('tab', { name: '公式', exact: true }).click()
  await page.getByRole('button', { name: '常用与统计', exact: true }).click()
  await page.getByRole('menuitem', { name: '插入函数', exact: true }).click()
  const wizard = page.getByRole('dialog', { name: '插入函数', exact: true })
  const parameter = wizard.getByRole('textbox', { name: /^函数参数 1 / })
  await parameter.fill('4')
  await expect(wizard.locator('[data-function-result]')).toHaveText('函数结果：4')
  const before = await snapshot(), depth = await history()
  await parameter.evaluate(input => {
    input.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '四' }))
    input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, isComposing: true, keyCode: 229 }))
    input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, isComposing: true, keyCode: 229 }))
  })
  await expect(wizard).toBeVisible()
  await expect(wizard.getByRole('button', { name: '插入到公式栏', exact: true })).toBeDisabled()
  await expect(wizard.getByRole('button', { name: '选择参数 1 区域', exact: true })).toBeDisabled()
  await expect(wizard.locator('[data-function-result]')).toHaveText('函数结果：—')
  await expect(wizard.locator('[data-function-argument-result]').first()).toHaveText('参数值：—')
  await expect(wizard.locator('[data-function-preview-status="pending"]')).toHaveCount(0)
  assert.deepEqual((await snapshot()).sheets.map(sheet => sheet.cells), before.sheets.map(sheet => sheet.cells))
  assert.deepEqual(await history(), depth)
  await parameter.evaluate(input => input.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '4' })))
  await parameter.fill('4')
  await expect(wizard.locator('[data-function-result]')).toHaveText('函数结果：4')
  await wizard.getByRole('button', { name: '插入到公式栏', exact: true }).click()
  await expect(formula()).toHaveValue('=SUM(4)')
  await formula().press('Enter')
  await expect.poll(async () => (await snapshot()).sheets[0].cells['6:4']?.formula).toBe('=SUM(4)')
  assert.equal((await history()).undo, depth.undo + 1)
})

test('Escape from an IME range draft leaves composition to the input bridge before ordinary cancel restores the parameter', async () => {
  await select('E7'); await page.getByRole('tab', { name: '公式', exact: true }).click()
  await page.getByRole('button', { name: '常用与统计', exact: true }).click()
  await page.getByRole('menuitem', { name: '插入函数', exact: true }).click()
  const wizard = page.getByRole('dialog', { name: '插入函数', exact: true })
  const parameter = wizard.getByRole('textbox', { name: /^函数参数 1 / })
  await parameter.fill('5')
  await wizard.getByRole('button', { name: '选择参数 1 区域', exact: true }).click()
  const picker = page.getByRole('dialog', { name: '选择函数参数区域', exact: true })
  const reference = picker.getByRole('textbox', { name: '函数区域引用', exact: true })
  const depth = await history()
  const imeEscape = await reference.evaluate(input => {
    input.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '范围' }))
    const event = new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true, isComposing: true, keyCode: 229 })
    input.dispatchEvent(event)
    return event.defaultPrevented
  })
  assert.equal(imeEscape, false)
  await expect(picker).toBeVisible()
  await expect(picker.getByRole('button', { name: '完成区域选择', exact: true })).toBeDisabled()
  await reference.evaluate(input => input.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '5' })))
  await reference.press('Escape')
  await expect(wizard).toBeVisible(); await expect(parameter).toHaveValue('5')
  assert.deepEqual(await history(), depth)
})

async function openFunctionWizard() {
  await page.getByRole('tab', { name: '公式', exact: true }).click()
  await page.getByRole('button', { name: '常用与统计', exact: true }).click()
  await page.getByRole('menuitem', { name: '插入函数', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '插入函数', exact: true })
  await expect(dialog).toBeVisible()
  return dialog
}

test('live parameter, function and formula values follow the draft while content and history stay untouched', async () => {
  await page.evaluate(() => window.selectionInputFixture.seed({ entries: [
    { row: 0, column: 1, value: 3 }, { row: 1, column: 1, value: 5 },
  ] }))
  await select('E7')
  const wizard = await openFunctionWizard(), parameter = wizard.getByRole('textbox', { name: /^函数参数 1 / })
  const before = await snapshot(), depth = await history()
  await parameter.fill('4')
  await expect(wizard.locator('[data-function-argument-result]').first()).toHaveText('参数值：4')
  await expect(wizard.locator('[data-function-result]')).toHaveText('函数结果：4')
  await expect(wizard.locator('[data-formula-result]')).toHaveText('公式结果：4')
  await parameter.fill('B1:B2')
  await expect(wizard.locator('[data-function-result]')).toHaveText('函数结果：8')
  await expect(wizard.locator('[data-function-argument-result]').first()).toContainText('3, 5')
  await parameter.fill('')
  await expect(wizard.locator('[data-function-result]')).toHaveText('函数结果：—')
  await expect(wizard.locator('[data-function-argument-result]').first()).toHaveText('参数值：—')
  assert.deepEqual((await snapshot()).sheets.map(sheet => sheet.cells), before.sheets.map(sheet => sheet.cells))
  assert.deepEqual(await history(), depth)
  await wizard.getByRole('button', { name: '取消', exact: true }).click()
  await expect(wizard).toBeHidden()
})

test('closing a pending callback cancels its preview and a later completion cannot enter a reopened wizard', async () => {
  await page.evaluate(() => window.functionPreviewFixture.registerPending())
  await select('E7')
  const wizard = await openFunctionWizard(), parameter = wizard.getByRole('textbox', { name: /^函数参数 1 / })
  const before = await snapshot(), depth = await history()
  await parameter.fill('PENDING_PREVIEW()')
  await expect.poll(() => page.evaluate(() => window.functionPreviewFixture.calls())).toBe(1)
  await expect(wizard.locator('[data-function-preview-status="pending"]')).toBeVisible()
  await wizard.getByRole('button', { name: '取消', exact: true }).click()
  await expect(wizard).toBeHidden()
  await page.evaluate(() => window.functionPreviewFixture.release(99))
  const reopened = await openFunctionWizard()
  await reopened.getByRole('textbox', { name: /^函数参数 1 / }).fill('2')
  await expect(reopened.locator('[data-function-result]')).toHaveText('函数结果：2')
  await expect(reopened.locator('[data-formula-result]')).toHaveText('公式结果：2')
  assert.deepEqual((await snapshot()).sheets.map(sheet => sheet.cells), before.sheets.map(sheet => sheet.cells))
  assert.deepEqual(await history(), depth)
})

test('a same-ID target reopen clears the old preview and requires a fresh editable wizard owner', async () => {
  await select('E7')
  const wizard = await openFunctionWizard(), parameter = wizard.getByRole('textbox', { name: /^函数参数 1 / })
  await parameter.fill('4')
  await expect(wizard.locator('[data-function-result]')).toHaveText('函数结果：4')
  const before = await snapshot()
  await page.evaluate(() => window.functionPreviewFixture.reopenCurrent())
  await expect(wizard.locator('[data-function-result]')).toHaveText('函数结果：—')
  await expect(wizard.getByRole('button', { name: '插入到公式栏', exact: true })).toBeDisabled()
  assert.deepEqual((await snapshot()).sheets.map(sheet => sheet.cells), before.sheets.map(sheet => sheet.cells))
  await wizard.getByRole('button', { name: '取消', exact: true }).click()
  const reopened = await openFunctionWizard()
  await reopened.getByRole('textbox', { name: /^函数参数 1 / }).fill('6')
  await expect(reopened.locator('[data-function-result]')).toHaveText('函数结果：6')
})
