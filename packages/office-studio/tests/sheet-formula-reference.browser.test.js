import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

const fixturePath = '/__sheet-formula-reference-test__'
const fixture = readFileSync(new URL('./fixtures/sheet-selection-input.html', import.meta.url), 'utf8')
  .replace("['First', 'Second']", '["First", "O\'Neil Data"]')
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
