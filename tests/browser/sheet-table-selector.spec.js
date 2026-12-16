import assert from 'node:assert/strict'
import { fileURLToPath } from 'node:url'
import { test, expect } from '@playwright/test'

const fixturePath=fileURLToPath(new URL('../../packages/office-studio/tests/fixtures/sheet-table-selector.html', import.meta.url))
const baseURL='/@fs/'+fixturePath.replaceAll('\\','/')
let page, errors
const SHEET_TABLE_COMMANDS={}
test.use({ viewport:{width:1600,height:900} })
test.beforeEach(async ({ page: testPage }) => {
  page = testPage
  errors = [];
  page.setDefaultTimeout(10_000); page.setDefaultNavigationTimeout(30_000); page.on('pageerror', error => errors.push(error.message))
  await page.addInitScript(() => Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined }))
  await page.goto(baseURL); await expect(grid()).toBeVisible()
  Object.assign(SHEET_TABLE_COMMANDS, await page.evaluate(() => window.sheetTableCommandIds))
})
test.afterEach(() => assert.deepEqual(errors, []))
const grid = () => page.getByRole('grid', { name: '工作表画布', exact: true })
const createTableButton = () => page.locator(`.ribbon-visible-groups [data-ribbon-item="${SHEET_TABLE_COMMANDS.openSelector}"], .ribbon-grid-group:not(.is-hidden) [data-ribbon-item="${SHEET_TABLE_COMMANDS.openSelector}"]`).getByRole('button')
const nameBox = () => page.getByRole('textbox', { name: '名称框', exact: true })
const dialog = () => page.getByRole('dialog', { name: '创建表格', exact: true })
const rangeInput = () => dialog().getByRole('textbox', { name: '表格范围', exact: true })
const snapshot = () => page.evaluate(() => window.tableFixture.snapshot())
const history = () => page.evaluate(() => window.tableFixture.history())
async function select(address) { await nameBox().fill(address); await nameBox().press('Enter') }
async function open() {
  await page.getByRole('tab', { name: '数据', exact: true }).click()
  await createTableButton().click(); await expect(dialog()).toBeVisible()
}
async function appearance(variant, dark = false) { await page.evaluate(({ variant, dark }) => window.tableFixture.appearance(dark, variant), { variant, dark }) }

test('the modeless table selector can move and pick a range without replacing the grid selection', async () => {
  await select('A1:B3')
  const before = await snapshot(), oldHistory = await history()
  await open()
  const heading = dialog().locator('.sheet-table-selector-title')
  // Start measuring only once the opening transform has settled.
  await heading.hover()
  const title = await heading.boundingBox()
  await page.mouse.move(title.x + 30, title.y + title.height / 2)
  await page.mouse.down()
  await page.mouse.move(title.x + 110, title.y + title.height / 2 + 36, { steps: 4 })
  await page.mouse.up()
  await expect.poll(async () => (await heading.boundingBox()).x - title.x).toBeCloseTo(80, 0)

  await rangeInput().focus()
  const picker = dialog().locator('button[aria-pressed]')
  await expect(picker).toHaveAttribute('aria-pressed', 'true')
  const viewport = await grid().boundingBox()
  const point = (row, column) => ({ x: viewport.x + 44 + 120 * column + 30, y: viewport.y + 26 + 28 * row + 12 })
  const from = point(3, 3), oneRow = point(3, 4), to = point(5, 4)
  async function drag(target) {
    await page.mouse.move(from.x, from.y)
    await page.mouse.down()
    await page.mouse.move(target.x, target.y, { steps: 4 })
    await page.mouse.up()
  }
  await drag(oneRow)
  const helper = page.getByRole('dialog', { name: '选择一个数据范围', exact: true })
  const picked = helper.getByRole('textbox', { name: '选择一个数据范围', exact: true })
  await expect(picked).toHaveValue('D4:E4')
  await expect(rangeInput()).toBeDisabled()
  await expect(rangeInput()).toHaveValue('A1:B3')
  await expect(dialog().getByRole('alert')).toContainText('至少需要两行')
  assert.deepEqual(await snapshot(), before)
  assert.deepEqual(await history(), oldHistory)
  await drag(to)
  await expect(picked).toHaveValue('D4:E6')
  await helper.getByRole('button', { name: /^确\s*认$/ }).click()
  await expect(helper).toBeHidden()
  await expect(rangeInput()).toHaveValue('D4:E6')
  await expect(dialog().getByRole('alert')).toHaveCount(0)
  await expect(nameBox()).toHaveValue('A1:B3')
  await dialog().getByRole('button', { name: /^确\s*认$/ }).click()
  await expect(dialog()).toBeHidden()
  assert.deepEqual((await snapshot()).tables[0].range, { startRow: 3, endRow: 5, startCol: 3, endCol: 4 })
  assert.equal((await history()).undo, oldHistory.undo + 1)
  await page.evaluate(() => window.tableFixture.undo())
  assert.deepEqual(await snapshot(), before)
})

test('initial setup and studio attachment synchronously initialize table, painter and validation hosts without content/history changes', async () => {
  const original = await snapshot(), oldHistory = await history()
  await expect(grid()).toBeVisible(); await expect(dialog()).toBeHidden()
  await page.getByRole('tab', { name: '数据', exact: true }).click()
  await expect(createTableButton()).toBeEnabled()
  assert.deepEqual(await snapshot(), original); assert.deepEqual(await history(), oldHistory)

  await page.goto(`${baseURL}?standalone=1`); await expect(grid()).toBeVisible()
  await page.getByRole('tab', { name: '数据', exact: true }).click()
  await expect(createTableButton()).toBeDisabled()
  const standalone = await snapshot(), standaloneHistory = await history()
  await page.evaluate(() => window.tableFixture.attachStudio(true))
  await expect(createTableButton()).toBeEnabled()
  await open(); await expect(rangeInput()).toHaveValue('A1:B3')
  await dialog().getByRole('button', { name: /^取\s*消$/ }).click(); await expect(dialog()).toBeHidden()
  assert.deepEqual(await snapshot(), standalone); assert.deepEqual(await history(), standaloneHistory)
  assert.deepEqual(errors, [])
})

for (const variant of ['classic', 'grid']) {
  test(`${variant}: creation expands the last single-cell range, commits once, and survives undo/redo plus internal reopen`, async () => {
    await appearance(variant); await select('B2'); const before = await snapshot(); await open()
    await expect(rangeInput()).toHaveValue('A1:B3'); assert.deepEqual(await snapshot(), before); assert.equal((await history()).undo, 0)
    await dialog().getByRole('button', { name: /^确\s*认$/ }).click(); await expect(dialog()).toBeHidden(); await expect(grid()).toBeFocused()
    const added = await snapshot(); assert.equal(added.tables.length, 1); assert.deepEqual(added.tables[0].columns.map(column => column.name), ['部门', 'TRUE'])
    const body = cells => Object.fromEntries(Object.entries(cells).filter(([key]) => !key.startsWith('0:')).map(([key, { value, formula, richText, metadata, authoredStyle }]) => [key, { value, formula, richText, metadata, authoredStyle }]))
    assert.deepEqual(body(added.sheets[0].cells), body(before.sheets[0].cells))
    assert.equal(added.sheets[0].cells['0:0'].value, '部门'); assert.equal(added.sheets[0].cells['0:1'].value, 'TRUE')
    for (const key of Object.keys(before.sheets[0].cells)) assert.deepEqual(added.sheets[0].cells[key].authoredStyle, before.sheets[0].cells[key].authoredStyle)
    assert.equal((await history()).undo, 1)
    await page.evaluate(() => window.tableFixture.undo()); assert.equal((await snapshot()).tables?.length ?? 0, 0)
    await page.evaluate(() => window.tableFixture.redo()); assert.deepEqual((await snapshot()).tables, added.tables)
    await page.evaluate(() => window.tableFixture.reopen()); await expect(grid()).toBeVisible(); assert.deepEqual((await snapshot()).tables, added.tables)
  })

  test(`${variant}: cancel keeps the exact model/history and returns focus after the Ant modal animation`, async () => {
    await appearance(variant, true); await select('A1:B3'); const before = await snapshot(), oldHistory = await history(); await open()
    await rangeInput().fill('D4:E8'); await dialog().getByRole('button', { name: /^取\s*消$/ }).click()
    await expect(dialog()).toBeHidden(); await expect(grid()).toBeFocused(); assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), oldHistory)
    await expect(nameBox()).toHaveValue('A1:B3')
  })

  test(`${variant}: multiple selections use the last range and invalid range drafts remain correctable`, async () => {
    await appearance(variant)
    await page.evaluate(() => window.tableFixture.selections([
      { startRow: 6, endRow: 7, startColumn: 4, endColumn: 5 }, { startRow: 0, endRow: 2, startColumn: 0, endColumn: 1 },
    ]))
    await open(); await expect(rangeInput()).toHaveValue('A1:B3'); await rangeInput().fill('A0:B0')
    await dialog().getByRole('button', { name: /^确\s*认$/ }).click(); await expect(dialog()).toBeVisible()
    await expect(dialog().locator('.ant-alert-error')).toBeVisible(); assert.equal((await history()).undo, 0)
    await rangeInput().fill('A1:B3'); await dialog().getByRole('button', { name: /^确\s*认$/ }).click()
    await expect(dialog()).toBeHidden(); assert.equal((await history()).undo, 1)
  })

  test(`${variant}: merges, existing tables and protected cells in the proposed range reject without changing content/history`, async () => {
    await appearance(variant); await page.evaluate(() => window.tableFixture.merge()); await select('D1:E3'); await open()
    const beforeMerge = await snapshot(); await rangeInput().fill('A1:B3'); await dialog().getByRole('button', { name: /^确\s*认$/ }).click()
    await expect(dialog().locator('.ant-alert-error')).toBeVisible(); assert.deepEqual(await snapshot(), beforeMerge); assert.equal((await history()).undo, 0)
    await dialog().getByRole('button', { name: /^取\s*消$/ }).click(); await expect(dialog()).toBeHidden()
    await page.reload(); await expect(grid()).toBeVisible(); await appearance(variant); await select('A1:B3'); await open()
    await dialog().getByRole('button', { name: /^确\s*认$/ }).click(); await expect(dialog()).toBeHidden()
    await select('D1:E3'); await open(); const existing = await snapshot(), existingHistory = await history()
    await rangeInput().fill('B2:C4'); await dialog().getByRole('button', { name: /^确\s*认$/ }).click()
    await expect(dialog().locator('.ant-alert-error')).toBeVisible(); assert.deepEqual(await snapshot(), existing); assert.deepEqual(await history(), existingHistory)
    await dialog().getByRole('button', { name: /^取\s*消$/ }).click(); await expect(dialog()).toBeHidden()
    await page.reload(); await expect(grid()).toBeVisible(); await appearance(variant); await page.evaluate(() => window.tableFixture.protectTail())
    await select('D1:E3'); await open(); const protectedModel = await snapshot(); await rangeInput().fill('A1:B3')
    await dialog().getByRole('button', { name: /^确\s*认$/ }).click(); await expect(dialog().locator('.ant-alert-error')).toBeVisible()
    assert.deepEqual(await snapshot(), protectedModel); assert.equal((await history()).undo, 0)
  })

  test(`${variant}: normal cell drafts commit before opening while active IME keeps the draft and rejects toolbar/API opening`, async () => {
    await appearance(variant); await select('A1'); await grid().focus(); await grid().press('F2')
    const editor = page.locator('.canvas-cell-input input, .canvas-cell-input textarea')
    await editor.fill('新表头'); await open(); await expect(rangeInput()).toHaveValue('A1:B3')
    assert.equal((await snapshot()).sheets[0].cells['0:0'].value, '新表头'); assert.equal((await history()).undo, 1)
    await dialog().getByRole('button', { name: /^取\s*消$/ }).click(); await expect(dialog()).toBeHidden()
    await select('A1'); await grid().focus(); await grid().press('F2'); await editor.fill('未提交草稿'); await editor.dispatchEvent('compositionstart', { data: '未' })
    await page.getByRole('tab', { name: '数据', exact: true }).click(); await expect(createTableButton()).toBeDisabled()
    const before = await snapshot(); await page.evaluate(id => window.tableFixture.command(id), SHEET_TABLE_COMMANDS.openSelector)
    await expect(dialog()).toBeHidden(); await expect(editor).toHaveValue('未提交草稿'); assert.deepEqual(await snapshot(), before)
    await editor.dispatchEvent('compositionend', { data: '未提交草稿' }); await editor.press('Escape')
  })

  test(`${variant}: composition within the range input cannot confirm or cancel until composition finishes`, async () => {
    await appearance(variant); await select('A1:B3'); await open(); await rangeInput().dispatchEvent('compositionstart', { data: 'A' })
    await expect(dialog().getByRole('button', { name: /^确\s*认$/ })).toBeDisabled()
    await expect(dialog().getByRole('button', { name: /^取\s*消$/ })).toBeDisabled(); await rangeInput().press('Escape')
    await expect(dialog()).toBeVisible(); assert.equal((await history()).undo, 0)
    await rangeInput().dispatchEvent('compositionend', { data: 'A1:B3' }); await rangeInput().fill('A1:B3')
    await dialog().getByRole('button', { name: /^确\s*认$/ }).click(); await expect(dialog()).toBeHidden(); assert.equal((await history()).undo, 1)
  })

  test(`${variant}: sheet switches close the owner, and same-ID content/history replacement cannot commit a stale dialog`, async () => {
    await appearance(variant); await select('A1:B3'); await open(); await page.evaluate(() => window.tableFixture.switchSheet())
    await expect(dialog()).toBeHidden(); assert.equal((await snapshot()).tables?.length ?? 0, 0); assert.equal((await history()).undo, 0)
    await page.reload(); await expect(grid()).toBeVisible(); await appearance(variant); await select('A1:B3'); await open()
    await page.evaluate(() => window.tableFixture.clearHistory()); await expect(dialog().getByRole('button', { name: /^确\s*认$/ })).toBeDisabled()
    await dialog().getByRole('button', { name: /^取\s*消$/ }).click(); await expect(dialog()).toBeHidden(); assert.equal((await snapshot()).tables?.length ?? 0, 0)
    await open(); await page.evaluate(() => window.tableFixture.replaceSameId()); await expect(dialog().getByRole('button', { name: /^确\s*认$/ })).toBeDisabled()
    assert.equal((await snapshot()).tables?.length ?? 0, 0)
  })
}

test('a one-range dialog cancels independently and only returns a draft to create table', async () => {
  await select('A1:B3'); await open()
  const oldHistory = await history(), before = await snapshot()
  const picker = page.getByRole('dialog', { name: '选择一个数据范围', exact: true })
  const openPicker = () => dialog().locator('button[aria-pressed]').click()
  await openPicker()
  await expect(picker.getByRole('textbox')).toHaveValue('A1:B3')
  await picker.getByRole('textbox').fill('D4:E6')
  await picker.getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(rangeInput()).toHaveValue('A1:B3')
  await openPicker()
  await picker.getByRole('textbox').fill('C4:D7')
  await picker.getByRole('button', { name: /^确\s*认$/ }).click()
  await expect(picker).toBeHidden(); await expect(rangeInput()).toHaveValue('C4:D7')
  assert.deepEqual(await history(), oldHistory); assert.deepEqual(await snapshot(), before)
  await dialog().getByRole('button', { name: /^确\s*认$/ }).click()
  assert.equal((await history()).undo, oldHistory.undo + 1)
})
