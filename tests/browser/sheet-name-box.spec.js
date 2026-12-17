import { fileURLToPath } from 'node:url'
import { test, expect } from '@playwright/test'

const fixture = fileURLToPath(new URL('../../packages/office-studio/tests/fixtures/sheet-selection-input.html', import.meta.url))

test('the name box filters, cancels, distinguishes scopes and reveals the selected range', async ({ page }) => {
  await page.goto('/@fs/' + fixture.replaceAll('\\', '/') + '?formulaReference')
  const input = page.getByRole('textbox', { name: '名称框', exact: true })
  await expect(input).toBeVisible()
  await page.evaluate(() => window.selectionInputFixture.seed({ definedNames: [
    { name: 'Budget', id: 'global', formulaOrRefString: "='O''Neil Data'!$C$4:$D$6" },
    { name: 'Budget', id: 'local', localSheetId: 0, refersTo: 'First!$B$2' },
    { name: 'OtherName', refersTo: 'First!$F$7' },
    { name: 'BudgetPrivate', hidden: true, refersTo: 'First!$G$8' },
  ] }))
  const list = page.getByTestId('sheet-name-list')
  await input.fill('uDg')
  await expect(list.getByRole('button')).toHaveCount(2)
  await input.press('Escape')
  await expect(list).toBeHidden()
  await expect(input).toHaveValue('A1')
  await input.fill('bUdGeT')
  await input.press('Enter')
  await expect(input).toHaveValue('Budget')
  await expect.poll(() => page.evaluate(() => window.selectionInputFixture.selection().primary)).toEqual({ row: 1, column: 1 })
  await page.getByRole('button', { name: '定义名称', exact: true }).click()
  await expect(list.getByRole('button')).toHaveCount(3)
  await list.getByRole('button').filter({ hasText: "O''Neil Data" }).click()
  await expect(page.getByRole('tab', { name: "O'Neil Data", exact: true })).toHaveAttribute('aria-selected', 'true')
  await expect.poll(() => page.evaluate(() => window.selectionInputFixture.selection().primary)).toEqual({ row: 3, column: 2 })
  await expect(input).toHaveValue('Budget')
  await expect(page.getByRole('grid', { name: '工作表画布' })).toBeFocused()
  expect((await page.evaluate(() => window.selectionInputFixture.history())).undo).toBe(0)
})


test('an empty name box creates a name and opens the editor without changing selection', async ({ page }) => {
  await page.goto('/@fs/' + fixture.replaceAll('\\', '/') + '?formulaReference')
  const input = page.getByRole('textbox', { name: '名称框', exact: true })
  await input.fill('Income')
  await input.press('Enter')
  await expect(input).toHaveValue('Income')
  await page.getByRole('button', { name: '定义名称', exact: true }).click()
  await page.getByRole('button', { name: '管理名称', exact: true }).click()
  const panel = page.getByRole('complementary', { name: '管理名称' })
  await panel.getByRole('button', { name: '编辑 Income' }).click()
  await expect(panel.getByRole('textbox', { name: '引用位置或公式' })).toHaveValue('First!$A$1')
  await panel.getByRole('textbox', { name: '名称', exact: true }).fill('NetIncome')
  await panel.getByRole('button', { name: '确定' }).click()
  await expect(input).toHaveValue('NetIncome')
  expect(await page.evaluate(() => window.selectionInputFixture.selection().primary)).toEqual({ row: 0, column: 0 })
  expect((await page.evaluate(() => window.selectionInputFixture.history())).undo).toBe(2)
})

test('the name box selects all areas on the first sheet of a quoted cross-sheet union', async ({ page }) => {
  await page.goto('/@fs/' + fixture.replaceAll('\\', '/') + '?formulaReference')
  const input = page.getByRole('textbox', { name: '名称框', exact: true })
  await expect(input).toBeVisible()
  await page.evaluate(() => window.selectionInputFixture.seed({ definedNames: [
    { name: 'Regions', formulaOrRefString: "='O''Neil Data'!$B2,First!C3,'O''Neil Data'!D$4" },
  ] }))
  await input.fill('Regions')
  await page.getByTestId('sheet-name-list').getByRole('button').filter({ hasText: 'Regions' }).click()
  await expect(page.getByRole('tab', { name: "O'Neil Data", exact: true })).toHaveAttribute('aria-selected', 'true')
  await expect.poll(() => page.evaluate(() => window.selectionInputFixture.selection().ranges
    .map(({ startRow, endRow, startColumn, endColumn }) => [startRow, endRow, startColumn, endColumn])))
    .toEqual([[1, 1, 1, 1], [3, 3, 3, 3]])
  await expect(input).toHaveValue('Regions')
  await expect(page.getByRole('grid', { name: '工作表画布' })).toBeFocused()
  expect((await page.evaluate(() => window.selectionInputFixture.history())).undo).toBe(0)
})
