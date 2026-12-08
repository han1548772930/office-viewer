import { expect, test, type Page } from '@playwright/test'
import { fileURLToPath } from 'node:url'
import { evaluateWorkbench } from './helpers/workbench-runtime'

const importPath = fileURLToPath(new URL('../fixtures/exchange/exchange-synthetic-sheets.xlsx', import.meta.url))
const grid = (page: Page) => page.getByRole('grid', { name: '工作表画布', exact: true })
const editor = (page: Page) => page.locator('.canvas-cell-input')

async function goToCell(page: Page, address: string) {
  const nameBox = page.getByRole('textbox', { name: '名称框', exact: true })
  await nameBox.fill(address)
  await nameBox.press('Enter')
  await expect(grid(page)).toBeFocused()
}

async function editCell(page: Page, address: string, tag: 'INPUT' | 'TEXTAREA' = 'INPUT') {
  await goToCell(page, address)
  await grid(page).press('F2')
  const input = editor(page).locator('input, textarea')
  await expect(input).toBeFocused()
  expect(await input.evaluate(element => element.tagName)).toBe(tag)
  await expect(editor(page)).toHaveCSS('border-top-style', 'solid')
  await expect(editor(page)).toHaveCSS('border-top-width', '2px')
  expect(await input.evaluate(element => {
    const rings: string[] = []
    for (let node: Element | null = element; node; node = node.parentElement) {
      const style = getComputedStyle(node)
      if (style.outlineStyle !== 'none' || style.boxShadow !== 'none') rings.push(node.className.toString())
      if (node.classList.contains('canvas-cell-input')) break
      if (Number.parseFloat(style.borderTopWidth) > 0) rings.push(node.className.toString())
    }
    return rings
  })).toEqual([])
  return input
}

function cellState(page: Page, address: string) {
  return evaluateWorkbench(page, ({ officeAPI }, reference) => {
    const range = officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange(reference)
    return { value: range.getValue(), formula: range.getFormula() }
  }, address)
}

test.beforeEach(async ({ page }) => {
  await page.goto('/')
  const chooser = page.waitForEvent('filechooser')
  await page.getByRole('button', { name: '打开 Office 文件', exact: true }).click()
  await (await chooser).setFiles(importPath)
  await expect(page.getByRole('button', { name: '重命名当前文件', exact: true })).toHaveText('exchange-synthetic-sheets.xlsx')
  await expect(page.locator('.workspace-task-strip')).toBeHidden()
  await expect(grid(page)).toBeVisible()
})

test('imported text, number, currency, formula and empty cells each keep one focused frame', async ({ page }) => {
  const cases = [
    ['A1', 'Synthetic Item', 'Updated item', 'Updated item', ''],
    ['B2', '3', '7', 7, ''],
    ['C2', '12.5', '13.25', 13.25, ''],
    ['D2', '=B2*C2', '=B2+1', 8, '=B2+1'],
    ['D9', '', 'created', 'created', ''],
  ] as const
  for (const [address, source, draft, value, formula] of cases) {
    const before = await cellState(page, address)
    let input = await editCell(page, address)
    await expect(input).toHaveValue(source)
    await input.fill(draft)
    await input.press('Escape')
    await expect(editor(page)).toHaveCount(0)
    await expect(grid(page)).toBeFocused()
    expect(await cellState(page, address)).toEqual(before)

    input = await editCell(page, address)
    await input.fill(draft)
    await input.press('Enter')
    await expect(editor(page)).toHaveCount(0)
    await expect.poll(() => cellState(page, address)).toEqual({ value, formula })
    await grid(page).press('Control+z')
    await expect.poll(() => cellState(page, address)).toEqual(before)
    await grid(page).press('Control+y')
    await expect.poll(() => cellState(page, address)).toEqual({ value, formula })
  }
})

test('the editor frame follows wrap, dates, merges, frozen panes and protection after import', async ({ page }) => {
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const book = officeAPI.getActiveWorkbook()!, sheet = book.getActiveSheet()!
    studio.regionalSettings.setRegion('en-US')
    sheet.getRange('G2').setValue('first\nsecond').setWrap(true)
    sheet.getRange('G3').setValue(46364).setNumberFormat('m/d/yyyy')
    sheet.getRange('G4').setValue('merged')
    sheet.getRange('G4:H5').merge()
    sheet.setFrozenColumns(1)
    studio.setWorksheetZoomRatio(book.getId(), sheet.getSheetId(), 2)
  })
  const wrapped = await editCell(page, 'G2', 'TEXTAREA')
  await expect(wrapped).toHaveValue('first\nsecond')
  await wrapped.fill('third\nlast')
  await wrapped.press('Enter')
  await expect.poll(() => cellState(page, 'G2')).toEqual({ value: 'third\nlast', formula: '' })

  const date = await editCell(page, 'G3')
  await date.fill('12/09/2026')
  await date.press('Enter')
  const serial = (Date.UTC(2026, 11, 9) - Date.UTC(1899, 11, 30)) / 86_400_000
  await expect.poll(() => cellState(page, 'G3')).toEqual({ value: serial, formula: '' })

  const merged = await editCell(page, 'H5')
  await expect(merged).toHaveValue('merged')
  await merged.fill('merged update')
  await merged.press('Enter')
  await expect.poll(() => cellState(page, 'G4')).toEqual({ value: 'merged update', formula: '' })
  expect(await cellState(page, 'H5')).toEqual({ value: null, formula: '' })

  expect(await evaluateWorkbench(page, async ({ officeAPI, studio }) => {
    const book = officeAPI.getActiveWorkbook()!, sheet = book.getActiveSheet()!
    officeAPI.toggleDarkMode(true)
    studio.setWorksheetZoomRatio(book.getId(), sheet.getSheetId(), 0.5)
    return sheet.protectSheet()
  })).toBe(true)
  await goToCell(page, 'A1')
  await grid(page).press('F2')
  await expect(editor(page)).toHaveCount(0)
  await expect(grid(page)).toBeFocused()
  expect(await cellState(page, 'A1')).toEqual({ value: 'Synthetic Item', formula: '' })
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveWorkbook()!.getActiveSheet()!.unprotectSheet())).toBe(true)
  await (await editCell(page, 'A1')).press('Escape')
})
