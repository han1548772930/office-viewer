import { expect, test } from '@playwright/test'

const grid = page => page.getByRole('grid', { name: '工作表画布', exact: true })
const runtime = async page => page.evaluate(async () => {
  const { studio } = await import('/src/runtime.ts')
  const id = studio.activeWorkbookId, book = studio.getWorkbookModel(id), history = studio.editor.history.units[id]
  return { value: book.sheets.find(sheet => sheet.id === book.activeSheetId).cells['0:0']?.value,
    undo: history?.undo.length ?? 0, closed: window.modalFocusClosed ?? 0 }
})

test.beforeEach(async ({ page }) => {
  await page.goto('/')
  await expect(grid(page)).toBeVisible()
  await page.evaluate(async () => {
    const { officeAPI } = await import('/src/runtime.ts')
    officeAPI.createWorkbook({ id: 'modal-focus', name: '弹层焦点' }).getActiveSheet().getRange('A1').setValue('原始内容')
    window.modalFocusClosed = 0
  })
  const name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.fill('A1'); await name.press('Enter')
  await expect(grid(page)).toBeFocused()
})

async function editAfterClose(page, before) {
  await expect(grid(page)).toBeFocused()
  await grid(page).press('F2')
  const editor = page.locator('.canvas-cell-input input, .canvas-cell-input textarea')
  await expect(editor).toBeFocused(); await editor.fill('关闭弹窗后编辑'); await editor.press('Enter')
  await expect.poll(async () => (await runtime(page)).value).toBe('关闭弹窗后编辑')
  expect((await runtime(page)).undo).toBe(before.undo + 1)
  await grid(page).press('Control+z')
  await expect.poll(async () => (await runtime(page)).value).toBe(before.value)
}

for (const layout of ['classic', 'grid']) test(`${layout}: closing feature search restores the sheet input owner and one reversible edit`, async ({ page }) => {
  await page.evaluate(async layout => { const { officeAPI } = await import('/src/runtime.ts'); officeAPI.setRibbonType(layout) }, layout)
  const before = await runtime(page)
  await grid(page).press('Control+Shift+p')
  const dialog = page.getByRole('dialog', { name: '搜索功能', exact: true })
  await expect(dialog.getByRole('combobox')).toBeFocused()
  await dialog.getByRole('button', { name: '关闭', exact: true }).click()
  await expect(dialog).toBeHidden()
  expect(await runtime(page)).toEqual(before)
  await editAfterClose(page, before)
})

test('Facade dialog closes once after composition and releases its owner before the next sheet edit', async ({ page }) => {
  const before = await runtime(page)
  await page.evaluate(async () => {
    const { officeAPI } = await import('/src/runtime.ts')
    window.modalFocusHandle = officeAPI.openDialog({ id: 'focus-extension', title: '扩展焦点',
      component: { render: () => '扩展对话框正文' }, onClose: () => { window.modalFocusClosed++ } })
  })
  const dialog = page.getByRole('dialog', { name: '扩展焦点', exact: true }), body = dialog.getByText('扩展对话框正文', { exact: true })
  await expect(body).toBeVisible()
  await body.dispatchEvent('compositionstart', { data: '中' })
  await page.keyboard.press('Escape'); await expect(dialog).toBeVisible()
  expect(await runtime(page)).toEqual(before)
  await body.dispatchEvent('compositionend', { data: '中' })
  await dialog.getByRole('button', { name: '关闭', exact: true }).click()
  await expect(dialog).toBeHidden()
  await expect.poll(async () => (await runtime(page)).closed).toBe(1)
  await page.evaluate(() => window.modalFocusHandle.dispose())
  expect((await runtime(page)).closed).toBe(1)
  await editAfterClose(page, before)
})

test('canceling the chart move dialog restores its selected chart without creating history', async ({ page }) => {
  await page.evaluate(async () => {
    const { officeAPI } = await import('/src/runtime.ts'), sheet = officeAPI.getActiveWorkbook().getActiveSheet()
    sheet.getRange('A1:B3').setValues([['Category', 'Amount'], ['East', 7], ['West', 3]])
    const chart = sheet.newChart('bar').setSource({ sheetId: sheet.id,
      range: { startRow: 0, endRow: 2, startCol: 0, endCol: 1 }, orientation: 'columns' })
      .setValueFields([1]).setTitle('Focus chart').setAbsolutePosition(100, 100).setSize(480, 300).build()
    await sheet.insertChart(chart)
  })
  const chart = page.getByRole('button', { name: 'Focus chart', exact: true })
  await expect(chart).toHaveAttribute('data-rendered', 'true')
  await chart.click()
  const before = await runtime(page)
  await page.getByRole('button', { name: '图表菜单', exact: true }).click()
  await page.getByRole('menuitem', { name: '移动图表', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '移动图表', exact: true })
  await expect(dialog).toBeVisible()
  await dialog.getByRole('button', { name: /^取\s*消$/u }).click()
  await expect(dialog).toBeHidden(); await expect(chart).toBeFocused()
  expect(await runtime(page)).toEqual(before)
})
