import { expect, test, type Page } from '@playwright/test'
import { fileURLToPath } from 'node:url'
import type { WorkbookModel } from '../../packages/office-studio/src/domain/model'
type Runtime = typeof import('../../examples/workbench/src/runtime')
const storeURL = '/@fs/' + fileURLToPath(new URL('../../packages/office-studio/src/features/charts/chart-object-clipboard-store.ts', import.meta.url)).replace(/\\/gu, '/')
const contentURL = '/@fs/' + fileURLToPath(new URL('../../packages/office-studio/src/features/charts/chart-object-clipboard.ts', import.meta.url)).replace(/\\/gu, '/')

async function state(page: Page) {
  return page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { studio } = await import(path) as Runtime
    const unitId = studio.activeWorkbookId, history = studio.editor.history.units[unitId]!
    return { model: JSON.parse(JSON.stringify(studio.getWorkbookModel(unitId))) as WorkbookModel,
      revision: studio.getWorkbookRevision(unitId), undo: history.undo.length, redo: history.redo.length }
  })
}
async function paste(page: Page, text: string, html = '') {
  await page.locator('.spreadsheet-canvas[aria-label="工作表画布"]').evaluate((element, content) => {
    const clipboardData = new DataTransfer()
    clipboardData.setData('text/plain', content.text); clipboardData.setData('text/html', content.html)
    element.dispatchEvent(new ClipboardEvent('paste', { bubbles: true, cancelable: true, clipboardData }))
  }, { text, html })
}

test.beforeEach(async ({ page }) => {
  await page.goto('/')
  await expect(page.getByRole('grid', { name: '工作表画布', exact: true })).toBeVisible()
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    const book = officeAPI.createWorkbook({ id: 'chart-sheet-clipboard', name: '图表页剪贴板' }), sheet = book.getActiveSheet()!
    sheet.getRange('A1:B3').setValues([['名称', '金额'], ['甲', 3], ['乙', 5]])
    const chartPage = await book.insertChartSheet(sheet.newChart('line').setSource({ sheetId: sheet.id,
      range: { startRow: 0, endRow: 2, startCol: 0, endCol: 1 }, orientation: 'columns' }).setCategoryField(0).setValueFields([1])
      .setTitle('主图复制').setAbsolutePosition(0, 0).setSize(640, 360).build(), { name: 'Chart Page' })
    book.setActiveSheet(chartPage)
  })
  await expect(page.getByTestId('sheet-footer').getByRole('tab', { name: 'Chart Page', exact: true })).toHaveAttribute('aria-selected', 'true')
  await expect(page.locator('.chart-hitbox').filter({ visible: true }).first()).toBeVisible()
})

test('chart-page text, HTML, native input and cut never edit the invisible worksheet cells', async ({ page }) => {
  const before = await state(page), grid = page.getByRole('group', { name: '工作表画布', exact: true })
  await grid.focus(); await grid.press('x'); await grid.press('F2'); await grid.press('Delete')
  await grid.evaluate(element => {
    element.dispatchEvent(new InputEvent('beforeinput', { bubbles: true, cancelable: true, inputType: 'insertText', data: '隐藏单元格' }))
    element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '中' }))
    element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '中文' }))
    element.dispatchEvent(new ClipboardEvent('cut', { bubbles: true, cancelable: true, clipboardData: new DataTransfer() }))
  })
  await paste(page, 'bad\tcell\n1\t2')
  await paste(page, 'bad HTML', '<table><tr><td>bad HTML</td></tr></table>')
  await paste(page, '', '<img src="https://example.test/untrusted.png">')
  await expect(page.locator('.canvas-cell-input')).toHaveCount(0)
  await expect(page.getByRole('textbox', { name: '公式编辑', exact: true })).toHaveCount(0)
  await expect.poll(async () => state(page)).toEqual(before)
})

test('primary-chart copy without a focused object pastes into Grid through the object clipboard without creating cell text', async ({ page }) => {
  const before = await state(page), chartPage = page.getByRole('group', { name: '工作表画布', exact: true })
  await chartPage.focus(); await chartPage.press('Control+c')
  const content = await page.evaluate(async ({ storePath, contentPath }) => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { studio } = await import(path) as Runtime
    const { chartObjectClipboardStore } = await import(storePath) as typeof import('../../packages/office-studio/src/features/charts/chart-object-clipboard-store')
    const { chartObjectClipboardContent } = await import(contentPath) as typeof import('../../packages/office-studio/src/features/charts/chart-object-clipboard')
    const store = chartObjectClipboardStore(studio.pinia)
    for (let attempts = 0; attempts < 100 && !store.clipboard; attempts++) await new Promise(resolve => setTimeout(resolve, 20))
    if (!store.clipboard) throw new Error('主图复制没有产生真实对象剪贴板。')
    return chartObjectClipboardContent(store.clipboard)
  }, { storePath: storeURL, contentPath: contentURL })
  const ownerName = before.model.sheets.find(sheet => !sheet.metadata?.officeChartSheet)!.name
  await page.getByTestId('sheet-footer').getByRole('tab', { name: ownerName, exact: true }).click()
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  await expect(grid).toBeVisible()
  const gridBefore = await state(page)
  await paste(page, content.plain, content.html)
  await expect.poll(async () => (await state(page)).model.charts?.length).toBe((before.model.charts?.length ?? 0) + 1)
  const after = await state(page)
  expect(after.model.sheets.map(sheet => sheet.cells)).toEqual(gridBefore.model.sheets.map(sheet => sheet.cells))
  expect(after.undo).toBe(gridBefore.undo + 1)
  await grid.press('Control+z')
  await expect.poll(async () => (await state(page)).model.charts?.length).toBe(before.model.charts?.length)
})
