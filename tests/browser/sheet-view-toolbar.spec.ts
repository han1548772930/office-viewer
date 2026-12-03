import { expect, test, type Page } from '@playwright/test'
import type { WorkbookModel } from '../../packages/office-studio/src/domain/model'

type Runtime = typeof import('../../examples/workbench/src/runtime')

async function capture(page: Page) {
  return page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { studio } = await import(path) as Runtime
    const unitId = studio.activeWorkbookId
    const history = studio.editor.history.units[unitId]!
    return {
      model: JSON.parse(JSON.stringify(studio.getWorkbookModel(unitId))) as WorkbookModel,
      revision: studio.getWorkbookRevision(unitId), undo: history.undo.length, redo: history.redo.length,
      dirty: studio.editor.history.isDirty(unitId),
    }
  })
}

test.beforeEach(async ({ page }) => {
  await page.goto('/')
  await expect(page.getByRole('grid', { name: '工作表画布', exact: true })).toBeVisible()
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    const book = officeAPI.createWorkbook({ id: 'sheet-view-operations', name: '视图操作' })
    book.getActiveSheet()!.getRange('A1:C3').setValues([['标题', '金额', '备注'], ['东', 20, '保留'], ['西', 30, '原文']])
  })
  const name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.fill('B2')
  await name.press('Enter')
  await page.getByTestId('workbench-ribbon').getByRole('tab', { name: '视图', exact: true }).click()
})

test('crosshair toggle and color selection preserve workbook content, history and focus', async ({ page }) => {
  const ribbon = page.getByTestId('workbench-ribbon')
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  const toggle = ribbon.getByRole('button', { name: '十字高亮', exact: true })
  const options = ribbon.getByRole('button', { name: '十字高亮选项', exact: true })
  const before = await capture(page)
  await expect(toggle).toHaveAttribute('aria-pressed', 'false')
  await toggle.click()
  await expect(toggle).toHaveAttribute('aria-pressed', 'true')
  await expect(grid).toBeFocused()
  expect(await capture(page)).toEqual(before)
  await toggle.click()
  await expect(toggle).toHaveAttribute('aria-pressed', 'false')
  await options.click()
  await page.getByRole('menu', { name: '十字高亮', exact: true }).getByRole('menuitem', { name: '紫色', exact: true }).click()
  await expect(toggle).toHaveAttribute('aria-pressed', 'true')
  await expect(grid).toBeFocused()
  expect(await capture(page)).toEqual(before)
  await options.click()
  await expect(page.getByRole('menu', { name: '十字高亮', exact: true }).getByRole('menuitem', { name: '紫色', exact: true })).toHaveClass(/ant-menu-item-selected/)
})

test('crosshair operations keep the cell input draft and return focus without committing it', async ({ page }) => {
  const ribbon = page.getByTestId('workbench-ribbon')
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  const before = await capture(page)
  await grid.press('F2')
  const editor = page.locator('.canvas-cell-input input')
  await expect(editor).toBeVisible()
  await editor.fill('未提交的编辑')
  await ribbon.getByRole('button', { name: '十字高亮', exact: true }).click()
  await expect(editor).toHaveValue('未提交的编辑')
  await expect(editor).toBeFocused()
  expect(await capture(page)).toEqual(before)
  await ribbon.getByRole('button', { name: '十字高亮选项', exact: true }).click()
  await page.getByRole('menu', { name: '十字高亮', exact: true }).getByRole('menuitem', { name: '绿色', exact: true }).click()
  await expect(editor).toHaveValue('未提交的编辑')
  await expect(editor).toBeFocused()
  expect(await capture(page)).toEqual(before)
  await editor.press('Escape')
  await expect(editor).not.toBeVisible()
  expect(await capture(page)).toEqual(before)
})


test('freeze first row at a scrolled origin and undo through the same workbook history', async ({ page }) => {
  const ribbon = page.getByTestId('workbench-ribbon')
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  const scroller = page.locator('.canvas-scroll').filter({ visible: true })
  await scroller.evaluate(element => { element.scrollTop = 212 })
  await expect.poll(() => scroller.evaluate(element => element.scrollTop)).toBeGreaterThan(150)
  const initial = await capture(page)
  await ribbon.getByRole('button', { name: '冻结窗格选项', exact: true }).click()
  const menu = page.getByRole('menu', { name: '冻结窗格', exact: true })
  await expect(menu.getByRole('menuitem')).toHaveCount(6)
  await menu.getByRole('menuitem', { name: '冻结首行', exact: true }).click()
  const frozen = await capture(page), sheet = frozen.model.sheets[0]!
  expect(sheet.frozenRows).toBe(1)
  expect(sheet.frozenFirstRow).toBeGreaterThan(0)
  expect(frozen.undo).toBe(initial.undo + 1)
  await expect(grid).toBeFocused()
  await grid.press('Control+z')
  await expect.poll(async () => (await capture(page)).model.sheets[0]!.frozenRows).toBe(0)
  expect((await capture(page)).model.sheets[0]!.frozenFirstRow).toBeUndefined()
})


test('footer palette shares toolbar state and the gridline button owns the same content command', async ({ page }) => {
  const before = await capture(page), footer = page.getByTestId('sheet-footer'), ribbon = page.getByTestId('workbench-ribbon')
  await footer.getByRole('button', { name: '底栏十字高亮颜色', exact: true }).click()
  const colors = page.getByRole('group', { name: '十字高亮颜色', exact: true })
  await expect(colors.getByRole('button')).toHaveCount(16)
  await colors.getByRole('button', { name: '浅绿色', exact: true }).click()
  await expect(footer.getByRole('button', { name: '底栏十字高亮', exact: true })).toHaveAttribute('aria-pressed', 'true')
  await expect(ribbon.getByRole('button', { name: '十字高亮', exact: true })).toHaveAttribute('aria-pressed', 'true')
  expect(await capture(page)).toEqual(before)
  await footer.getByRole('button', { name: '底栏网格线', exact: true }).click()
  await expect(ribbon.getByRole('button', { name: '网格线', exact: true })).toHaveAttribute('aria-pressed', 'false')
  expect((await capture(page)).undo).toBe(before.undo + 1)
})

test('zoom scales the current origin and returning to a tab restores its own zoom and scroll without an edit', async ({ page }) => {
  const firstName = await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    const book = officeAPI.getActiveWorkbook()!, first = book.getActiveSheet()!
    book.insertSheet('另一张表').zoom(1.5)
    book.setActiveSheet(first)
    return first.getSheetName()
  })
  const footer = page.getByTestId('sheet-footer'), scroller = page.locator('.canvas-scroll').filter({ visible: true })
  const readScroll = () => scroller.evaluate(element => [element.scrollLeft, element.scrollTop])
  await scroller.evaluate(element => { element.scrollTo(224, 260) })
  await expect.poll(readScroll).toEqual([224, 260])
  const before = await capture(page)
  await footer.getByRole('button', { name: '放大工作表', exact: true }).click()
  await expect(footer.getByRole('button', { name: '恢复工作表缩放', exact: true })).toHaveText('110%')
  await expect.poll(async () => { const [left, top] = await readScroll(); return Math.abs(left! - 246.4) < 1 && Math.abs(top! - 286) < 1 }).toBe(true)
  expect(await capture(page)).toEqual(before)
  await footer.getByRole('tab', { name: '另一张表', exact: true }).click()
  await expect(footer.getByRole('button', { name: '恢复工作表缩放', exact: true })).toHaveText('150%')
  await expect.poll(readScroll).toEqual([0, 0])
  await scroller.evaluate(element => { element.scrollTo(80, 96) })
  await expect.poll(readScroll).toEqual([80, 96])
  await footer.getByRole('tab', { name: firstName, exact: true }).click()
  await expect(footer.getByRole('button', { name: '恢复工作表缩放', exact: true })).toHaveText('110%')
  await expect.poll(async () => { const [left, top] = await readScroll(); return Math.abs(left! - 246.4) < 1 && Math.abs(top! - 286) < 1 }).toBe(true)
})

test('formula bar drag picks a range while preserving the edited cell and adds a single history on confirm', async ({ page }) => {
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true }), name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.fill('C1')
  await name.press('Enter')
  await page.getByTestId('sheet-footer').getByRole('button', { name: '底栏十字高亮', exact: true }).click()
  const editor = page.getByRole('textbox', { name: '公式编辑', exact: true })
  await editor.fill('=SUM(')
  await expect(editor).toBeFocused()
  const before = await capture(page), box = (await grid.boundingBox())!
  // Default 44/26 headers, 112px columns and 26px rows; select B2 through B3.
  const x = box.x + 44 + 112 + 40, y = box.y + 26 + 26 + 10
  await page.mouse.move(x, y)
  await page.mouse.down()
  await page.mouse.move(x, y + 26, { steps: 4 })
  expect(await capture(page)).toEqual(before)
  await page.mouse.up()
  await expect(editor).toHaveValue('=SUM(B2:B3')
  await expect(editor).toBeFocused()
  await expect(name).toHaveValue('C1')
  expect(await capture(page)).toEqual(before)
  await editor.press('End')
  await page.keyboard.insertText(')')
  await editor.press('Enter')
  await expect.poll(async () => {
    const after = await capture(page)
    const cell = Object.values(after.model.sheets[0]!.cells).find(cell => cell.row === 0 && cell.col === 2)
    return [cell?.formula, after.undo - before.undo]
  }).toEqual(['=SUM(B2:B3)', 1])
})
