import { expect, test, type Page } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

async function openPdf(page: Page) {
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台', exact: true }).getByRole('tab', { name: 'PDF' }).click()
  const workbench = page.locator('.pdf-workbench')
  await expect(workbench).toBeVisible()
  return workbench
}

test('PDF classic and grid present the four Univer tabs and their leading controls', async ({ page }) => {
  const workbench = await openPdf(page)
  const ribbonTabs = workbench.locator('[data-tab-id]')
  const expectedTabs = ['开始', '插入', '批注', '视图']
  await expect(ribbonTabs).toHaveText(expectedTabs)
  const button = (name: string) => workbench.getByRole('button', { name, exact: true })
  const tab = (name: string) => workbench.getByRole('tab', { name, exact: true })
  for (const [name, tool] of [['开始', '组织页面'], ['插入', '分割线'], ['批注', '高亮'], ['视图', '连续滚动']]) {
    await tab(name!).click()
    await expect(button(tool!)).toBeVisible()
  }

  await button('编辑模式').click()
  await expect(ribbonTabs).toHaveText(expectedTabs)
  await expect(button('插入空白页')).toBeDisabled()
  await tab('视图').click()
  await button('阅读模式').click()
  await expect(ribbonTabs).toHaveText(expectedTabs)

  await evaluateWorkbench(page, ({ officeAPI }) => { officeAPI.setRibbonType('grid') })
  const grid = workbench.getByTestId('ribbon-grid-toolbar')
  await expect(grid).toBeVisible()
  await expect(ribbonTabs).toHaveText(expectedTabs)
  const undo = grid.locator('[data-ribbon-item="pdf.command.undo"]').first()
  const redo = grid.locator('[data-ribbon-item="pdf.command.redo"]').first()
  expect((await undo.boundingBox())!.y).toBeLessThan((await redo.boundingBox())!.y)

  await page.setViewportSize({ width: 480, height: 850 })
  await tab('视图').click()
  await grid.getByRole('button', { name: '更多功能', exact: true }).click()
  const files = page.getByRole('button', { name: '文件工具', exact: true })
  await expect(files).toBeVisible()
  await files.click()
  await expect(tab('文件')).toHaveAttribute('aria-selected', 'true')
})

test('PDF commands share cancellable events and unit locks across toolbar, menu, shortcuts and status bar', async ({ page }) => {
  const workbench = await openPdf(page)
  const viewport = workbench.locator('.pdf-viewport')
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!
    pdf.insertPage(1)
    const id = pdf.getId()
    const native = studio.acquireCommandLock(['pdf.command.change-pages'], { id: 'pdf-ribbon-test', message: '页面操作已锁定' }, { unitId: id })
    const cancel = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.unitId === id && event.id === 'pdf.ui.go-to-page') event.cancel = true
    })
    const menu = officeAPI.createMenu({ id: 'pdf-next-page', title: '扩展下一页', action: 'pdf.ui.next-page' })
    menu.appendTo('ribbon.start.pdf-test')
    const shortcut = officeAPI.getShortcut().registerShortcut({ id: 'pdf-next-page', binding: 'Mod+.', commandId: 'pdf.ui.next-page' })
    Object.assign(window, { releasePdfRibbonGuards: () => { native.dispose(); cancel.dispose() }, disposePdfRibbonPlugin: () => { menu.dispose(); shortcut.dispose() } })
  })
  await expect(workbench.getByRole('button', { name: '向右旋转', exact: true })).toBeDisabled()
  const number = workbench.getByRole('spinbutton', { name: '跳转页码' })
  await number.fill('2')
  await number.press('Enter')
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 1 页，共 2 页')
  await page.evaluate(() => (window as Window & { releasePdfRibbonGuards: () => void }).releasePdfRibbonGuards())
  await expect(workbench.getByRole('button', { name: '向右旋转', exact: true })).toBeEnabled()

  await viewport.press('ControlOrMeta+.')
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 2 页，共 2 页')
  await number.fill('1')
  await number.press('Enter')
  const goNext = workbench.getByRole('button', { name: '扩展下一页', exact: true })
  if (!await goNext.isVisible()) await workbench.getByRole('button', { name: '更多功能', exact: true }).click()
  await expect(page.getByRole('button', { name: '扩展下一页', exact: true })).toBeVisible()
  await page.getByRole('button', { name: '扩展下一页', exact: true }).click()
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 2 页，共 2 页')
  await page.evaluate(() => (window as Window & { disposePdfRibbonPlugin: () => void }).disposePdfRibbonPlugin())
  await expect(goNext).toBeHidden()
})

test('PDF thumbnail scrolling, selection, center scrolling and zoom preserve the current reading page', async ({ page }) => {
  const workbench = await openPdf(page)
  const viewport = workbench.locator('.pdf-viewport')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    for (let index = 1; index < 12; index++) pdf.insertPage(index)
  })
  await expect(viewport.locator('.pdf-page-strip')).toHaveClass(/is-continuous/)
  expect(await viewport.locator('.pdf-page-canvas').count()).toBeLessThanOrEqual(5)
  const thumbnails = workbench.getByRole('complementary', { name: '页面缩略图' })
  await thumbnails.locator('.pdf-thumbnails-scroll').evaluate(element => { element.scrollTop = 1260 })
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 1 页，共 12 页')
  const seventh = thumbnails.getByRole('button', { name: '第 7 页', exact: true })
  await seventh.click()
  await expect(seventh).toHaveAttribute('aria-current', 'page')
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 7 页，共 12 页')

  const number = workbench.getByRole('spinbutton', { name: '跳转页码' })
  await number.fill('10')
  await number.press('Enter')
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 10 页，共 12 页')
  await expect(viewport.locator('[data-pdf-current-page="true"]')).toBeInViewport()
  await expect(thumbnails.getByRole('button', { name: '第 10 页', exact: true })).toBeInViewport()
  await workbench.getByRole('slider', { name: 'PDF 缩放' }).press('ArrowRight')
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 10 页，共 12 页')
  await expect(viewport.locator('[data-pdf-current-page="true"]')).toBeInViewport()
  await viewport.evaluate(element => { element.scrollTop = 0 })
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 1 页，共 12 页')
  await expect(thumbnails.getByRole('button', { name: '第 1 页', exact: true })).toBeInViewport()
  await workbench.getByRole('tab', { name: '视图', exact: true }).click()
  await workbench.getByRole('button', { name: '连续滚动', exact: true }).click()
  await expect(viewport.locator('.pdf-page-canvas')).toHaveCount(1)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(11)
})

test('PDF page organizer uses one native history item for multi-page rotation and restores the reading page', async ({ page }) => {
  const workbench = await openPdf(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    pdf.insertPage(1)
    pdf.insertPage(2)
  })
  await workbench.getByRole('button', { name: '组织页面', exact: true }).click()
  const organizer = page.getByRole('dialog', { name: '组织页面' })
  const second = organizer.getByRole('button', { name: '第 2 页', exact: true })
  await second.click()
  await organizer.getByRole('button', { name: '第 3 页', exact: true }).click({ modifiers: ['Shift'] })
  await organizer.getByRole('button', { name: '向右旋转所选页' }).click()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPages().map(page => page.rotation))).toEqual([0, 90, 90])
  await second.dblclick()
  await expect(organizer).toBeHidden()
  const viewport = workbench.locator('.pdf-viewport')
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 2 页，共 3 页')
  await viewport.press('ControlOrMeta+z')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPages().map(page => page.rotation))).toEqual([0, 0, 0])
})
