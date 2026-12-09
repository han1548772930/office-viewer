import { expect, test, type Page } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

async function openPdf(page: Page) {
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台', exact: true }).getByRole('tab', { name: 'PDF' }).click()
  const workbench = page.locator('.pdf-workbench')
  await expect(workbench).toBeVisible()
  return workbench
}

test('PDF classic and grid keep shared tools and tabs in order, with editing tabs governed by mode', async ({ page }) => {
  const workbench = await openPdf(page)
  const ribbonTabs = workbench.locator('[data-tab-id]')
  const expectedTabs = ['文件', '开始', '插入', '表单', '脱敏', '批注', '视图']
  await expect(ribbonTabs).toHaveText(expectedTabs)
  const button = (name: string) => workbench.getByRole('button', { name, exact: true })
  const tab = (name: string) => workbench.getByRole('tab', { name, exact: true })
  for (const name of ['文件', '插入', '批注', '视图']) {
    await tab(name).click()
    await expect(button('快速保存')).toBeVisible()
    await expect(button('快速打印')).toBeVisible()
    await expect(button('手形工具')).toBeVisible()
    await expect(button('选择文字')).toBeVisible()
  }

  await button('编辑模式').click()
  await expect(ribbonTabs).toHaveText(['文件', '开始', '批注', '视图'])
  await expect(workbench.getByRole('combobox', { name: '转到页码' })).toBeVisible()
  await button('阅读模式').click()
  await expect(ribbonTabs).toHaveText(expectedTabs)

  await evaluateWorkbench(page, ({ officeAPI }) => { officeAPI.setRibbonType('grid') })
  const grid = workbench.getByTestId('ribbon-grid-toolbar')
  await expect(grid).toBeVisible()
  await expect(ribbonTabs).toHaveText(expectedTabs)
  const quickSave = grid.locator('[data-ribbon-item="pdf.ui.save"]').first()
  const quickPrint = grid.locator('[data-ribbon-item="pdf.ui.quick-print"]').first()
  expect((await quickSave.boundingBox())!.y).toBeLessThan((await quickPrint.boundingBox())!.y)

  await page.setViewportSize({ width: 650, height: 850 })
  await tab('视图').click()
  await grid.getByRole('button', { name: '更多功能', exact: true }).click()
  const continuous = page.getByRole('button', { name: '连续滚动', exact: true })
  await expect(continuous).toBeVisible()
  await continuous.click()
  await expect(workbench.locator('.pdf-page-strip')).toHaveClass(/is-continuous/)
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
  await workbench.getByRole('button', { name: '下一页', exact: true }).click()
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 1 页，共 2 页')
  await page.evaluate(() => (window as Window & { releasePdfRibbonGuards: () => void }).releasePdfRibbonGuards())
  await expect(workbench.getByRole('button', { name: '向右旋转', exact: true })).toBeEnabled()

  await viewport.press('ControlOrMeta+.')
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 2 页，共 2 页')
  await workbench.getByRole('button', { name: '上一页', exact: true }).click()
  const goNext = workbench.getByRole('button', { name: '扩展下一页', exact: true })
  if (!await goNext.isVisible()) await workbench.getByRole('button', { name: '更多功能', exact: true }).click()
  await expect(page.getByRole('button', { name: '扩展下一页', exact: true })).toBeVisible()
  await page.getByRole('button', { name: '扩展下一页', exact: true }).click()
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 2 页，共 2 页')
  await page.evaluate(() => (window as Window & { disposePdfRibbonPlugin: () => void }).disposePdfRibbonPlugin())
  await expect(goNext).toBeHidden()
})

test('PDF continuous view mounts a bounded page window and keeps status navigation in the current unit', async ({ page }) => {
  const workbench = await openPdf(page)
  const viewport = workbench.locator('.pdf-viewport')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    for (let index = 1; index < 12; index++) pdf.insertPage(index)
  })
  await workbench.getByRole('tab', { name: '视图', exact: true }).click()
  await workbench.getByRole('button', { name: '连续滚动', exact: true }).click()
  await expect.poll(() => viewport.locator('.pdf-page-canvas').count()).toBeGreaterThan(1)
  expect(await viewport.locator('.pdf-page-canvas').count()).toBeLessThanOrEqual(5)

  const number = workbench.getByRole('spinbutton', { name: '跳转页码' })
  await number.fill('10')
  await number.press('Enter')
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 10 页，共 12 页')
  await expect(viewport.locator('[data-pdf-current-page="true"]')).toBeInViewport()
  await viewport.evaluate(element => { element.scrollTop = 0 })
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 1 页，共 12 页')
  await workbench.getByRole('button', { name: '单页', exact: true }).click()
  await expect(viewport.locator('.pdf-page-canvas')).toHaveCount(1)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(11)
})
