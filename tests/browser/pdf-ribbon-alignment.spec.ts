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
  await expect(number).toHaveValue('1')
  await viewport.press('ControlOrMeta+.')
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

test('PDF zoom aliases and footer respect shared locks and cancellable zoom events', async ({ page }) => {
  const workbench = await openPdf(page)
  const status = workbench.getByRole('contentinfo', { name: 'PDF 状态栏' })
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const unitId = officeAPI.getActivePdf()!.getId()
    studio.executeCommandSync('pdf.ui.set-zoom', { unitId, zoom: 100 })
    const lock = studio.acquireCommandLock(['pdf.ui.set-zoom'], { id: 'pdf-zoom-test', message: '缩放已锁定' }, { unitId })
    Object.assign(window, { releasePdfZoomLock: () => lock.dispose() })
    studio.executeCommandSync('pdf.ui.zoom-in', { unitId })
    studio.executeCommandSync('pdf.ui.fit-width', { unitId })
  })
  await expect(status.getByRole('button', { name: '重置缩放' })).toHaveText('100%')
  await expect(status.getByRole('button', { name: '放大', exact: true })).toBeDisabled()
  await expect(status.getByRole('button', { name: '缩小', exact: true })).toBeDisabled()
  await page.evaluate(() => (window as Window & { releasePdfZoomLock: () => void }).releasePdfZoomLock())
  await evaluateWorkbench(page, ({ studio }) => {
    const cancel = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id === 'pdf.ui.set-zoom') event.cancel = true
    })
    Object.assign(window, { releasePdfZoomEvent: () => cancel.dispose() })
  })
  await status.getByRole('button', { name: '放大', exact: true }).click()
  await expect(status.getByRole('button', { name: '重置缩放' })).toHaveText('100%')
  await page.evaluate(() => (window as Window & { releasePdfZoomEvent: () => void }).releasePdfZoomEvent())
  await status.getByRole('button', { name: '放大', exact: true }).click()
  await expect(status.getByRole('button', { name: '重置缩放' })).toHaveText('110%')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(0)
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

test('PDF visible neighboring pages accept the first ink gesture and keep the annotation tool', async ({ page }) => {
  const workbench = await openPdf(page)
  const ids = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!
    pdf.insertPage(1)
    studio.executeCommandSync('pdf.ui.set-zoom', { unitId: pdf.getId(), zoom: 25 })
    studio.executeCommandSync('pdf.ui.annotation-ink', { unitId: pdf.getId() })
    return pdf.getPages().map(page => page.id)
  })
  const paper = workbench.locator(`[data-pdf-page-id="${ids[1]}"] .pdf-page-canvas`)
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  await expect(paper).toHaveAttribute('data-pdf-annotation-tool', 'ink')
  const bounds = (await paper.boundingBox())!
  await page.mouse.move(bounds.x + bounds.width * .2, bounds.y + bounds.height * .2)
  await page.mouse.down()
  await page.mouse.move(bounds.x + bounds.width * .7, bounds.y + bounds.height * .35, { steps: 8 })
  await page.mouse.up()
  await expect.poll(() => evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return pdf.getPages().map(page => pdf.getAnnotations(page.id).filter(item => item.kind === 'ink').length)
  })).toEqual([0, 1])
  await expect(paper).toHaveAttribute('data-pdf-annotation-tool', 'ink')
  await workbench.locator('.pdf-viewport').press('ControlOrMeta+z')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return pdf.getAnnotations(pdf.getPages()[1]!.id).length
  })).toBe(0)
})

test('switching from an inline draft to another PDF tool commits once and respects IME', async ({ page }) => {
  const workbench = await openPdf(page)
  const id = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    const id = target.addContentObject({ kind: 'text', text: 'Before', bounds: [.2, .2, .6, .32] })!
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    return id
  })
  const paper = workbench.locator('[data-pdf-current-page=true] .pdf-page-canvas')
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const size = (await paper.boundingBox())!
  await paper.dblclick({ position: { x: size.width * .3, y: size.height * .25 } })
  const input = paper.getByRole('textbox', { name: '编辑页内文字' })
  await expect(input).toBeFocused()
  await input.fill('After')
  await input.dispatchEvent('compositionstart')
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    studio.executeCommandSync('pdf.ui.hand', { unitId: officeAPI.getActivePdf()!.getId() })
  })
  await expect(input).toBeVisible()
  await input.dispatchEvent('compositionend', { data: 'After' })
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    studio.executeCommandSync('pdf.ui.hand', { unitId: officeAPI.getActivePdf()!.getId() })
  })
  await expect(input).toBeHidden()
  const text = () => evaluateWorkbench(page, ({ officeAPI }, id) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getContentObjects().find(item => item.id === id)?.text, id)
  await expect.poll(text).toBe('After')
  await workbench.locator('.pdf-viewport').press('ControlOrMeta+z')
  await expect.poll(text).toBe('Before')
})

test('continuous PDF format painter applies to two objects, keeps native history and exits on Escape', async ({ page }) => {
  const workbench = await openPdf(page)
  const ids = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    const ids = [0, 1, 2].map(index => target.addContentObject({ kind: 'text', text: String(index),
      bounds: [.2, .15 + index * .2, .5, .25 + index * .2], bold: index === 0, fontSize: index === 0 ? 22 : 12 })!)
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    return ids
  })
  const paper = workbench.locator('[data-pdf-current-page=true] .pdf-page-canvas')
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  let size = (await paper.boundingBox())!
  await paper.click({ position: { x: size.width * .3, y: size.height * .2 } })
  const painter = workbench.getByRole('button', { name: '格式刷', exact: true })
  await painter.dblclick()
  await expect(painter).toHaveAttribute('aria-pressed', 'true')
  for (const index of [1, 2]) {
    await expect(paper).toHaveAttribute('aria-busy', 'false')
    size = (await paper.boundingBox())!
    await paper.click({ position: { x: size.width * .3, y: size.height * (.2 + index * .2) } })
    await expect(painter).toHaveAttribute('aria-pressed', 'true')
  }
  const formats = () => evaluateWorkbench(page, ({ officeAPI }, ids) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getContentObjects()
    .filter(object => ids.includes(object.id)).map(object => ({ bold: object.bold, fontSize: object.fontSize })), ids)
  await expect.poll(formats).toEqual(Array.from({ length: 3 }, () => ({ bold: true, fontSize: 22 })))
  const viewport = workbench.locator('.pdf-viewport')
  await viewport.press('Escape')
  await expect(painter).toHaveAttribute('aria-pressed', 'false')
  await viewport.press('ControlOrMeta+z')
  await expect.poll(formats).toEqual([{ bold: true, fontSize: 22 }, { bold: true, fontSize: 22 }, { bold: false, fontSize: 12 }])
})
