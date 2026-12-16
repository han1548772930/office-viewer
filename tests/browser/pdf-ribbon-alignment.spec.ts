import { expect, test, type Page } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

async function openPdf(page: Page, recording = false) {
  await page.goto(recording ? '/?pdfRecording=1' : '/')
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
  const files = page.getByRole('button', { name: '文件工具', exact: true })
  if (!await files.isVisible()) await grid.getByRole('button', { name: '更多功能', exact: true }).click()
  await expect(files).toBeVisible()
  await files.click()
  await expect(tab('文件')).toHaveAttribute('aria-selected', 'true')
})

test('RTL swaps only the PDF history icons; the leading undo still removes the inserted page', async ({ page }) => {
  const workbench = await openPdf(page)
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    officeAPI.setRibbonType('grid')
    studio.regionalSettings.setDirection('ltr')
    officeAPI.getActivePdf()!.insertPage(1)
  })
  const grid = workbench.getByTestId('ribbon-grid-toolbar')
  const icon = (id: string) => grid.locator(`[data-ribbon-item="pdf.command.${id}"] .ribbon-button-icon svg`).first().evaluate(svg => svg.innerHTML)
  const undo = await icon('undo'), redo = await icon('redo')
  expect(undo).not.toBe(redo)
  await evaluateWorkbench(page, ({ studio }) => studio.regionalSettings.setDirection('rtl'))
  await expect.poll(() => icon('undo')).toBe(redo)
  await expect.poll(() => icon('redo')).toBe(undo)
  await grid.getByRole('button', { name: '撤销', exact: true }).click()
  await expect.poll(() => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageCount())).toBe(1)
  await expect(grid.getByRole('button', { name: '重做', exact: true })).toBeEnabled()
})

test('shortcut panel shows grouped plugin bindings and removes them on release while open', async ({ page }) => {
  const workbench = await openPdf(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const registration = officeAPI.getShortcut().registerShortcut({ id: 'pdf-plugin-next', binding: 'Mod+F8', commandId: 'pdf.ui.next-page',
      group: '20_plugin', groupTitle: '扩展导航', description: '插件下一页' })
    Object.assign(window, { releasePanelShortcut: () => registration.dispose() })
  })
  await workbench.locator('.pdf-viewport').press('ControlOrMeta+Backslash')
  const panel = page.getByRole('dialog', { name: '快捷键面板', exact: true })
  await expect(panel.getByRole('heading', { name: '扩展导航' })).toBeVisible()
  await expect(panel.getByText('插件下一页')).toBeVisible()
  await page.evaluate(() => (window as Window & { releasePanelShortcut(): void }).releasePanelShortcut())
  await expect(panel.getByText('插件下一页')).toHaveCount(0)
  await expect(panel.getByRole('heading', { name: '扩展导航' })).toHaveCount(0)
})

test('PDF shortcut leases gate the keyboard but not the buttons, and the drawer reflects its open state', async ({ page }) => {
  const workbench = await openPdf(page), viewport = workbench.locator('.pdf-viewport')
  const toggle = workbench.getByRole('button', { name: '快捷键', exact: true })
  const panel = page.getByRole('dialog', { name: '快捷键面板', exact: true })
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const lease = officeAPI.getShortcut().disableShortcut()
    Object.assign(window, { releasePdfKeys: () => lease.dispose() })
  })
  await viewport.press('ControlOrMeta+Backslash')
  await expect(panel).toBeHidden()
  await toggle.click()
  await expect(panel).toBeVisible()
  await expect(toggle).toHaveAttribute('aria-pressed', 'true')
  await page.evaluate(() => (window as Window & { releasePdfKeys(): void }).releasePdfKeys())
  await viewport.press('ControlOrMeta+Backslash')
  await expect(panel).toBeHidden()
  await expect(toggle).toHaveAttribute('aria-pressed', 'false')
  await viewport.press('ControlOrMeta+Shift+p')
  await expect(page.getByRole('dialog', { name: '搜索功能', exact: true })).toBeVisible()
})

test('PDF status page input does not navigate on a clean blur or dispatch a pending edit twice', async ({ page }) => {
  const workbench = await openPdf(page)
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!
    pdf.insertPage(1)
    const state = { attempts: 0 }
    Object.assign(window, { pdfNumberState: state })
    studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.unitId === pdf.getId() && event.id === 'pdf.ui.go-to-page') {
        state.attempts++
        event.cancel = true
        document.querySelector<HTMLElement>('.pdf-viewport')!.focus()
      }
    })
  })
  const number = workbench.getByRole('spinbutton', { name: '跳转页码' })
  const attempts = () => page.evaluate(() => (window as Window & { pdfNumberState: { attempts: number } }).pdfNumberState.attempts)
  await number.focus()
  await workbench.locator('.pdf-viewport').focus()
  expect(await attempts()).toBe(0)
  await number.fill('2')
  await number.press('Enter')
  await expect(number).toHaveValue('1')
  expect(await attempts()).toBe(1)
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

test('PDF zoom buttons preserve odd percentages and the slider uses bounded keyboard steps', async ({ page }) => {
  const workbench = await openPdf(page)
  const status = workbench.locator('footer[aria-label="PDF 状态栏"]')
  const slider = status.getByRole('slider', { name: 'PDF 缩放' })
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    studio.executeCommandSync('pdf.ui.set-zoom', { unitId: officeAPI.getActivePdf()!.getId(), zoom: 114 })
  })
  await status.getByRole('button', { name: '放大', exact: true }).click()
  await expect(slider).toHaveAttribute('aria-valuenow', '124')
  await status.getByRole('button', { name: '缩小', exact: true }).click()
  for (const [key, percentage] of [['ArrowLeft', '104'], ['PageUp', '204'], ['ArrowUp', '214'],
    ['End', '400'], ['PageDown', '300'], ['Home', '10'], ['PageDown', '10']] as const) {
    await slider.press(key)
    await expect(slider).toHaveAttribute('aria-valuenow', percentage)
  }
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(0)
})

test('PDF percent entry commits once, restores rejected values and shares its command with presets', async ({ page }) => {
  const workbench = await openPdf(page)
  const input = workbench.getByRole('textbox', { name: 'PDF 缩放百分比', exact: true })
  await expect(workbench.locator('[data-pdf-current-page=true] .pdf-page-canvas')).toHaveAttribute('aria-busy', 'false')
  await input.click()
  await input.fill(' 124.8% ')
  await expect(input).toHaveValue(' 124.8% ')
  await input.press('Enter')
  await expect(input).toHaveValue('125%')
  await input.fill('125%px')
  await input.press('Tab')
  await expect(input).toHaveValue('125%')
  const preset = workbench.getByRole('button', { name: 'PDF 缩放百分比预设' })
  await preset.click()
  await page.getByRole('menuitem', { name: '200%', exact: true }).click()
  await expect(input).toHaveValue('200%')
  const calls = await evaluateWorkbench(page, ({ studio }) => {
    const seen: string[] = []
    studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id === 'pdf.ui.set-zoom') { seen.push(event.id); event.cancel = true }
    })
    Object.assign(window, { readZoomCalls: () => seen.length })
    return seen.length
  })
  expect(calls).toBe(0)
  await input.fill('150%')
  await input.press('Enter')
  await expect(input).toHaveValue('200%')
  expect(await page.evaluate(() => (window as Window & { readZoomCalls(): number }).readZoomCalls())).toBe(1)
})

test('PDF zoom aliases and footer respect shared locks and cancellable zoom events', async ({ page }) => {
  const workbench = await openPdf(page)
  const status = workbench.locator('footer[aria-label="PDF 状态栏"]')
  const percentage = status.getByRole('textbox', { name: 'PDF 缩放百分比', exact: true })
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const unitId = officeAPI.getActivePdf()!.getId()
    studio.executeCommandSync('pdf.ui.set-zoom', { unitId, zoom: 100 })
    const lock = studio.acquireCommandLock(['pdf.ui.set-zoom'], { id: 'pdf-zoom-test', message: '缩放已锁定' }, { unitId })
    Object.assign(window, { releasePdfZoomLock: () => lock.dispose() })
    studio.executeCommandSync('pdf.ui.zoom-in', { unitId })
    studio.executeCommandSync('pdf.ui.fit-width', { unitId })
  })
  await expect(percentage).toHaveValue('100%')
  await expect(percentage).toBeDisabled()
  await expect(status.getByRole('button', { name: 'PDF 缩放重置为 100%' })).toBeDisabled()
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
  await expect(percentage).toHaveValue('100%')
  await page.evaluate(() => (window as Window & { releasePdfZoomEvent: () => void }).releasePdfZoomEvent())
  await status.getByRole('button', { name: '放大', exact: true }).click()
  await expect(percentage).toHaveValue('110%')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(0)
})

test('PDF focused canvas sends Ctrl and Meta wheel zoom to the view command only', async ({ page }) => {
  const workbench = await openPdf(page)
  const viewport = workbench.locator('.pdf-viewport')
  const percentage = workbench.getByRole('textbox', { name: 'PDF 缩放百分比', exact: true })
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    studio.executeCommandSync('pdf.ui.set-zoom', { unitId: officeAPI.getActivePdf()!.getId(), zoom: 100 })
  })
  await viewport.focus()
  const wheel = (ctrlKey: boolean, metaKey: boolean, deltaY: number) => viewport.evaluate((el, init) =>
    !el.dispatchEvent(new WheelEvent('wheel', { ...init, bubbles: true, cancelable: true })), { ctrlKey, metaKey, deltaY })
  expect(await wheel(false, false, -80)).toBe(false)
  expect(await wheel(true, false, -80)).toBe(true)
  await expect(percentage).toHaveValue('190%')
  expect(await wheel(false, true, 80)).toBe(true)
  await expect(percentage).toHaveValue('100%')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(0)
})

test('PDF wheel zoom flushes the last sample on pointer-down and keeps the paper point under the pointer', async ({ page }) => {
  await page.setViewportSize({ width: 960, height: 740 })
  const workbench = await openPdf(page)
  const viewport = workbench.locator('.pdf-viewport')
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    studio.executeCommandSync('pdf.ui.set-zoom', { unitId: officeAPI.getActivePdf()!.getId(), zoom: 170 })
  })
  const percentage = workbench.getByRole('textbox', { name: 'PDF 缩放百分比', exact: true })
  await expect(percentage).toHaveValue('170%')
  await viewport.focus()
  const anchor = await viewport.evaluate(element => {
    element.scrollTop = (element.scrollHeight - element.clientHeight) / 3
    element.scrollLeft = (element.scrollWidth - element.clientWidth) / 3
    const host = element.getBoundingClientRect()
    const paper = element.querySelector('[data-pdf-current-page="true"] .pdf-page-canvas')!.getBoundingClientRect()
    const clientX = host.left + element.clientWidth * .45
    const clientY = host.top + element.clientHeight * .4
    const x = (clientX - paper.left) / paper.width
    const y = (clientY - paper.top) / paper.height
    const wheel = new WheelEvent('wheel', { clientX, clientY, ctrlKey: true, deltaY: -40, bubbles: true, cancelable: true })
    element.dispatchEvent(wheel)
    element.ownerDocument.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true }))
    return { x, y, clientX, clientY, blocked: wheel.defaultPrevented }
  })
  expect(anchor.blocked).toBe(true)
  await expect(percentage).toHaveValue('234%')
  await expect.poll(() => viewport.evaluate((element, point) => {
    const paper = element.querySelector('[data-pdf-current-page="true"] .pdf-page-canvas')!.getBoundingClientRect()
    return Math.max(Math.abs(paper.left + paper.width * point.x - point.clientX),
      Math.abs(paper.top + paper.height * point.y - point.clientY))
  }, anchor)).toBeLessThan(1.5)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(0)
})

test('PDF thumbnail initial selection and right-click navigation retain zoom and reject a vetoed target', async ({ page }) => {
  const workbench = await openPdf(page)
  const first = workbench.getByRole('button', { name: '第 1 页', exact: true })
  await expect(first).toHaveAttribute('aria-pressed', 'true')
  const ids = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!
    pdf.insertPage(1); pdf.insertPage(2)
    studio.executeCommandSync('pdf.ui.set-zoom', { unitId: pdf.getId(), zoom: 300 })
    return pdf.getPages().map(page => page.id)
  })
  const viewport = workbench.locator('.pdf-viewport')
  const third = workbench.getByRole('button', { name: '第 3 页', exact: true })
  await third.locator('.pdf-thumbnail-number').click({ button: 'right' })
  await expect(third).toHaveAttribute('aria-pressed', 'true')
  await expect(first).toHaveAttribute('aria-pressed', 'false')
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 3 页，共 3 页')
  await expect(workbench.getByRole('textbox', { name: 'PDF 缩放百分比', exact: true })).toHaveValue('300%')
  const rotate = page.getByRole('menuitem', { name: '向左旋转', exact: true })
  await expect(rotate).toBeVisible()
  // A native mutation makes this menu's captured revision stale.
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.insertPage(3))
  await expect(rotate).toBeHidden()
  await evaluateWorkbench(page, ({ studio }, targetId) => {
    const veto = studio.events.addEvent('BeforeCommandExecute', event => {
      const params = event.params as { pageId?: string } | undefined
      if (event.id === 'pdf.ui.go-to-page' && params?.pageId === targetId) event.cancel = true
    })
    Object.assign(window, { releasePdfThumbnailMenuVeto: () => veto.dispose() })
  }, ids[1])
  const second = workbench.getByRole('button', { name: '第 2 页', exact: true })
  await second.locator('.pdf-thumbnail-number').click({ button: 'right' })
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 3 页，共 4 页')
  await expect(second).toHaveAttribute('aria-pressed', 'false')
  await expect(rotate).toBeHidden()
  await page.evaluate(() => (window as Window & { releasePdfThumbnailMenuVeto(): void }).releasePdfThumbnailMenuVeto())
})

test('sidebar Ctrl selection deletes just the pressed pages with one undo', async ({ page }) => {
  const workbench = await openPdf(page)
  const ids = await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    for (let i = 1; i < 4; i++) pdf.insertPage(i)
    return pdf.getPages().map(p => p.id)
  })
  const rows = workbench.locator('.pdf-thumbnail')
  await rows.nth(0).locator('.pdf-thumbnail-number').click()
  await rows.nth(2).locator('.pdf-thumbnail-number').click({ modifiers: ['Control'] })
  await expect(rows.nth(0)).toHaveAttribute('aria-pressed', 'true')
  await expect(rows.nth(1)).toHaveAttribute('aria-pressed', 'false')
  await expect(rows.nth(2)).toHaveAttribute('aria-current', 'page')
  await rows.nth(2).press('Delete')
  const order = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPages().map(p => p.id))
  await expect.poll(order).toEqual([ids[1], ids[3]])
  await workbench.locator('.pdf-viewport').press('ControlOrMeta+z')
  await expect.poll(order).toEqual(ids)
})

test('PDF thumbnail drop uses the released row instead of the previous hover row', async ({ page }) => {
  const workbench = await openPdf(page)
  const ids = await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    pdf.insertPage(1); pdf.insertPage(2)
    return pdf.getPages().map(item => item.id)
  })
  const rows = workbench.locator('.pdf-thumbnail-item')
  await expect(rows).toHaveCount(3)
  await rows.evaluateAll(items => {
    const transfer = new DataTransfer()
    const send = (index: number, type: string) => {
      const item = items[index]!, rect = item.getBoundingClientRect()
      item.dispatchEvent(new DragEvent(type, { bubbles: true, cancelable: true, dataTransfer: transfer, clientX: rect.left + rect.width / 2, clientY: rect.bottom - 1 }))
    }
    send(0, 'dragstart'); send(1, 'dragover'); send(2, 'drop')
  })
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPages().map(item => item.id)))
    .toEqual([ids[1], ids[2], ids[0]])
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

test('PDF continuous editor changes the active thumbnail by visible area without oscillating at a page boundary', async ({ page }) => {
  const workbench = await openPdf(page)
  const viewport = workbench.locator('.pdf-viewport')
  const revision = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!
    for (let i = 1; i < 8; i++) pdf.insertPage(i)
    studio.executeCommandSync('pdf.ui.set-zoom', { unitId: pdf.getId(), zoom: 200 })
    return pdf.getRevision()
  })
  const active = workbench.locator('[data-pdf-page-thumbnail-active="true"]')
  const gap = await viewport.evaluate(element => {
    const rows = element.querySelectorAll<HTMLElement>('.pdf-page-layout')
    const end = rows[0]!.offsetTop + rows[0]!.getBoundingClientRect().height
    const start = rows[1]!.offsetTop
    return { distance: start - end, middle: (start + end - element.clientHeight) / 2 }
  })
  expect(gap.distance).toBeCloseTo(24, 0)
  const slide = async (fraction: number) => viewport.evaluate(async (element, { middle, fraction }) => {
    element.scrollTop = middle + element.clientHeight * fraction
    await new Promise<void>(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve())))
  }, { middle: gap.middle, fraction })
  await slide(.01)
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 1 页，共 8 页')
  await slide(.08)
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 2 页，共 8 页')
  await slide(-.01)
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 2 页，共 8 页')
  await viewport.evaluate(element => { element.scrollTop = element.scrollHeight })
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 8 页，共 8 页')
  await expect(active).toBeInViewport()
  await expect(active).toHaveAccessibleName('第 8 页')
  await workbench.getByRole('slider', { name: 'PDF 缩放' }).press('ArrowLeft')
  await expect(active).toHaveAccessibleName('第 8 页')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(revision)
})

test('PDF single-page toolbar zoom scales offsets from the page origin without content history', async ({ page }) => {
  const workbench = await openPdf(page)
  const viewport = workbench.locator('.pdf-viewport')
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const unitId = officeAPI.getActivePdf()!.getId()
    studio.executeCommandSync('pdf.ui.set-page-layout', { unitId, layout: 'single' })
    studio.executeCommandSync('pdf.ui.set-zoom', { unitId, zoom: 150 })
  })
  const reading = () => viewport.evaluate(element => {
    const paper = element.querySelector<HTMLElement>('.pdf-page-canvas')!.getBoundingClientRect()
    return { x: element.scrollLeft / paper.width, y: element.scrollTop / paper.height }
  })
  await viewport.evaluate(element => { element.scrollTop = 200; element.scrollLeft = 100 })
  const before = await reading()
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    studio.executeCommandSync('pdf.ui.set-zoom', { unitId: officeAPI.getActivePdf()!.getId(), zoom: 250 })
  })
  await expect.poll(async () => { const after = await reading(); return Math.max(Math.abs(after.x - before.x), Math.abs(after.y - before.y)) }).toBeLessThan(.005)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(0)
})

test('resizing the active thumbnail viewport changes the live zoom, not the document revision', async ({ page }) => {
  const workbench = await openPdf(page)
  await evaluateWorkbench(page, ({ studio, officeAPI }) => studio.executeCommandSync('pdf.ui.set-zoom', { unitId: officeAPI.getActivePdf()!.getId(), zoom: 250 }))
  const rail = workbench.getByRole('complementary', { name: '页面缩略图' })
  const marker = rail.locator('[data-pdf-thumbnail-viewport-selection]')
  const grip = rail.locator('[data-pdf-thumbnail-viewport-resize-handle]')
  const before = (await marker.boundingBox())!, dot = (await grip.boundingBox())!
  const zoom = workbench.getByRole('textbox', { name: 'PDF 缩放百分比', exact: true })
  await page.mouse.move(dot.x + dot.width / 2, dot.y + dot.height / 2)
  await page.mouse.down()
  await page.mouse.move(dot.x + dot.width / 2 - before.width / 2, dot.y + dot.height / 2, { steps: 6 })
  await expect(zoom).toHaveValue('400%')
  await page.mouse.up()
  await expect(zoom).toHaveValue('400%')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(0)
})

test('dragging inside the thumbnail viewport preserves the grab offset without page padding drift', async ({ page }) => {
  const workbench = await openPdf(page)
  await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    studio.executeCommandSync('pdf.ui.set-zoom', { unitId: officeAPI.getActivePdf()!.getId(), zoom: 300 })
  })
  const viewport = workbench.locator('.pdf-viewport')
  await viewport.evaluate(el => { el.scrollLeft = 300; el.scrollTop = 400 })
  const thumb = workbench.locator('.pdf-region-control').first()
  const raster = thumb.locator('[data-pdf-viewport-region]')
  const region = async () => JSON.parse((await raster.getAttribute('data-pdf-viewport-region'))!)
  await expect.poll(async () => (await region()).y).toBeGreaterThan(.05)
  const r = await region(), box = (await thumb.boundingBox())!
  const x = box.x + (r.x + r.width / 2) * box.width, y = box.y + (r.y + r.height / 2) * box.height
  await page.mouse.move(x, y); await page.mouse.down()
  await page.mouse.move(x + box.width * .04, y + box.height * .06, { steps: 6 }); await page.mouse.up()
  await expect.poll(async () => Math.abs((await region()).y - r.y - .06)).toBeLessThan(.005)
  await expect.poll(async () => Math.abs((await region()).x - r.x - .04)).toBeLessThan(.005)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(0)
})

for (const rotation of [90, 180, 270] as const) test(`thumbnail pan uses the final release in the ${rotation} degree display frame`, async ({ page }) => {
  const workbench = await openPdf(page)
  const before = await evaluateWorkbench(page, ({ studio, officeAPI }, rotation) => {
    const pdf = officeAPI.getActivePdf()!, first = pdf.getPages()[0]!
    pdf.getPageById(first.id)!.rotate(rotation === 270 ? -90 : rotation)
    studio.executeCommandSync('pdf.ui.set-zoom', { unitId: pdf.getId(), zoom: 300 })
    return pdf.getRevision()
  }, rotation)
  const viewport = workbench.locator('.pdf-viewport')
  await viewport.evaluate(element => { element.scrollLeft = 300; element.scrollTop = 400 })
  const thumb = workbench.locator('.pdf-region-control').first(), marker = thumb.locator('[data-pdf-thumbnail-viewport-selection]')
  const raster = thumb.locator('[data-pdf-viewport-region]')
  const region = async () => JSON.parse((await raster.getAttribute('data-pdf-viewport-region'))!)
  await expect.poll(async () => (await region()).y).toBeGreaterThan(.05)
  const r = await region(), box = (await thumb.boundingBox())!
  const x = box.x + (r.x + r.width / 2) * box.width, y = box.y + (r.y + r.height / 2) * box.height
  await marker.evaluate(element => element.addEventListener('pointerdown', event => {
    Object.assign(window, { pdfThumbnailPointerId: (event as PointerEvent).pointerId })
  }, { once: true }))
  await page.mouse.move(x, y); await page.mouse.down()
  await marker.evaluate((element, point) => {
    const pointerId = (window as Window & { pdfThumbnailPointerId: number }).pdfThumbnailPointerId
    const send = (type: string, dx: number, dy: number) => element.dispatchEvent(new PointerEvent(type, {
      pointerId, bubbles: true, cancelable: true, clientX: point.x + dx * point.width, clientY: point.y + dy * point.height,
    }))
    send('pointermove', .01, .02); send('pointermove', .02, .03); send('pointerup', .04, .06)
  }, { x, y, width: box.width, height: box.height })
  await page.mouse.up()
  await expect.poll(async () => Math.abs((await region()).x - r.x - .04)).toBeLessThan(.005)
  await expect.poll(async () => Math.abs((await region()).y - r.y - .06)).toBeLessThan(.005)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(before)
})

for (const reason of ['blur', 'escape', 'lock'] as const) test(`thumbnail resize cancels its pending frame on ${reason}`, async ({ page }) => {
  const workbench = await openPdf(page)
  await evaluateWorkbench(page, ({ studio, officeAPI }) => studio.executeCommandSync('pdf.ui.set-zoom', { unitId: officeAPI.getActivePdf()!.getId(), zoom: 250 }))
  const grip = workbench.locator('[data-pdf-thumbnail-viewport-resize-handle]'), dot = (await grip.boundingBox())!
  await grip.evaluate(element => element.addEventListener('pointerdown', event => {
    Object.assign(window, { pdfThumbnailPointerId: (event as PointerEvent).pointerId })
  }, { once: true }))
  await page.mouse.move(dot.x + dot.width / 2, dot.y + dot.height / 2); await page.mouse.down()
  if (reason === 'lock') await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    const handle = document.querySelector('[data-pdf-thumbnail-viewport-resize-handle]')!
    const pointerId = (window as Window & { pdfThumbnailPointerId: number }).pdfThumbnailPointerId
    const rect = handle.getBoundingClientRect()
    handle.dispatchEvent(new PointerEvent('pointermove', { pointerId, bubbles: true, cancelable: true, clientX: rect.left - 20, clientY: rect.top - 20 }))
    // Lock in the same task, before the queued frame runs and the handle unmounts.
    const lock = studio.acquireCommandLock(['pdf.ui.set-zoom'], { id: 'thumbnail-resize', message: '缩放已锁定' }, { unitId: officeAPI.getActivePdf()!.getId() })
    Object.assign(window, { releaseThumbnailResizeLock: () => lock.dispose() })
  })
  else await grip.evaluate((element, reason) => {
    const pointerId = (window as Window & { pdfThumbnailPointerId: number }).pdfThumbnailPointerId, rect = element.getBoundingClientRect()
    element.dispatchEvent(new PointerEvent('pointermove', { pointerId, bubbles: true, cancelable: true, clientX: rect.left - 20, clientY: rect.top - 20 }))
    if (reason === 'blur') window.dispatchEvent(new Event('blur'))
    if (reason === 'escape') document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
  }, reason)
  await page.mouse.up()
  if (reason === 'lock') await page.evaluate(() => (window as Window & { releaseThumbnailResizeLock: () => void }).releaseThumbnailResizeLock())
  await expect(workbench.getByRole('textbox', { name: 'PDF 缩放百分比', exact: true })).toHaveValue('250%')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(0)
})

test('PDF thumbnail arrow and end navigation use cancellable page commands and retain keyboard focus', async ({ page }) => {
  const workbench = await openPdf(page)
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!
    for (let index = 1; index < 24; index++) pdf.insertPage(index)
    const cancel = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.unitId === pdf.getId() && event.id === 'pdf.ui.go-to-page') event.cancel = true
    })
    Object.assign(window, { pdfReleaseThumbnailNavigation: () => cancel.dispose() })
  })
  const thumbnails = workbench.getByRole('complementary', { name: '页面缩略图' }), viewport = workbench.locator('.pdf-viewport')
  const first = thumbnails.getByRole('button', { name: '第 1 页', exact: true })
  await first.focus()
  await first.press('ArrowDown')
  await expect(first).toBeFocused()
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 1 页，共 24 页')
  // Scroll only the sidebar away from the current page. Home still needs
  // command approval before remounting the already-current first thumbnail.
  const scroller = thumbnails.locator('.pdf-thumbnails-scroll')
  await scroller.evaluate(el => { el.scrollTop = el.scrollHeight })
  const remote = thumbnails.getByRole('button', { name: '第 24 页', exact: true })
  await expect(first).toHaveCount(0)
  await remote.focus()
  await remote.press('Home')
  await expect(remote).toBeFocused()
  await expect(first).toHaveCount(0)
  await page.evaluate(() => (window as Window & { pdfReleaseThumbnailNavigation: () => void }).pdfReleaseThumbnailNavigation())
  await remote.press('Home')
  await expect(first).toBeFocused()
  await expect(first).toBeInViewport()
  await first.press('ArrowDown')
  const second = thumbnails.getByRole('button', { name: '第 2 页', exact: true })
  await expect(second).toBeFocused()
  await second.press('End')
  const last = thumbnails.getByRole('button', { name: '第 24 页', exact: true })
  await expect(last).toBeFocused()
  await expect(last).toBeInViewport()
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 24 页，共 24 页')
  await last.press('Home')
  await expect(first).toBeFocused()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(23)
})

test('PDF thumbnail edge scrolling retains the native source and applies one distant reorder with undo', async ({ page }) => {
  const workbench = await openPdf(page)
  const before = await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    for (let index = 1; index < 24; index++) pdf.insertPage(index)
    return { ids: pdf.getPages().map(page => page.id), revision: pdf.getRevision() }
  })
  const scroller = workbench.locator('.pdf-thumbnails-scroll'), viewport = workbench.locator('.pdf-viewport')
  const source = scroller.locator('[aria-posinset="1"]')
  await source.evaluate(element => {
    const transfer = new DataTransfer()
    const rect = element.getBoundingClientRect()
    Object.assign(window, { pdfPageDragTransfer: transfer, pdfPageDragSource: element })
    element.dispatchEvent(new DragEvent('dragstart', { bubbles: true, cancelable: true, dataTransfer: transfer, clientX: rect.left + rect.width / 2, clientY: rect.top + rect.height / 2 }))
  })
  await scroller.evaluate(element => {
    const rect = element.getBoundingClientRect(), transfer = (window as Window & { pdfPageDragTransfer: DataTransfer }).pdfPageDragTransfer
    element.dispatchEvent(new DragEvent('dragover', { bubbles: true, cancelable: true, dataTransfer: transfer, clientX: rect.left + element.clientWidth / 2, clientY: rect.top + element.clientHeight - 1 }))
  })
  await expect.poll(() => scroller.evaluate(element => element.scrollTop)).toBeGreaterThan(2100)
  expect(await page.evaluate(() => (window as Window & { pdfPageDragSource: HTMLElement }).pdfPageDragSource.isConnected)).toBe(true)
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 1 页，共 24 页')
  const targetIndex = await scroller.evaluate(element => {
    const rect = element.getBoundingClientRect(), transfer = (window as Window & { pdfPageDragTransfer: DataTransfer }).pdfPageDragTransfer
    const offset = element.clientHeight - 1, position = element.scrollTop + offset, index = Math.min(23, Math.floor(position / 210))
    const after = position >= (index + .5) * 210
    element.dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: transfer, clientX: rect.left + element.clientWidth / 2, clientY: rect.top + offset }))
    return index + Number(after) - 1
  })
  const order = [...before.ids], [moved] = order.splice(0, 1)
  order.splice(targetIndex, 0, moved!)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return { ids: pdf.getPages().map(page => page.id), revision: pdf.getRevision() }
  })).toEqual({ ids: order, revision: before.revision + 1 })
  await viewport.press('ControlOrMeta+z')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPages().map(page => page.id))).toEqual(before.ids)
})

test('vetoing page navigation keeps the reading page after inserting, without vetoing the edit', async ({ page }) => {
  const workbench = await openPdf(page)
  const result = await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, unitId = pdf.getId(), revision = pdf.getRevision()
    let attempts = 0
    const guard = officeAPI.addEvent(officeAPI.Event.BeforeCommandExecute, event => {
      if (event.id === 'pdf.ui.go-to-page' && event.unitId === unitId) { attempts++; event.cancel = true }
    })
    try {
      const changed = studio.executeCommandSync('pdf.ui.insert-after', { unitId })
      return [changed, attempts, pdf.getRevision() - revision]
    } finally { guard.dispose() }
  })
  expect(result).toEqual([true, 1, 1])
  const viewport = workbench.locator('.pdf-viewport')
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 1 页，共 2 页')
  await workbench.getByRole('button', { name: '组织页面', exact: true }).click()
  const organizer = page.getByRole('dialog', { name: '组织页面' })
  await organizer.getByRole('button', { name: '插入空白页', exact: true }).click()
  await expect(organizer).toBeVisible()
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 2 页，共 3 页')
})

test('a lock on one insert child does not block its sibling menu entries', async ({ page }) => {
  const workbench = await openPdf(page)
  await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    studio.acquireCommandLock(['pdf.ui.insert-after', 'pdf.ui.insert-rectangle'], { id: 'partial', message: '部分插入操作被锁定' },
      { unitId: officeAPI.getActivePdf()!.getId() })
  })
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '页面', exact: true }).click()
  await expect(page.getByRole('menuitem', { name: '在后面插入空白页' })).toBeDisabled()
  await page.getByRole('menuitem', { name: '在前面插入空白页' }).click()
  await expect.poll(() => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageCount())).toBe(2)
  await workbench.getByRole('button', { name: '形状', exact: true }).click()
  await expect(page.getByRole('menuitem', { name: '矩形', exact: true })).toBeDisabled()
  await expect(page.getByRole('menuitem', { name: '椭圆', exact: true })).toBeEnabled()
})

test('organizer retains a virtualized drag source and accepts only its original transfer', async ({ page }) => {
  const workbench = await openPdf(page)
  const before = await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    for (let i = 1; i < 60; i++) pdf.insertPage(i)
    return { ids: pdf.getPages().map(page => page.id), revision: pdf.getRevision() }
  })
  await workbench.getByRole('button', { name: '组织页面', exact: true }).click()
  const grid = page.getByRole('region', { name: '页面网格' })
  const source = grid.locator('li[aria-posinset="1"]'), last = grid.locator('li[aria-posinset="60"]')
  const start = () => source.evaluate(el => {
    const dataTransfer = new DataTransfer()
    Object.assign(window, { organizerTransfer: dataTransfer, organizerSource: el })
    el.dispatchEvent(new DragEvent('dragstart', { bubbles: true, cancelable: true, dataTransfer }))
  })
  const drop = (original: boolean) => last.evaluate((el, original) => {
    const rect = el.getBoundingClientRect()
    const dataTransfer = original ? (window as Window & { organizerTransfer: DataTransfer }).organizerTransfer : new DataTransfer()
    el.dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer, clientX: rect.right - 6, clientY: rect.top + rect.height / 2 }))
  }, original)
  await start()
  await grid.evaluate(el => { el.scrollTop = el.scrollHeight })
  await expect(last).toBeInViewport()
  expect(await source.evaluate(el => el === (window as Window & { organizerSource: Element }).organizerSource)).toBe(true)
  await drop(false)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(before.revision)
  await grid.evaluate(el => { el.scrollTop = 0 })
  await start()
  await grid.evaluate(el => { el.scrollTop = el.scrollHeight })
  await expect(last).toBeInViewport()
  await drop(true)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPages().map(p => p.id))).toEqual([...before.ids.slice(1), before.ids[0]])
})

test('organizer keyboard browsing preserves the selection until toggled or extended', async ({ page }) => {
  const workbench = await openPdf(page)
  const revision = await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    for (let i = 1; i < 35; i++) pdf.insertPage(i)
    return pdf.getRevision()
  })
  await workbench.getByRole('button', { name: '组织页面', exact: true }).click()
  const organizer = page.getByRole('dialog', { name: '组织页面' })
  const tile = (n: number) => organizer.getByRole('button', { name: '第 ' + n + ' 页', exact: true })
  await tile(1).click()
  await tile(1).press('ControlOrMeta+End')
  await expect(tile(35)).toBeFocused()
  await expect(tile(35)).toHaveAttribute('aria-pressed', 'false')
  await tile(35).press('ControlOrMeta+Space')
  await expect(organizer.getByText('已选 2 页')).toBeVisible()
  await tile(35).press('Shift+Home')
  await expect(tile(1)).toBeFocused()
  await expect(organizer.getByText('已选 35 页')).toBeVisible()
  // At the first tile another backward step cannot toggle the same tile off.
  await tile(1).press('ControlOrMeta+ArrowLeft')
  await expect(tile(1)).toHaveAttribute('aria-pressed', 'true')
  await expect(organizer.getByRole('button', { name: '删除所选页' })).toBeDisabled()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(revision)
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

test('vetoing a continuous-scroll page change restores the last reading position, not the page top', async ({ page }) => {
  const workbench = await openPdf(page)
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!
    pdf.insertPage(1)
    studio.executeCommandSync('pdf.ui.set-zoom', { unitId: pdf.getId(), zoom: 150 })
  })
  const viewport = workbench.locator('.pdf-viewport')
  await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 2 页')
  await viewport.evaluate(async element => {
    element.scrollTop = 165
    await new Promise<void>(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve())))
  })
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const listener = officeAPI.addEvent(officeAPI.Event.BeforeCommandExecute, event => {
      if (event.id === 'pdf.ui.go-to-page') event.cancel = true
    })
    Object.assign(window, { releaseScrollVeto: () => listener.dispose() })
  })
  await viewport.evaluate(element => { element.scrollTop = element.scrollHeight })
  await expect.poll(() => viewport.evaluate(element => element.scrollTop)).toBe(165)
  await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 2 页')
  await page.evaluate(() => (window as Window & { releaseScrollVeto: () => void }).releaseScrollVeto())
  await viewport.evaluate(element => { element.scrollTop = element.scrollHeight })
  await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 2 页')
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
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const veto = officeAPI.addEvent(officeAPI.Event.BeforeCommandExecute, event => {
      if (event.id === 'pdf.ui.go-to-page') event.cancel = true
    })
    Object.assign(window, { releaseNeighborVeto: () => veto.dispose() })
  })
  await page.mouse.move(bounds.x + bounds.width * .2, bounds.y + bounds.height * .2)
  await page.mouse.down()
  await page.mouse.move(bounds.x + bounds.width * .6, bounds.y + bounds.height * .35, { steps: 6 })
  await page.mouse.up()
  await expect(workbench.locator('[data-pdf-current-page=true]')).toHaveAttribute('data-pdf-page-id', ids[0]!)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return pdf.getPages().map(page => pdf.getAnnotations(page.id).length)
  })).toEqual([0, 0])
  await page.evaluate(() => (window as Window & { releaseNeighborVeto: () => void }).releaseNeighborVeto())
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

test('annotation commands reject a different target page without cancelling the active pen', async ({ page }) => {
  const workbench = await openPdf(page)
  const result = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!
    pdf.insertPage(1)
    const [current, other] = pdf.getPages()
    const revision = pdf.getRevision()
    const started = studio.executeCommandSync('pdf.ui.annotation-ink', { unitId: pdf.getId(), pageId: current!.id })
    const refused = ['highlight', 'underline', 'strikeout', 'squiggly', 'ink', 'text', 'stamp'].map(kind =>
      studio.executeCommandSync('pdf.ui.annotation-' + kind, { unitId: pdf.getId(), pageId: other!.id }))
    return { started, refused, unchanged: revision === pdf.getRevision() }
  })
  expect(result).toEqual({ started: true, refused: Array(7).fill(false), unchanged: true })
  await expect(workbench.locator('[data-pdf-current-page=true] .pdf-page-canvas')).toHaveAttribute('data-pdf-annotation-tool', 'ink')
})

test('page insertion commands reject a different target page without editing the active page', async ({ page }) => {
  await openPdf(page)
  const result = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!
    pdf.insertPage(1)
    const pages = pdf.getPages(), revision = pdf.getRevision()
    const params = { unitId: pdf.getId(), pageId: pages[1]!.id }
    const refused = ['pdf.ui.insert-divider', 'pdf.ui.insert-table', 'pdf.ui.insert-text-box', 'pdf.ui.insert-image', 'pdf.ui.insert-link',
      'pdf.ui.insert-form-text', 'pdf.ui.insert-checkbox', 'pdf.ui.insert-radio', 'pdf.ui.insert-dropdown', 'pdf.ui.insert-list']
      .map(command => studio.executeCommandSync(command, params))
    const beforeInsert = pdf.getRevision()
    const accepted = studio.executeCommandSync('pdf.ui.insert-divider', { ...params, pageId: pages[0]!.id })
    return { refused, unchanged: beforeInsert === revision, accepted, edits: pdf.getRevision() - beforeInsert }
  })
  expect(result).toEqual({ refused: Array(10).fill(false), unchanged: true, accepted: true, edits: 1 })
})

test('switching from an inline draft to another PDF tool commits once and respects IME', async ({ page }) => {
  const workbench = await openPdf(page)
  const id = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    const id = target.addContentObject({ kind: 'text', text: 'Before', bounds: [.2, .2, .6, .32] })!
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() }) // reselecting must preserve object hit testing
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
  await expect(workbench.getByRole('tab', { name: '文字', exact: true })).toHaveAttribute('aria-selected', 'true')
  await workbench.getByRole('tab', { name: '开始', exact: true }).click()
  await expect(input).toBeVisible()
  await expect(workbench.getByRole('button', { name: '格式刷', exact: true })).toBeDisabled()
  await expect(workbench.getByRole('button', { name: '清除格式', exact: true })).toBeDisabled()
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const unitId = officeAPI.getActivePdf()!.getId()
    return [
      studio.executeCommandSync('pdf.ui.set-page-layout', { unitId, layout: 'continuous' }),
      studio.executeCommandSync('pdf.ui.set-page-layout', { unitId, layout: 'single' }),
      studio.executeCommandSync('pdf.ui.document-information', { unitId }),
      studio.executeCommandSync('pdf.ui.object-forward', { unitId }),
      studio.executeCommandSync('pdf.ui.remove-object', { unitId }),
      studio.executeCommandSync('pdf.ui.hand', { unitId }),
    ]
  })).toEqual([true, false, false, false, false, false])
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
  const paper = workbench.locator('[data-pdf-current-page=true] .pdf-page-canvas')
  await expect(paper.locator('canvas[data-render-backend]').first()).toBeVisible()
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const ids = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    const ids = [0, 1, 2].map(index => target.addContentObject({ kind: 'text', text: String(index),
      bounds: [.2, .15 + index * .2, .5, .25 + index * .2], bold: index === 0, fontSize: index === 0 ? 22 : 12 })!)
    pdf.insertPage(1)
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    return ids
  })
  await expect(paper).toHaveAttribute('data-pdf-object-tool', 'select-object')
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  let size = (await paper.boundingBox())!
  await paper.click({ position: { x: size.width * .3, y: size.height * .2 } })
  await expect(paper).toHaveAttribute('data-pdf-selected-object', ids[0]!)
  const painter = workbench.getByRole('button', { name: '格式刷', exact: true })
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) => studio.executeCommandSync('pdf.ui.object-properties', { unitId: officeAPI.getActivePdf()!.getId(), value: 'open' }))).toBe(true)
  const fontSize = workbench.getByRole('spinbutton', { name: '对象字号' })
  await fontSize.fill('29')
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, params = { unitId: pdf.getId(), pageId: pdf.getPageByIndex(1)!.id }
    return ['pdf.ui.format-painter', 'pdf.ui.format-painter-continuous', 'pdf.ui.clear-formatting'].map(id => studio.executeCommandSync(id, params))
  })).toEqual([false, false, false])
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getContentObjects()[0]!.fontSize)).toBe(22)
  await workbench.getByRole('tab', { name: '开始', exact: true }).click()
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
  await expect.poll(formats).toEqual(Array.from({ length: 3 }, () => ({ bold: true, fontSize: 29 })))
  const viewport = workbench.locator('.pdf-viewport')
  // Cancel is a view command: keyboard and Facade must both honor a plugin veto.
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const guard = officeAPI.addEvent(officeAPI.Event.BeforeCommandExecute, event => {
      if (event.id === 'pdf.ui.cancel-format-painter') event.cancel = true
    })
    Object.assign(window, { releasePdfCancelVeto: () => guard.dispose() })
  })
  await viewport.press('Escape')
  await expect(painter).toHaveAttribute('aria-pressed', 'true')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.cancelFormatPainter())).toBe(false)
  await page.evaluate(() => (window as Window & { releasePdfCancelVeto(): void }).releasePdfCancelVeto())
  await viewport.press('Escape')
  await expect(painter).toHaveAttribute('aria-pressed', 'false')
  await viewport.press('ControlOrMeta+z')
  await expect.poll(formats).toEqual([{ bold: true, fontSize: 29 }, { bold: true, fontSize: 29 }, { bold: false, fontSize: 12 }])
})


test('Mobile PDF pinch previews the strip, commits via the view command and drops interrupted contacts', async ({ page }) => {
  await page.goto('/?pdfNavigation=mobile')
  await page.getByRole('navigation', { name: '工作台', exact: true }).getByRole('tab', { name: 'PDF' }).click()
  const view = page.locator('.pdf-viewport.is-mobile-editor')
  const canvas = view.locator('[data-pdf-current-page="true"] .pdf-page-canvas')
  await expect(canvas).toBeVisible()
  const revision = await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    studio.executeCommandSync('pdf.ui.set-zoom', { unitId: pdf.getId(), zoom: 150 })
    return pdf.getRevision()
  })
  const input = page.getByRole('textbox', { name: 'PDF 缩放百分比', exact: true })
  await expect(input).toHaveValue('150%')
  async function gesture(interrupt: boolean) {
    return canvas.evaluate(async (paper, cancel) => {
      const host = paper.closest('.pdf-viewport')!, layer = paper.closest<HTMLElement>('.pdf-page-strip')!
      const { left, top } = host.getBoundingClientRect()
      function send(type: string, id: number, x: number) {
        paper.dispatchEvent(new PointerEvent(type, { pointerId: id, pointerType: 'touch', isPrimary: id === 51,
          button: 0, bubbles: true, cancelable: true, clientX: left + x, clientY: top + 150 }))
      }
      send('pointerdown', 51, 100)
      send('pointerdown', 52, 200)
      send('pointermove', 52, 300)
      await new Promise(requestAnimationFrame)
      const preview = layer.style.transform
      if (cancel) window.dispatchEvent(new Event('blur'))
      send('pointerup', 52, 300)
      send('pointerup', 51, 100)
      return { preview, after: layer.style.transform }
    }, interrupt)
  }
  expect(await gesture(true)).toEqual({ preview: expect.stringContaining('scale(2)'), after: '' })
  await expect(input).toHaveValue('150%')
  expect(await gesture(false)).toEqual({ preview: expect.stringContaining('scale(2)'), after: '' })
  await expect(input).toHaveValue('300%')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(revision)
})


test('PDF ribbon sequence reports a cancelled step without replaying the accepted rotation', async ({ page }) => {
  const workbench = await openPdf(page)
  const initial = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, first = pdf.getPages()[0]!
    let count = 0
    Object.assign(window, { pdfSequenceAttempts: () => count })
    studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.unitId === pdf.getId() && event.id === 'pdf.command.change-pages' && ++count === 2) event.cancel = true
    })
    const turn = { id: 'pdf.command.change-pages', params: { change: { type: 'rotate', pageId: first.id, degrees: 90 } } }
    officeAPI.createMenu({ id: 'pdf-sequence-turn', title: '连续旋转', action: 'pdf.command.run-sequence',
      params: { steps: [turn, turn, turn] } }).appendTo('ribbon.start.pdf-test')
    return first.rotation
  })
  if (!await workbench.getByRole('button', { name: '连续旋转', exact: true }).isVisible()) {
    await workbench.getByRole('button', { name: '更多功能', exact: true }).click()
  }
  await page.getByRole('button', { name: '连续旋转', exact: true }).click()
  await expect.poll(() => page.evaluate(() => (window as Window & { pdfSequenceAttempts(): number }).pdfSequenceAttempts())).toBe(2)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPages()[0]!.rotation)).toBe((initial + 90) % 360)
  await expect(workbench.getByText('PDF 命令序列在第 2 步停止')).toBeVisible()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, rotation = pdf.getPages()[0]!.rotation
    const undone = pdf.undo()
    return { rotation, undone, after: pdf.getPages()[0]!.rotation, canUndoAgain: pdf.canUndo() }
  })).toEqual({ rotation: (initial + 90) % 360, undone: true, after: initial, canUndoAgain: false })
})


test('PDF workbench recording follows accepted edits and replays through ordinary undo history', async ({ page }) => {
  const workbench = await openPdf(page)
  const result = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, unitId = pdf.getId()
    const run = (id: string) => studio.executeCommandSync<{ unitId: string }, boolean>(`pdf.ui.${id}-recording`, { unitId })
    const started = run('start'), first = pdf.getPageByIndex(0)!.rotate(90), stopped = run('stop')
    const replayed = run('replay'), after = pdf.getPages()[0]!.rotation
    return { started, first, stopped, replayed, after, undo: pdf.undo(), restored: pdf.getPages()[0]!.rotation }
  })
  expect(result).toEqual({ started: true, first: true, stopped: true, replayed: true, after: 180, undo: true, restored: 90 })
  await expect(workbench.getByRole('button', { name: '撤销', exact: true })).toBeEnabled()
})


test('recording angle edits follow the selected step and reset independently of PDF history', async ({ page }) => {
  await openPdf(page, true)
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, unitId = pdf.getId()
    const run = (id: string) => studio.executeCommandSync<{ unitId: string }, boolean>(`pdf.ui.${id}-recording`, { unitId })
    return run('start') && pdf.getPageByIndex(0)!.rotate(90) && run('stop') && run('edit')
  })).toBe(true)
  const dialog = page.getByRole('dialog', { name: '编辑录制步骤' })
  await dialog.getByText('顺时针 90°', { exact: true }).click()
  await page.getByText('逆时针 90°', { exact: true }).last().click()
  await dialog.getByRole('button', { name: '还原顺序和步骤' }).click()
  await dialog.getByText('顺时针 90°', { exact: true }).click()
  await page.getByText('旋转 180°', { exact: true }).last().click()
  await dialog.getByRole('button', { name: '保存步骤' }).click()
  await expect(dialog).toBeHidden()
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, unitId = pdf.getId()
    const before = pdf.getPages()[0]!.rotation
    const replay = studio.executeCommandSync('pdf.ui.replay-recording', { unitId })
    const after = pdf.getPages()[0]!.rotation
    return [before, replay, after, pdf.undo(), pdf.getPages()[0]!.rotation]
  })).toEqual([90, true, 270, true, 90])
})

test('editing a recording trims the take without adding document history', async ({ page }) => {
  await openPdf(page, true)
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, unitId = pdf.getId()
    const run = (id: string) => studio.executeCommandSync<{ unitId: string }, boolean>(`pdf.ui.${id}-recording`, { unitId })
    return run('start') && pdf.getPageByIndex(0)!.rotate(90) && pdf.getPageByIndex(0)!.rotate(180) && run('stop') && run('edit')
  })).toBe(true)
  const dialog = page.getByRole('dialog', { name: '编辑录制步骤' })
  await dialog.getByRole('button', { name: /下\s*移/ }).click()
  await dialog.getByRole('button', { name: '删除步骤' }).click()
  await expect(dialog).toContainText('保留 1 / 2 步')
  await dialog.getByRole('button', { name: '保存步骤' }).click()
  await expect(dialog).toBeHidden()
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, unitId = pdf.getId()
    const before = pdf.getPages()[0]!.rotation
    const replay = studio.executeCommandSync('pdf.ui.replay-recording', { unitId })
    const after = pdf.getPages()[0]!.rotation
    pdf.undo(); pdf.undo()
    return [before, replay, after, pdf.getPages()[0]!.rotation]
  })).toEqual([270, true, 90, 90])
})

test('recorded local image, crop and stamp replay after undo without refetching or serializing the file', async ({ page }) => {
  await openPdf(page)
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, pageId = pdf.getPages()[0]!.id
    const canvas = document.createElement('canvas')
    canvas.width = canvas.height = 32
    canvas.getContext('2d')!.fillRect(0, 0, 32, 32)
    const file = await new Promise<Blob>(resolve => canvas.toBlob(blob => resolve(blob!), 'image/png'))
    pdf.startRecording()
    const id = await pdf.addImage(pageId, file, [.2, .2, .7, .7])
    const image = pdf.getContentObjects(pageId).find(item => item.id === id)!.image!
    pdf.cropImage(pageId, id!, image.assetId, [.2, .2, .8, .8])
    const stamp = await pdf.addImageStamp(pageId, file, [.1, .1, .25, .25])
    const steps = pdf.stopRecording()
    const target = officeAPI.createPdf({ makeCurrent: false }), dest = target.getPages()[0]!.id
    const cross = await target.replayRecordingFrom(target.getRecordingSources()[0]!, { pages: { [pageId]: dest } })
    const imported = target.getContentObjects(dest)[0]?.image
    const importedStamp = target.getAnnotations(dest)[0]?.stampImageAssetId
    const originalStamp = pdf.getAnnotations(pageId).find(item => item.id === stamp)?.stampImageAssetId
    const distinct = !!imported && imported.assetId !== image.assetId && !!importedStamp && importedStamp !== originalStamp
    const undone = [pdf.undo(), pdf.undo(), pdf.undo()]
    const rejected = [{ width: 64 }, { visualSignature: 'image' }].map(patch => {
      const altered = structuredClone(steps)
      const first = altered[0]!
      if (first.id !== 'pdf.command.add-content-object') throw new Error('Missing image step')
      Object.assign(first.params.input.image!, patch)
      return pdf.runSequence(altered).result
    })
    const replay = await pdf.runSequenceAsync(structuredClone(steps))
    const copy = pdf.getContentObjects(pageId).find(item => item.image?.assetId === image.assetId)
    return { cross: cross.result, distinct, importedCrop: imported?.crop, count: steps.length, rejected, undone, replay, crop: copy?.image?.crop, fresh: copy?.id !== id,
      stamp: pdf.getAnnotations(pageId).some(item => item.stampImageAssetId && item.id !== stamp),
      embedded: JSON.stringify(steps).includes('data:image') }
  })
  expect(result).toEqual({ cross: true, distinct: true, importedCrop: [.2, .2, .8, .8], count: 3, rejected: [false, false], undone: [true, true, true], replay: { result: true, index: -1 },
    crop: [.2, .2, .8, .8], fresh: true, stamp: true, embedded: false })
})


test('recording checkbox edits preserve native on-state names and replay through form history', async ({ page }) => {
  await openPdf(page, true)
  expect(await evaluateWorkbench(page, async ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, unitId = pdf.getId(), pageId = pdf.getPages()[0]!.id
    await pdf.designFormFields({ fields: [{ id: 'record-check', name: 'Confirm', kind: 'checkbox',
      widgets: [{ pageId, bounds: [.1, .1, .2, .2], onValue: 'Accepted' }] }] })
    const target = pdf.getFormFields().find(field => field.name === 'Confirm')!
    const run = (id: string) => studio.executeCommandSync<{ unitId: string }, boolean>(`pdf.ui.${id}-recording`, { unitId })
    return run('start') && pdf.setFormFieldValue(target.fieldId, { kind: 'button', name: 'Accepted' }) && run('stop') && run('edit')
  })).toBe(true)
  const dialog = page.getByRole('dialog', { name: '编辑录制步骤' })
  const checkbox = dialog.getByRole('checkbox')
  await expect(checkbox).toBeChecked()
  await checkbox.uncheck()
  await dialog.getByRole('button', { name: '保存步骤' }).click()
  await expect(dialog).toBeHidden()
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, unitId = pdf.getId()
    const current = () => pdf.getFormFields().find(field => field.name === 'Confirm')!.value
    return [current(), studio.executeCommandSync('pdf.ui.replay-recording', { unitId }), current(), pdf.undo(), current()]
  })).toEqual([{ kind: 'button', name: 'Accepted' }, true, { kind: 'button', name: null }, true, { kind: 'button', name: 'Accepted' }])
})


test('PDF reference menu keys target only the active canvas or thumbnail and unmount while open', async ({ page }) => {
  const workbench = await openPdf(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.getActivePdf()!.insertPage(1)
    const canvas = officeAPI.createMenu({ id: 'canvas-next', title: '画布下一页', action: 'pdf.ui.next-page' })
    const rail = officeAPI.createMenu({ id: 'rail-next', title: '缩略图下一页', action: 'pdf.ui.next-page' })
    canvas.appendTo(['pdfs.contextMenu.canvas', 'contextMenu.quick'])
    rail.appendTo(['pdfs.contextMenu.page-thumbnail', 'contextMenu.layout'])
    officeAPI.updateMenuConfig({ 'pdfs-ui.command.page-thumbnail.copy': { title: '创建页面副本', disabled: true } })
    Object.assign(window, { removePdfContext: () => { canvas.dispose(); rail.dispose() } })
  })
  const thumbnail = workbench.getByLabel('页面缩略图').getByRole('button', { name: '第 1 页', exact: true })
  const entry = (name: string) => page.getByRole('menuitem', { name, exact: true })
  await thumbnail.click({ button: 'right' })
  await expect(entry('创建页面副本')).toBeDisabled()
  await expect(entry('画布下一页')).toBeHidden()
  await entry('缩略图下一页').click()
  await expect(workbench.locator('.pdf-viewport')).toHaveAttribute('aria-label', 'PDF 第 2 页，共 2 页')
  await workbench.locator('[data-pdf-current-page=true] .pdf-page-canvas').click({ button: 'right' })
  await expect(entry('画布下一页')).toBeVisible()
  await expect(entry('缩略图下一页')).toBeHidden()
  await page.evaluate(() => (window as Window & { removePdfContext: () => void }).removePdfContext())
  await expect(entry('画布下一页')).toBeHidden()
  await thumbnail.click({ button: 'right' })
  await expect(entry('创建页面副本')).toBeVisible()
  await expect(entry('缩略图下一页')).toBeHidden()
})
