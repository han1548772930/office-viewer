import { expect, test, type Page } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

async function openFontObject(page: Page) {
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台', exact: true }).getByRole('tab', { name: 'PDF', exact: true }).click()
  await expect(page.locator('[data-pdf-current-page=true] .pdf-page-canvas [data-render-backend]').first()).toBeVisible()
  const workbench = page.locator('.pdf-workbench')
  const id = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!
    const id = pdf.getPageByIndex(0)!.addContentObject({ kind: 'text', text: 'Font controls', fontName: 'Arial', fontSize: 24,
      bounds: [.15, .15, .65, .28] })!
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    return id
  })
  const paper = workbench.locator('[data-pdf-current-page=true] .pdf-page-canvas')
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const size = (await paper.boundingBox())!
  await paper.click({ position: { x: size.width * .3, y: size.height * .2 } })
  await expect(paper).toHaveAttribute('data-pdf-selected-object', id)
  return { workbench, paper, id }
}

test('PDF font menu uses the shared catalog, localized plugin choices and fixed size presets', async ({ page }) => {
  const { workbench, paper, id } = await openFontObject(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const registration = officeAPI.addFonts([{ name: 'Office PDF Font', label: 'PDF 插件字体' },
      { name: 'Unused PDF Font', label: '未选插件字体' }])
    Object.assign(window, { releasePdfFontCatalog: () => registration.dispose() })
  })
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const bounds = (await paper.boundingBox())!
  await paper.dblclick({ position: { x: bounds.width * .3, y: bounds.height * .2 } })
  const input = paper.getByRole('textbox', { name: '编辑页内文字', exact: true })
  await expect(input).toBeFocused()
  await input.press('ControlOrMeta+a')
  await workbench.getByRole('tab', { name: '文字', exact: true }).click()
  const font = workbench.getByRole('combobox', { name: '字体名称', exact: true })
  await font.click()
  // AutoComplete virtualizes the font catalog. Reach the two appended entries
  // through the visible list instead of the screen reader's three-option window.
  const popup = page.locator('.ant-select-dropdown:visible')
  const endOfList = async () => {
    await expect(popup).toHaveCount(1)
    await popup.hover()
    await page.mouse.wheel(0, 100_000)
  }
  await endOfList()
  await expect(popup.getByText('未选插件字体', { exact: true })).toBeVisible()
  await popup.getByText('PDF 插件字体', { exact: true }).click()
  await expect(font).toHaveValue('PDF 插件字体')
  const size = workbench.getByRole('combobox', { name: '字号', exact: true })
  await size.click()
  await popup.locator('.ant-select-item-option-content').getByText('26', { exact: true }).click()
  await expect(size).toHaveValue('26')
  const revision = await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())
  await page.evaluate(() => (window as Window & { releasePdfFontCatalog(): void }).releasePdfFontCatalog())
  await font.click()
  await endOfList()
  await expect(popup.getByText('Office PDF Font', { exact: true })).toBeVisible()
  await expect(popup.getByText('未选插件字体', { exact: true })).toHaveCount(0)
  await font.press('Escape')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(revision)
  await input.press('ControlOrMeta+Enter')
  await expect(input).toBeHidden()
  const current = await evaluateWorkbench(page, ({ officeAPI }, id) =>
    officeAPI.getActivePdf()!.getPageByIndex(0)!.getContentObjects().find(object => object.id === id)!, id)
  expect(current).toMatchObject({ text: 'Font controls', body: { kind: 'paragraph', blocks: [
    { text: 'Font controls', textStyle: { fontFamily: 'Office PDF Font', fontSize: 26 } },
  ] } })
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(revision + 1)
})

test('PDF property font-size controls retain the draft, respect command locks and publish once on Apply', async ({ page }) => {
  const { workbench, id } = await openFontObject(page)
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    studio.executeCommandSync('pdf.ui.object-properties', { unitId: officeAPI.getActivePdf()!.getId() })
  })
  const panel = workbench.getByRole('complementary', { name: 'PDF 对象属性' })
  const size = panel.getByRole('spinbutton', { name: '对象字号', exact: true })
  const original = await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())
  await panel.getByRole('button', { name: '增大对象字号', exact: true }).click()
  await expect(size).toHaveValue('26.00')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(original)
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const lock = studio.acquireCommandLock(['pdf.command.update-content-object'], { id: 'pdf-font-size-lock', message: 'Locked' },
      { unitId: officeAPI.getActivePdf()!.getId() })
    Object.assign(window, { releasePdfFontSizeLock: () => lock.dispose() })
  })
  await expect(panel.getByRole('button', { name: '增大对象字号', exact: true })).toBeDisabled()
  await expect(panel.getByRole('button', { name: '减小对象字号', exact: true })).toBeDisabled()
  await expect(panel.getByRole('button', { name: '应用属性', exact: true })).toBeDisabled()
  await page.evaluate(() => (window as Window & { releasePdfFontSizeLock(): void }).releasePdfFontSizeLock())
  await panel.getByRole('button', { name: '应用属性', exact: true }).click()
  const current = () => evaluateWorkbench(page, ({ officeAPI }, id) =>
    officeAPI.getActivePdf()!.getPageByIndex(0)!.getContentObjects().find(object => object.id === id)!, id)
  await expect.poll(async () => (await current()).fontSize).toBe(26)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(original + 1)
  await evaluateWorkbench(page, ({ officeAPI }) => { if (!officeAPI.getActivePdf()!.undo()) throw new Error('Expected font history') })
  await expect.poll(async () => (await current()).fontSize).toBe(24)
  await evaluateWorkbench(page, ({ officeAPI }) => { if (!officeAPI.getActivePdf()!.redo()) throw new Error('Expected font redo') })
  await expect.poll(async () => (await current()).fontSize).toBe(26)
  const reopened = await evaluateWorkbench(page, async ({ officeAPI }, id) => {
    const file = await officeAPI.getActivePdf()!.exportPdf()
    const opened = await officeAPI.openPdf(file, { makeCurrent: false })
    try { return opened.getPageByIndex(0)!.getContentObjects().find(object => object.id === id) }
    finally { officeAPI.closePdf(opened.getId()) }
  }, id)
  expect(reopened).toMatchObject({ id, fontName: 'Arial', fontSize: 26, text: 'Font controls' })
})
