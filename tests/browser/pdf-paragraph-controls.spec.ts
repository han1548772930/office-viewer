import { expect, test } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

test('PDF paragraph px controls and multiple line height publish once, respect locks and survive native reopening', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台', exact: true }).getByRole('tab', { name: 'PDF', exact: true }).click()
  await expect(page.locator('[data-pdf-current-page=true] .pdf-page-canvas [data-render-backend]').first()).toBeVisible()
  const workbench = page.locator('.pdf-workbench')
  const source = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    const paragraph = target.insertParagraph({ text: 'Paragraph units', left: 60, top: 60, width: 240, height: 120 })
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    return { id: paragraph.getId(), object: paragraph.getData(), revision: pdf.getRevision() }
  })
  const paper = workbench.locator('[data-pdf-current-page=true] .pdf-page-canvas')
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  await expect(paper).toHaveAttribute('data-pdf-object-tool', 'select-object')
  const rect = (await paper.boundingBox())!, bounds = source.object.bounds
  await paper.click({ position: { x: (bounds[0] + bounds[2]) / 2 * rect.width, y: (bounds[1] + bounds[3]) / 2 * rect.height } })
  await expect(paper).toHaveAttribute('data-pdf-selected-object', source.id)
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    if (!studio.executeCommandSync('pdf.ui.object-properties', { unitId: officeAPI.getActivePdf()!.getId() })) throw new Error('Expected object properties')
  })
  const panel = workbench.getByRole('complementary', { name: 'PDF 对象属性' })
  await panel.getByText('段落格式', { exact: true }).click()
  const line = panel.getByRole('spinbutton', { name: '行距', exact: true })
  await expect(line).toHaveValue('1.20')
  await line.fill('1.5')
  await line.press('Tab')
  const first = panel.getByRole('spinbutton', { name: '首行缩进', exact: true })
  await first.fill('-12')
  await first.press('Tab')
  const before = panel.getByRole('spinbutton', { name: '段前间距', exact: true })
  await before.fill('8')
  await before.press('Tab')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(source.revision)
  await expect(paper).toHaveAttribute('data-pdf-selected-object', source.id)
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const lock = studio.acquireCommandLock(['pdf.command.update-content-object'], { id: 'pdf-paragraph-lock', message: 'Locked' },
      { unitId: officeAPI.getActivePdf()!.getId() })
    Object.assign(window, { releasePdfParagraphLock: () => lock.dispose() })
  })
  await expect(line).toBeDisabled()
  await expect(first).toBeDisabled()
  await expect(panel.getByRole('button', { name: '应用属性', exact: true })).toBeDisabled()
  await page.evaluate(() => (window as Window & { releasePdfParagraphLock(): void }).releasePdfParagraphLock())
  await expect(line).toHaveValue('1.50')
  await expect(first).toHaveValue('-12.00')
  await panel.getByRole('button', { name: '应用属性', exact: true }).click()
  const current = () => evaluateWorkbench(page, ({ officeAPI }, id) =>
    officeAPI.getActivePdf()!.getPageByIndex(0)!.getContentObjects().find(object => object.id === id)!, source.id)
  await expect.poll(async () => (await current()).body).toMatchObject({ kind: 'paragraph', blocks: [
    { style: { lineHeight: 1.5, lineHeightMode: 'multiple', firstLineIndent: -9, spacingBefore: 6 } },
  ] })
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(source.revision + 1)
  const result = await evaluateWorkbench(page, async ({ officeAPI }, id) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    if (!pdf.undo()) throw new Error('Expected paragraph property undo')
    const undone = target.getContentObjects().find(object => object.id === id)!
    if (!pdf.redo()) throw new Error('Expected paragraph property redo')
    const redone = target.getContentObjects().find(object => object.id === id)!
    const opened = await officeAPI.openPdf(await pdf.exportPdf(), { makeCurrent: false })
    try { return { undone, redone, reopened: opened.getPageByIndex(0)!.getContentObjects().find(object => object.id === id)! } }
    finally { officeAPI.closePdf(opened.getId()) }
  }, source.id)
  expect(result.undone.body).toEqual(source.object.body)
  expect(result.reopened.body).toEqual(result.redone.body)
})

test('PDF Facade legacy fixed points remain exact across mode changes, history and native reopening', async ({ page }) => {
  await page.goto('/')
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.createPdf({ name: 'Legacy paragraph points', makeCurrent: false })
    try {
      const paragraph = pdf.getPageByIndex(0)!.insertParagraph({ text: 'Legacy' }), id = paragraph.getBlocks()[0]!.id
      paragraph.setBlockStyle(id, { lineHeight: 18, indent: 9 })
      const legacy = paragraph.getBlocks()[0]!
      paragraph.setBlockStyle(id, { lineHeight: 1.5, lineHeightMode: 'multiple' })
      if (!pdf.undo()) throw new Error('Expected rule change undo')
      const undone = paragraph.getBlocks()[0]!
      if (!pdf.redo()) throw new Error('Expected rule change redo')
      const redone = paragraph.getBlocks()[0]!
      const opened = await officeAPI.openPdf(await pdf.exportPdf(), { makeCurrent: false })
      try { return { legacy, undone, redone, reopened: opened.getPageByIndex(0)!.getParagraphs()[0]!.getBlocks()[0]! } }
      finally { officeAPI.closePdf(opened.getId()) }
    } finally { officeAPI.closePdf(pdf.getId()) }
  })
  expect(result.legacy.style).toMatchObject({ lineHeight: 18, indent: 9 })
  expect(result.legacy.style?.lineHeightMode).toBeUndefined()
  expect(result.undone).toEqual(result.legacy)
  expect(result.redone.style).toMatchObject({ lineHeight: 1.5, lineHeightMode: 'multiple', indent: 9 })
  expect(result.reopened).toEqual(result.redone)
})
