import { expect, test } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

for (const rotation of [0, 90]) test(`PDF inspector px editing retains point API and native history at page rotation ${rotation}`, async ({ page }) => {
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台', exact: true }).getByRole('tab', { name: 'PDF', exact: true }).click()
  const workbench = page.locator('.pdf-workbench')
  const paper = workbench.locator('[data-pdf-current-page=true] .pdf-page-canvas')
  await expect(paper.locator('canvas[data-render-backend]').first()).toBeVisible()
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const source = await evaluateWorkbench(page, ({ officeAPI, studio }, rotation) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    if (rotation && !target.rotate(90)) throw new Error('Expected a landscape PDF page')
    const id = target.addContentObject({ kind: 'rectangle', bounds: [.15, .15, .5, .5], fill: null,
      stroke: [0, 0, 0], lineWidth: 1, text: '' })!
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    const geometry = target.getGeometry()
    return { id, object: target.getContentObjects().find(object => object.id === id)!, revision: pdf.getRevision(),
      width: geometry.rotation % 180 === 0 ? geometry.width : geometry.height,
      height: geometry.rotation % 180 === 0 ? geometry.height : geometry.width }
  }, rotation)
  await expect(paper).toHaveAttribute('data-pdf-object-tool', 'select-object')
  await expect.poll(() => paper.evaluate(el => el.clientWidth > el.clientHeight)).toBe(rotation === 90)
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const bounds = (await paper.boundingBox())!
  await paper.click({ position: { x: bounds.width * .3, y: bounds.height * .3 } })
  await expect(paper).toHaveAttribute('data-pdf-selected-object', source.id)
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) =>
    studio.executeCommandSync('pdf.ui.object-properties', { unitId: officeAPI.getActivePdf()!.getId(), value: 'open' }))).toBe(true)
  const panel = workbench.getByRole('complementary', { name: 'PDF 对象属性' })
  const horizontal = panel.getByRole('spinbutton', { name: '水平位置', exact: true })
  const stroke = panel.getByRole('spinbutton', { name: '对象描边宽度', exact: true })
  expect(Number(await horizontal.inputValue())).toBeCloseTo(source.object.bounds[0] * source.width * 4 / 3, 2)
  await expect(stroke).toHaveValue('1.33')
  await stroke.focus()
  await stroke.press('Tab')
  await panel.getByRole('button', { name: '应用属性', exact: true }).click()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(source.revision)
  await horizontal.fill('120')
  await horizontal.press('Tab')
  await stroke.fill('4')
  await stroke.press('Tab')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(source.revision)
  await panel.getByRole('button', { name: '应用属性', exact: true }).click()
  const current = () => evaluateWorkbench(page, ({ officeAPI }, id) =>
    officeAPI.getActivePdf()!.getPageByIndex(0)!.getContentObjects().find(object => object.id === id)!, source.id)
  await expect.poll(async () => (await current()).lineWidth).toBe(3)
  const changed = await current()
  expect(changed.bounds[0] * source.width).toBeCloseTo(90)
  expect((changed.bounds[2] - changed.bounds[0]) * source.width).toBeCloseTo((source.object.bounds[2] - source.object.bounds[0]) * source.width, 2)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(source.revision + 1)
  const result = await evaluateWorkbench(page, async ({ officeAPI }, id) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    if (!pdf.undo()) throw new Error('Expected px property undo')
    const undone = target.getContentObjects().find(object => object.id === id)!
    if (!pdf.redo()) throw new Error('Expected px property redo')
    const redone = target.getContentObjects().find(object => object.id === id)!
    const opened = await officeAPI.openPdf(await pdf.exportPdf(), { makeCurrent: false })
    try { return { undone, redone, reopened: opened.getPageByIndex(0)!.getContentObjects().find(object => object.id === id)! } }
    finally { officeAPI.closePdf(opened.getId()) }
  }, source.id)
  expect(result.undone.bounds).toEqual(source.object.bounds)
  expect(result.undone.lineWidth).toBe(1)
  expect(result.reopened.bounds).toEqual(result.redone.bounds)
  expect(result.reopened.lineWidth).toBe(3)
})
