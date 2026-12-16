import { expect, test, type Page } from '@playwright/test'
import { readFile } from 'node:fs/promises'
import { evaluateWorkbench } from './helpers/workbench-runtime'

function dividers(page: Page) {
  return evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getDividers().map(divider => ({
    id: divider.getId(), stroke: divider.getStroke(), transform: divider.getTransform(),
  })))
}

test('PDF divider is inserted with one Ribbon action and reopens as an editable vector element', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.locator('.pdf-viewport')
  await expect(viewport.locator('[data-render-backend]').first()).toBeVisible()
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '分割线', exact: true }).click()
  await expect.poll(async () => (await dividers(page)).length).toBe(1)
  const [added] = await dividers(page)
  expect(added!.transform.width).toBeGreaterThan(0)
  await expect(viewport.locator('.pdf-page-canvas').first()).toHaveAttribute('data-pdf-selected-object', added!.id)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const target = officeAPI.getActivePdf()!.getPageByIndex(0)!.getDividers()[0]!
    target.setStroke({ width: 3, color: '#3366ff', dash: [4, 2], dashPhase: 1, opacity: .75 })
  })
  const [styled] = await dividers(page)
  expect(styled!.transform).toEqual(added!.transform)
  expect(styled!.stroke).toMatchObject({ width: 3, color: [.2, .4, 1], dash: [4, 2], opacity: .75 })
  await viewport.press('ControlOrMeta+z')
  await expect.poll(() => dividers(page)).toEqual([added])
  await viewport.press('ControlOrMeta+y')
  await expect.poll(() => dividers(page)).toEqual([styled])

  const downloading = page.waitForEvent('download')
  await viewport.press('ControlOrMeta+s')
  const download = await downloading
  const path = await download.path()
  if (!path) throw new Error('Missing native divider PDF download')
  const bytes = await readFile(path)
  expect(bytes.subarray(0, 5).toString()).toBe('%PDF-')
  const result = await evaluateWorkbench(page, async ({ officeAPI }, data) => {
    const reopened = await officeAPI.openPdf(new File([new Uint8Array(data)], 'Divider.pdf', { type: 'application/pdf' }), { makeCurrent: false })
    try {
      const divider = reopened.getPageByIndex(0)!.getDividers()[0]!
      return { id: divider.getId(), stroke: divider.getStroke(), transform: divider.getTransform() }
    } finally { officeAPI.closePdf(reopened.getId()) }
  }, Array.from(bytes))
  expect(result.id).toBe(styled!.id)
  expect(result.stroke).toMatchObject({ width: 3, dash: [4, 2], dashPhase: 1, opacity: .75 })
  expect(result.transform.width).toBeCloseTo(styled!.transform.width)
})

test('divider inspector removes the stroke, preserves selection and native reopen, then restores a pixel preset', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  await expect(viewport.locator('[data-render-backend]').first()).toBeVisible()
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '分割线', exact: true }).click()
  await expect.poll(async () => (await dividers(page)).length).toBe(1)
  const [added] = await dividers(page)
  expect(added!.stroke.width).toBe(.75)
  await workbench.getByRole('tab', { name: '视图', exact: true }).click()
  await workbench.getByRole('button', { name: '属性', exact: true }).click()
  const inspector = workbench.getByRole('complementary', { name: 'PDF 对象属性' })
  const stroke = inspector.getByRole('combobox', { name: '描边', exact: true })
  await stroke.click()
  await page.getByRole('option', { name: '—', exact: true }).click()
  await expect.poll(async () => (await dividers(page))[0]!.stroke.enabled).toBe(false)
  await expect(viewport.locator('.pdf-page-canvas').first()).toHaveAttribute('data-pdf-selected-object', added!.id)
  const [hidden] = await dividers(page)
  expect(hidden!.transform).toEqual(added!.transform)
  await viewport.press('ControlOrMeta+z')
  await expect.poll(() => dividers(page)).toEqual([added])
  await viewport.press('ControlOrMeta+y')
  await expect.poll(() => dividers(page)).toEqual([hidden])

  const downloading = page.waitForEvent('download')
  await viewport.press('ControlOrMeta+s')
  const download = await downloading, path = await download.path()
  if (!path) throw new Error('Missing native hidden-divider PDF download')
  const bytes = await readFile(path)
  const reopened = await evaluateWorkbench(page, async ({ officeAPI }, data) => {
    const pdf = await officeAPI.openPdf(new File([new Uint8Array(data)], 'HiddenDivider.pdf', { type: 'application/pdf' }), { makeCurrent: false })
    try {
      const divider = pdf.getPageByIndex(0)!.getDividers()[0]!
      return { id: divider.getId(), stroke: divider.getStroke(), transform: divider.getTransform() }
    } finally { officeAPI.closePdf(pdf.getId()) }
  }, Array.from(bytes))
  expect(reopened.id).toBe(added!.id)
  expect(reopened.stroke.enabled).toBe(false)
  expect(reopened.transform.width).toBeCloseTo(added!.transform.width)
  await stroke.click()
  await page.getByRole('option', { name: '2 px', exact: true }).click()
  await expect.poll(async () => (await dividers(page))[0]!.stroke.width).toBe(1.5)
  const [restored] = await dividers(page)
  expect(restored!.stroke.enabled).toBeUndefined()
  expect(restored!.stroke.color).toEqual([205 / 255, 208 / 255, 216 / 255])
  expect(restored!.transform).toEqual(added!.transform)
})
