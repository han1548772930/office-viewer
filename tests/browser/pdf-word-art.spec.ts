import { readFile } from 'node:fs/promises'
import { expect, test } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

test('PDF WordArt Ribbon insertion, editing, history and native reopen use one text object', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.locator('.pdf-viewport')
  await expect(viewport.locator('[data-pdf-current-page="true"] .pdf-page-canvas')).toHaveAttribute('aria-busy', 'false')
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '艺术字', exact: true }).click()
  const panel = workbench.getByRole('complementary', { name: 'PDF 对象属性' })
  await panel.getByRole('textbox', { name: '艺术字文字' }).fill('WordArt proof')
  await panel.getByRole('combobox', { name: '艺术字变形' }).click()
  await page.getByRole('option', { name: '波浪', exact: true }).click()
  await panel.getByRole('checkbox', { name: '文字轮廓' }).check()
  await panel.getByRole('checkbox', { name: '线性文字渐变' }).check()
  await panel.getByRole('button', { name: '应用属性' }).click()
  const artwork = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getWordArts()[0]!.getData())
  await expect.poll(artwork).toMatchObject({
    text: 'WordArt proof', wordArt: { preset: 'textWave1', outline: { width: 1 }, gradient: { angle: 0 } },
  })
  await viewport.press('ControlOrMeta+z')
  await expect.poll(artwork).toMatchObject({ text: '艺术字', wordArt: { preset: 'textArchUp', outline: null, gradient: null } })
  await viewport.press('ControlOrMeta+y')
  await expect.poll(artwork).toMatchObject({ text: 'WordArt proof', wordArt: { preset: 'textWave1' } })

  const downloading = page.waitForEvent('download')
  await viewport.press('ControlOrMeta+s')
  const path = await (await downloading).path()
  if (!path) throw new Error('Missing native WordArt download')
  const reopened = await evaluateWorkbench(page, async ({ officeAPI }, input) => {
    const pdf = await officeAPI.openPdf(new File([new Uint8Array(input)], 'Reopened.pdf', { type: 'application/pdf' }), { makeCurrent: false })
    try {
      const page = pdf.getPageByIndex(0)!
      return { art: page.getWordArts()[0]!.getData(), selectable: (await page.getTextSpans()).map(span => span.text).join(' ') }
    } finally { officeAPI.closePdf(pdf.getId()) }
  }, Array.from(await readFile(path)))
  expect(reopened.art).toMatchObject({ text: 'WordArt proof', wordArt: { preset: 'textWave1', outline: { width: 1 }, gradient: { angle: 0 } } })
  expect(reopened.selectable).toContain('WordArt proof')
})
