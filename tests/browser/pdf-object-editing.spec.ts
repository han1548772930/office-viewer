import { expect, test, type Page } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

async function open(page: Page) {
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
  const workbench = page.locator('.pdf-workbench')
  const canvas = workbench.locator('[data-pdf-current-page=true] .pdf-page-canvas')
  await expect(canvas.locator('[data-render-backend]').first()).toBeVisible()
  return { workbench, canvas, viewport: workbench.locator('.pdf-viewport') }
}

const objects = (page: Page) => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getContentObjects())

test('pointer insertion opens the Canvas text input and its edit uses the native history', async ({ page }) => {
  const { workbench, canvas, viewport } = await open(page)
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '插入文本框', exact: true }).click()
  const { x, y, width, height } = (await canvas.boundingBox())!
  await page.mouse.move(x + .2 * width, y + .2 * height)
  await page.mouse.down()
  await page.mouse.move(x + .67 * width, y + .31 * height, { steps: 8 })
  await page.mouse.up()
  const editor = canvas.getByRole('textbox', { name: '编辑页内文字' })
  await expect(editor).toBeFocused()
  await editor.fill('原生 PDF 页内输入')
  await editor.press('ControlOrMeta+Enter')
  await expect(editor).toBeHidden()
  await expect.poll(async () => (await objects(page))[0]?.text).toBe('原生 PDF 页内输入')
  await viewport.press('ControlOrMeta+z')
  await expect.poll(async () => (await objects(page))[0]?.text).toBe('')
  await viewport.press('ControlOrMeta+y')
  await canvas.dblclick({ position: { x: .35 * width, y: .24 * height } })
  await expect(editor).toHaveValue('原生 PDF 页内输入')
  await editor.press('Escape')
  await expect(viewport).toBeFocused()
})

test('clipboard uses selected PDF objects, and cut and paste retain author content and appearance', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write'])
  const { workbench, canvas, viewport } = await open(page)
  const id = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    const id = target.addContentObject({ kind: 'text', bounds: [.2, .2, .52, .32], text: '剪贴板保真',
      bold: true, fontSize: 18, textColor: [.15, .25, .75] })!
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    return id
  })
  const size = (await canvas.boundingBox())!
  await canvas.click({ position: { x: size.width * .3, y: size.height * .25 } })
  await expect(canvas).toHaveAttribute('data-pdf-selected-object', id)
  await workbench.getByRole('button', { name: '剪切', exact: true }).click()
  await expect.poll(async () => (await objects(page)).length).toBe(0)
  await workbench.getByRole('button', { name: '粘贴', exact: true }).click()
  await expect.poll(async () => (await objects(page)).length).toBe(1)
  expect((await objects(page))[0]).toMatchObject({ text: '剪贴板保真', bold: true, fontSize: 18, textColor: [.15, .25, .75] })
  expect((await objects(page))[0]?.id).not.toBe(id)
  await viewport.press('ControlOrMeta+z')
  await expect.poll(async () => (await objects(page)).length).toBe(0)
  await viewport.press('ControlOrMeta+z')
  await expect.poll(async () => (await objects(page))[0]?.id).toBe(id)
})
