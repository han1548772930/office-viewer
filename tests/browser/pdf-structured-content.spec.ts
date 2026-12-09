import { expect, test, type Locator, type Page } from '@playwright/test'
import { readFile } from 'node:fs/promises'
import { evaluateWorkbench } from './helpers/workbench-runtime'

async function dragRegion(page: Page, paper: Locator, from: [number, number], to: [number, number]): Promise<void> {
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const bounds = await paper.boundingBox()
  if (!bounds) throw new Error('Expected the active PDF page')
  await page.mouse.move(bounds.x + bounds.width * from[0], bounds.y + bounds.height * from[1])
  await page.mouse.down()
  await page.mouse.move(bounds.x + bounds.width * to[0], bounds.y + bounds.height * to[1], { steps: 6 })
  await page.mouse.up()
}

test('PDF Ribbon structures edit through the Canvas and preserve cell identities after native save and reopen', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.locator('.pdf-viewport')
  const paper = viewport.locator('[data-pdf-current-page="true"] .pdf-page-canvas')
  const panel = workbench.getByRole('complementary', { name: 'PDF 对象属性' })
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '段落', exact: true }).click()
  await expect(paper).toHaveAttribute('data-pdf-object-tool', 'paragraph')
  await dragRegion(page, paper, [.15, .08], [.65, .23])
  const paragraphText = panel.getByRole('textbox', { name: '段落文字' })
  await expect(paragraphText).toBeFocused()
  await paragraphText.fill('Page paragraph')
  await panel.getByRole('button', { name: '添加段落' }).click()
  await paragraphText.fill('Second paragraph')
  await panel.getByRole('button', { name: '应用属性' }).click()

  await workbench.getByRole('button', { name: '表格', exact: true }).click()
  await page.getByRole('button', { name: '2 行 2 列', exact: true }).click()
  await expect(paper).toHaveAttribute('data-pdf-object-tool', 'table')
  await dragRegion(page, paper, [.15, .3], [.75, .53])
  const cellText = panel.getByRole('textbox', { name: '单元格文字' })
  await expect(cellText).toBeFocused()
  await cellText.fill('Table heading')
  await cellText.press('Tab')
  await expect(panel.getByRole('spinbutton', { name: '表格列', exact: true })).toHaveValue('2')
  await cellText.fill('Recover me')
  await cellText.press('Shift+Tab')
  await expect(cellText).toHaveValue('Table heading')
  await panel.getByRole('button', { name: '表格结构', exact: true }).click()
  const mergeColumn = panel.getByRole('spinbutton', { name: '合并至列' })
  await mergeColumn.fill('2')
  await mergeColumn.press('Tab')
  await panel.getByRole('button', { name: '合并单元格' }).click()
  await panel.getByRole('button', { name: '应用属性' }).click()
  const table = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getTables()[0]!.getData().body)
  await expect.poll(table).toMatchObject({
    cells: [{ text: 'Table heading' }, { text: 'Recover me' }, { text: '' }, { text: '' }],
    merges: [{ top: 0, left: 0, bottom: 0, right: 1 }],
  })
  await viewport.press('ControlOrMeta+z')
  await expect.poll(table).toMatchObject({ cells: Array.from({ length: 4 }, () => ({ text: '' })), merges: [] })
  await viewport.press('ControlOrMeta+y')
  await expect.poll(async () => (await table()).merges.length).toBe(1)
  const identity = (await table()).cells.map(cell => cell.id)

  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const bounds = await paper.boundingBox()
  if (!bounds) throw new Error('Missing PDF table Canvas')
  await page.mouse.click(bounds.x + bounds.width * .62, bounds.y + bounds.height * .35)
  await expect(cellText).toHaveValue('Table heading')
  await expect(panel.getByRole('spinbutton', { name: '表格列', exact: true })).toHaveValue('1')

  await workbench.getByRole('button', { name: '列表', exact: true }).click()
  await expect(paper).toHaveAttribute('data-pdf-object-tool', 'list')
  await dragRegion(page, paper, [.68, .08], [.93, .23])
  await panel.getByRole('textbox', { name: '列表项文字' }).fill('List item')
  await panel.getByRole('button', { name: '应用属性' }).click()

  const downloading = page.waitForEvent('download')
  await viewport.press('ControlOrMeta+s')
  const path = await (await downloading).path()
  if (!path) throw new Error('Missing PDF download')
  const bytes = await readFile(path)
  const reopened = await evaluateWorkbench(page, async ({ officeAPI }, data) => {
    const pdf = await officeAPI.openPdf(new File([new Uint8Array(data)], 'Structures.pdf', { type: 'application/pdf' }), { makeCurrent: false })
    try {
      const first = pdf.getPageByIndex(0)!, table = first.getTables()[0]!
      const texts = (await first.getTextSpans()).map(span => span.text).join(' ')
      const before = table.getData().body
      table.split(0, 0)
      return { texts, before, list: first.getLists()[0]!.getData().body,
        recovered: { id: table.getCell(0, 1).getId(), text: table.getCell(0, 1).getText() } }
    } finally { officeAPI.closePdf(pdf.getId()) }
  }, Array.from(bytes))
  expect(reopened.texts).toContain('Page paragraph')
  expect(reopened.texts).toContain('Table heading')
  expect(reopened.texts).toContain('List item')
  expect(reopened.texts).not.toContain('Recover me')
  expect(reopened.before.cells.map(cell => cell.id)).toEqual(identity)
  expect(reopened.list).toMatchObject({ preset: 'unorderedDisc', items: [{ id: 'item-1', text: 'List item', level: 0 }] })
  expect(reopened.recovered).toEqual({ id: identity[1], text: 'Recover me' })
})
