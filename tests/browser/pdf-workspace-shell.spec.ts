import { expect, test, type Page } from '@playwright/test'
import { readFile } from 'node:fs/promises'
import { evaluateWorkbench } from './helpers/workbench-runtime'

const fileMenu = (page: Page) => page.getByRole('button', { name: '文件菜单', exact: true })
const menuItem = (page: Page, name: string) => page.getByRole('menuitem', { name, exact: true })
const fileTitle = (page: Page) => page.locator('.file-context-name')
const saveStatus = (page: Page) => page.locator('.file-context-status')
const workspaces = (page: Page) => page.getByRole('navigation', { name: '工作台', exact: true })

async function fileAction(page: Page, action: string): Promise<void> {
  await fileMenu(page).click()
  await menuItem(page, action).click()
}

async function chooseOpenPdf(page: Page, name: string): Promise<void> {
  await fileAction(page, '已打开的 PDF')
  await menuItem(page, name).click()
}

test('the example opens, switches, saves and closes native PDFs while retaining Sheets and Docs', async ({ page }) => {
  test.setTimeout(120_000)
  const errors: string[] = []
  page.on('pageerror', error => errors.push(error.message))
  await page.goto('/')
  const sheets = page.locator('#workbook-workspace .excel-workbench')
  await expect(sheets).toBeVisible()
  await sheets.evaluate(element => { element.setAttribute('data-test-original-host', 'sheets') })

  const seed = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const workbook = officeAPI.getActiveWorkbook()!
    workbook.getActiveSheet()!.getRange('A1').setValue('Sheets draft')
    const sample = officeAPI.createPdf({ name: 'Shell sample', width: 360, height: 540, makeCurrent: false })
    try { return [...new Uint8Array(await (await sample.exportPdf()).arrayBuffer())] }
    finally { officeAPI.closePdf(sample.getId()) }
  })
  await workspaces(page).getByRole('tab', { name: '文档', exact: true }).click()
  const docs = page.locator('#document-workspace .document-workbench')
  await expect(docs).toBeVisible()
  await docs.evaluate(element => { element.setAttribute('data-test-original-host', 'docs') })
  const bridge = docs.getByRole('textbox', { name: '文档文字输入', exact: true })
  await bridge.pressSequentially('Docs draft')
  await expect(saveStatus(page)).toHaveText('未保存更改')

  const picker = page.waitForEvent('filechooser')
  await bridge.press('Control+o')
  await (await picker).setFiles({ name: 'Imported.PDF', mimeType: 'application/pdf', buffer: Buffer.from(seed) })
  const pdf = page.locator('#pdf-workspace .pdf-workbench')
  await expect(page).toHaveURL(/#pdf$/)
  await expect(fileTitle(page)).toHaveText('Imported.PDF')
  await expect(pdf).toBeVisible()
  await expect(saveStatus(page)).toHaveText('无未保存更改')

  const importedId = await evaluateWorkbench(page, ({ officeAPI }) => {
    const imported = officeAPI.getActivePdf()!
    imported.changePages({ type: 'insert', index: 1, id: 'shell-extra-page', width: 420, height: 280 })
    return imported.getId()
  })
  await expect(saveStatus(page)).toHaveText('未保存更改')
  const copy = page.waitForEvent('download')
  await fileAction(page, '下载 PDF 副本')
  expect((await copy).suggestedFilename()).toBe('Imported.PDF')
  await expect(saveStatus(page)).toHaveText('未保存更改')

  const saved = page.waitForEvent('download')
  await pdf.locator('.pdf-viewport').press('Control+s')
  const savedDownload = await saved
  const path = await savedDownload.path()
  expect(path).not.toBeNull()
  const savedBytes = await readFile(path!)
  expect(savedBytes.subarray(0, 5).toString()).toBe('%PDF-')
  await expect(saveStatus(page)).toHaveText('无未保存更改')
  const pages = await evaluateWorkbench(page, async ({ officeAPI }, bytes) => {
    const saved = await officeAPI.openPdf(new File([new Uint8Array(bytes)], 'Reopened.pdf', { type: 'application/pdf' }), { makeCurrent: false })
    try { return saved.getPages().map(({ width, height }) => [width, height]) }
    finally { officeAPI.closePdf(saved.getId()) }
  }, Array.from(savedBytes))
  expect(pages).toEqual([[360, 540], [420, 280]])

  await pdf.evaluate((element, bytes) => {
    const dataTransfer = new DataTransfer()
    dataTransfer.items.add(new File([new Uint8Array(bytes)], 'Dropped.pdf', { type: 'application/pdf' }))
    element.dispatchEvent(new DragEvent('drop', { dataTransfer, bubbles: true, cancelable: true }))
  }, seed)
  await expect(fileTitle(page)).toHaveText('Dropped.pdf')
  await chooseOpenPdf(page, 'Imported.PDF')
  await expect(fileTitle(page)).toHaveText('Imported.PDF')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()?.getId())).toBe(importedId)

  await fileAction(page, '新建 PDF')
  await expect(fileTitle(page)).toHaveText('未命名 PDF')
  await fileAction(page, '关闭 PDF')
  const confirm = page.getByRole('dialog', { name: '关闭 PDF', exact: true })
  await expect(confirm).toBeVisible()
  await confirm.getByRole('button', { name: '返回编辑', exact: true }).click()
  await expect(confirm).toBeHidden()
  await expect(fileTitle(page)).toHaveText('未命名 PDF')
  await fileAction(page, '关闭 PDF')
  await confirm.getByRole('button', { name: '关闭并放弃修改', exact: true }).click()
  await expect(confirm).toBeHidden()
  await expect(fileTitle(page)).toHaveText('Dropped.pdf')
  await fileAction(page, '关闭 PDF')
  await expect(fileTitle(page)).toHaveText('Imported.PDF')
  await fileAction(page, '关闭 PDF')

  await expect(page).toHaveURL(/#docs$/)
  await expect(docs).toHaveAttribute('data-test-original-host', 'docs')
  await expect(bridge).toBeFocused()
  await expect(saveStatus(page)).toHaveText('未保存更改')
  await bridge.pressSequentially(' remains editable')
  await workspaces(page).getByRole('tab', { name: '表格', exact: true }).click()
  await expect(sheets).toHaveAttribute('data-test-original-host', 'sheets')
  await expect(saveStatus(page)).toHaveText('未保存更改')
  const retained = await evaluateWorkbench(page, ({ officeAPI }) => ({
    cell: officeAPI.getActiveWorkbook()?.getActiveSheet()?.getRange('A1').getValue(),
    docs: officeAPI.getActiveDocument()?.getBodyData().body.dataStream.includes('Docs draft remains editable'),
    activePdf: officeAPI.getActivePdf(),
  }))
  expect(retained).toEqual({ cell: 'Sheets draft', docs: true, activePdf: null })
  expect(errors).toEqual([])
})
