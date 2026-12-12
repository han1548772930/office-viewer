import { expect, test, type Page } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

const pixel = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='
async function openBatch(page: Page, names: boolean) {
  await page.goto('/')
  await expect(page.getByRole('grid', { name: '工作表画布' })).toBeVisible()
  await evaluateWorkbench(page, async ({ officeAPI, studio }, { source, names }) => {
    const book = officeAPI.createWorkbook({ id: 'sheet-image-save', name: '批量图片' })
    const unitId = studio.activeWorkbookId, sheetId = studio.getWorkbookModel(unitId)!.sheets[0]!.id
    if (names) book.getActiveSheet()!.getRange('B1:B2').setValues([['甲'], ['乙']])
    for (const row of [0, 1]) await studio.executeCommand('sheet.command.insert-cell-image', { unitId, sheetId, source, row, column: 0 })
    void studio.executeCommand('sheet.command.save-cell-images', { unitId, sheetId, showSaveDialog: true,
      ranges: [{ startRow: 0, endRow: 1, startCol: 0, endCol: 0 }] }).then(result => { document.body.dataset.sheetSaveResult = String(result) })
  }, { source: pixel, names })
  const modal = page.getByRole('dialog', { name: /批量保存图片/ })
  await expect(modal).toBeVisible()
  return modal
}

test('batch save retains the last naming part, allows dragging and dismisses stale filenames', async ({ page }) => {
  const modal = await openBatch(page, true)
  expect((await modal.boundingBox())!.width).toBeCloseTo(360, 0)
  const title = modal.locator('.image-save-title'), rect = (await title.boundingBox())!
  await page.mouse.move(rect.x + 14, rect.y + 8); await page.mouse.down(); await page.mouse.move(rect.x + 64, rect.y + 38); await page.mouse.up()
  expect((await title.boundingBox())!.x).toBeCloseTo(rect.x + 50, 0)
  const address = modal.getByRole('checkbox', { name: '单元格地址' }), column = modal.getByRole('checkbox', { name: '指定列的内容' })
  await address.click(); await expect(address).toBeChecked()
  await column.click(); await expect(modal.getByText('A1_甲.png')).toBeVisible()
  await address.click(); await column.click(); await expect(column).toBeChecked()
  await expect(modal.getByText('乙.png')).toBeVisible()
  await evaluateWorkbench(page, ({ officeAPI }) => { officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('B2').setValue('修订') })
  await expect(modal).toBeHidden()
  await expect(page.locator('body')).toHaveAttribute('data-sheet-save-result', 'false')
})

test('without a candidate column the address is fixed and cancel resolves the command', async ({ page }) => {
  const modal = await openBatch(page, false)
  await expect(modal.getByRole('checkbox', { name: '单元格地址' })).toBeDisabled()
  await expect(modal.getByRole('checkbox', { name: '指定列的内容' })).toHaveCount(0)
  await modal.getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(page.locator('body')).toHaveAttribute('data-sheet-save-result', 'false')
})

async function openFloatingImage(page: Page) {
  await page.goto('/')
  await expect(page.getByRole('grid', { name: '工作表画布' })).toBeVisible()
  const target = await evaluateWorkbench(page, async ({ officeAPI, studio }, source) => {
    officeAPI.createWorkbook({ id: 'image-properties', name: '图片属性' })
    const unitId = studio.activeWorkbookId, sheetId = studio.getWorkbookModel(unitId)!.sheets[0]!.id
    await studio.executeCommand('sheet.command.insert-float-image', { unitId, sheetId, source, row: 1, column: 1 })
    const imageId = studio.getWorkbookModel(unitId)!.sheets[0]!.images![0]!.id
    return { unitId, sheetId, imageId }
  }, pixel)
  const open = () => evaluateWorkbench(page, ({ studio }, params) => studio.executeCommand('sheet.operation.open-sheet-image-editor', params), target)
  const read = () => evaluateWorkbench(page, ({ studio }, { unitId }) => ({ revision: studio.getWorkbookRevision(unitId),
    opacity: studio.getWorkbookModel(unitId)!.sheets[0]!.images![0]!.opacity }), target)
  const modal = page.getByRole('dialog', { name: '图片属性' })
  await open(); await expect(modal).toBeVisible()
  return { modal, read, open }
}

test('changing transparency stays local until Apply and one undo restores the model', async ({ page }) => {
  const { modal, read, open } = await openFloatingImage(page), initial = await read()
  const field = modal.getByLabel('图片透明度百分比'), slider = modal.getByRole('slider', { name: '图片透明度' })
  await field.fill('64.6 %'); await field.press('Enter'); await expect(field).toHaveValue('65%')
  await slider.press('PageDown'); await expect(field).toHaveValue('55%')
  await slider.press('End'); await expect(field).toHaveValue('100%')
  await field.fill('not a number'); await field.press('Enter'); await expect(field).toHaveValue('100%')
  expect(await read()).toEqual(initial)
  await modal.getByRole('button', { name: /^取\s*消$/ }).click(); await expect(modal).toBeHidden()
  expect(await read()).toEqual(initial)
  await open(); await field.fill('65'); await field.press('Enter')
  await modal.getByRole('button', { name: /^应\s*用$/ }).click(); await expect(modal).toBeHidden()
  await expect.poll(read).toEqual({ opacity: 0.35, revision: initial.revision + 1 })
  await evaluateWorkbench(page, ({ officeAPI }) => { officeAPI.getActiveWorkbook()!.undo() })
  await expect.poll(async () => (await read()).opacity).toBe(initial.opacity)
})

test('an unrelated edit invalidates an open image draft', async ({ page }) => {
  const { modal, read } = await openFloatingImage(page), initial = await read()
  await modal.getByLabel('图片透明度百分比').fill('80%')
  await evaluateWorkbench(page, ({ officeAPI }) => { officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('K5').setValue('later') })
  await expect(modal).toBeHidden(); expect((await read()).opacity).toBe(initial.opacity)
})

test('multi-image properties change anchors together without updating title, crop or the unrelated image', async ({ page }) => {
  await page.goto('/')
  await expect(page.getByRole('grid', { name: '工作表画布' })).toBeVisible()
  const initial = await evaluateWorkbench(page, async ({ studio, officeAPI }, source) => {
    officeAPI.createWorkbook({ id: 'image-anchors', name: '图片锚点' })
    const unitId = studio.activeWorkbookId, sheetId = studio.getWorkbookModel(unitId)!.sheets[0]!.id
    for (const row of [1, 4, 7]) await studio.executeCommand('sheet.command.insert-float-image', { unitId, sheetId, source, row, column: 1 })
    const images = studio.getWorkbookModel(unitId)!.sheets[0]!.images!, imageIds = [images[1]!.id, images[0]!.id]
    const revision = studio.getWorkbookRevision(unitId)
    await studio.executeCommand('sheet.operation.open-sheet-image-editor', { unitId, sheetId, imageId: imageIds[1], imageIds })
    return { unitId, images, revision }
  }, pixel)
  const modal = page.getByRole('dialog', { name: '图片属性' })
  await expect(modal.getByLabel('图片标题')).toHaveCount(0)
  await expect(modal.getByRole('radio')).toHaveCount(3)
  await modal.getByRole('radio', { name: '与单元格一起移动和调整大小' }).check()
  await modal.getByRole('button', { name: /^应\s*用$/ }).click(); await expect(modal).toBeHidden()
  const read = () => evaluateWorkbench(page, ({ studio }, unitId) => ({ images: studio.getWorkbookModel(unitId)!.sheets[0]!.images!,
    revision: studio.getWorkbookRevision(unitId) }), initial.unitId)
  const result = await read()
  expect(result.revision).toBe(initial.revision + 1)
  expect(result.images[2]).toEqual(initial.images[2])
  for (const i of [0, 1]) {
    expect(result.images[i]!.anchorType).toBe('1'); expect(result.images[i]!.endAnchor).toBeDefined()
    expect(result.images[i]!.title).toEqual(initial.images[i]!.title); expect(result.images[i]!.crop).toEqual(initial.images[i]!.crop)
  }
  await evaluateWorkbench(page, ({ officeAPI }) => { officeAPI.getActiveWorkbook()!.undo() })
  await expect.poll(async () => (await read()).images).toEqual(initial.images)
})
