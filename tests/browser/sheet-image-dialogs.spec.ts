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
  await expect.poll(async () => (await modal.boundingBox())?.width).toBeCloseTo(360, 0)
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

test('transparency commits on release, Cancel keeps committed values and Undo restores each step', async ({ page }) => {
  const { modal, read, open } = await openFloatingImage(page), initial = await read()
  const field = modal.getByLabel('图片透明度百分比'), slider = modal.getByRole('slider', { name: '图片透明度' })
  await modal.getByLabel('图片标题').fill('uncommitted title')
  await field.fill('64.6 %'); await field.press('Enter'); await expect(field).toHaveValue('65%')
  await expect.poll(read).toEqual({ opacity: 0.35, revision: initial.revision + 1 })
  await expect(modal.getByLabel('图片标题')).toHaveValue('uncommitted title')
  await slider.press('PageDown'); await expect(field).toHaveValue('55%')
  await expect.poll(read).toEqual({ opacity: 0.45, revision: initial.revision + 2 })
  await slider.press('End'); await expect(field).toHaveValue('100%')
  await expect.poll(read).toEqual({ opacity: 0, revision: initial.revision + 3 })
  await field.fill('not a number'); await field.press('Enter'); await expect(field).toHaveValue('100%')
  await modal.getByRole('button', { name: /^取\s*消$/ }).click(); await expect(modal).toBeHidden()
  expect(await read()).toEqual({ opacity: 0, revision: initial.revision + 3 })
  for (const opacity of [0.45, 0.35, initial.opacity]) {
    await evaluateWorkbench(page, ({ officeAPI }) => { officeAPI.getActiveWorkbook()!.undo() })
    await expect.poll(async () => (await read()).opacity).toBe(opacity)
  }
  await open(); await expect(modal.getByLabel('图片标题')).not.toHaveValue('uncommitted title')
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

test('selected cell image previews via its real painted bounds, zooms and restores grid focus without history', async ({ page }) => {
  await page.goto('/')
  const grid = page.getByRole('grid', { name: '工作表画布' })
  await expect(grid).toBeVisible()
  const before = await evaluateWorkbench(page, async ({ officeAPI, studio }, source) => {
    officeAPI.createWorkbook({ id: 'cell-image-gallery', name: '图片预览' })
    const unitId = studio.activeWorkbookId, sheetId = studio.getWorkbookModel(unitId)!.sheets[0]!.id
    await studio.executeCommand('sheet.command.insert-cell-image', { unitId, sheetId, source, row: 0, column: 0 })
    return studio.getWorkbookRevision(unitId)
  }, pixel)
  const rect = (await grid.boundingBox())!
  await expect.poll(async () => {
    for (let x = 60; x <= 112; x += 4) {
      await page.mouse.move(rect.x + x, rect.y + 37)
      if (await grid.evaluate(node => node.style.cursor === 'zoom-in')) return true
    }
    return false
  }).toBe(true)
  await page.mouse.down(); await page.mouse.up()
  const gallery = page.locator('.sheet-gallery')
  await expect(gallery).toBeVisible(); await expect(gallery.getByRole('img')).toBeVisible()
  const reset = gallery.getByRole('button', { name: '还原缩放' })
  await expect(reset).toBeDisabled(); await gallery.getByRole('button', { name: '放大' }).click()
  await expect(reset).toBeEnabled(); await reset.click(); await expect(reset).toBeDisabled()
  await page.mouse.wheel(0, 800); await expect(gallery.getByRole('button', { name: '缩小' })).toBeDisabled()
  await page.keyboard.press('Escape'); await expect(gallery).toBeHidden(); await expect(grid).toBeFocused()
  expect(await evaluateWorkbench(page, ({ studio }) => studio.getWorkbookRevision(studio.activeWorkbookId))).toEqual(before)
  await grid.dblclick({ position: { x: 48, y: 37 } }); await expect(gallery).toBeVisible()
  await evaluateWorkbench(page, ({ officeAPI }) => { officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('D4').setValue('new revision') })
  await expect(gallery).toBeHidden()
})

test('floating picture pixel fields also edit cell anchored pictures, with constrained dimensions and rotation', async ({ page }) => {
  const { modal, open, read } = await openFloatingImage(page)
  const initial = await read()
  await modal.getByLabel('图片标题').fill('draft only')
  const field = async (label: string, input: string) => {
    const editor = modal.getByRole('spinbutton', { name: label })
    const before = await read()
    await editor.fill(input); await editor.press('Tab')
    await expect.poll(async () => (await read()).revision).toBe(before.revision + 1)
  }
  await field('图片宽度', '80'); await field('图片水平位置', '150.5'); await field('图片垂直位置', '80.5')
  await field('图片旋转角度', '90')
  expect((await read()).revision).toBe(initial.revision + 4)
  await expect(modal.getByLabel('图片标题')).toHaveValue('draft only')
  await modal.getByRole('button', { name: /^取\s*消$/ }).click(); await expect(modal).toBeHidden()
  await open()
  await expect(modal.getByLabel('图片标题')).not.toHaveValue('draft only')
  await expect(modal.getByLabel('图片旋转角度')).toHaveValue(/^90(?:\.0)?$/)
  for (const [label, value] of [['图片水平位置', '150.5'], ['图片垂直位置', '80.5']] as const) {
    await expect(modal.getByRole('spinbutton', { name: label })).toHaveValue(value)
  }
  await modal.getByRole('button', { name: /^取\s*消$/ }).click()
})

async function openCropPreview(page: Page) {
  const { modal } = await openFloatingImage(page)
  await modal.getByRole('button', { name: /^取\s*消$/ }).click(); await expect(modal).toBeHidden()
  const target = await evaluateWorkbench(page, async ({ studio }) => {
    const unitId = studio.activeWorkbookId, sheet = studio.getWorkbookModel(unitId)!.sheets[0]!
    const params = { unitId, sheetId: sheet.id, imageId: sheet.images![0]!.id }
    await studio.executeCommand('sheet.command.set-sheet-image', { ...params,
      patch: { placement: { kind: '2', bounds: { left: 140, top: 110, width: 101, height: 70 } } } })
    return params
  })
  const read = () => evaluateWorkbench(page, ({ studio }, params) => ({ revision: studio.getWorkbookRevision(params.unitId),
    image: studio.getWorkbookModel(params.unitId)!.sheets[0]!.images![0]! }), target)
  const initial = await read()
  expect(await evaluateWorkbench(page, ({ studio }, params) => studio.executeCommand('sheet.operation.Auto-image-crop', { ...params, cropType: '2' }), target)).toBe(true)
  const grid = page.getByRole('grid', { name: '工作表画布' }), trigger = page.getByRole('button', { name: '裁剪图片' })
  await expect(grid).toBeFocused(); await expect(trigger).toHaveText('16:9')
  return { grid, trigger, target, read, initial }
}

test('preset switch saves the preceding window and Escape reverts only the new window', async ({ page }) => {
  const { grid, trigger, read, initial } = await openCropPreview(page)
  expect(await read()).toEqual(initial)
  await trigger.click(); await page.getByRole('menuitem', { name: '9:16', exact: true }).click()
  await expect(trigger).toHaveText('9:16'); await expect(grid).toBeFocused()
  const saved = await read()
  expect(saved.revision).toBe(initial.revision + 1); expect(saved.image.crop?.top).toBeCloseTo(6.6)
  await page.keyboard.press('Escape'); await expect(page.getByRole('button', { name: '完成裁剪' })).toBeHidden()
  expect(await read()).toEqual(saved)
  await evaluateWorkbench(page, ({ officeAPI }) => { officeAPI.getActiveWorkbook()!.undo() })
  await expect.poll(async () => (await read()).image).toEqual(initial.image)
})

test('a stale close cannot discard another picture and Enter applies a single crop', async ({ page }) => {
  const { target, grid, read, initial } = await openCropPreview(page)
  expect(await evaluateWorkbench(page, ({ studio }, params) => studio.executeCommand('sheet.operation.close-image-crop',
    { ...params, imageId: 'different-image', isCancel: true }), target)).toBe(false)
  await expect(grid).toBeFocused(); await expect(page.getByRole('button', { name: '完成裁剪' })).toBeVisible()
  await page.keyboard.press('Enter'); await expect.poll(async () => (await read()).revision).toBe(initial.revision + 1)
  expect((await read()).image.crop?.bottom).toBeCloseTo(6.6)
})

test('single picture popup flips and resets a cropped picture with separate undo steps', async ({ page }) => {
  const { read, initial } = await openCropPreview(page)
  await page.keyboard.press('Enter')
  await expect.poll(async () => (await read()).revision).toBe(initial.revision + 1)
  const popup = page.getByRole('button', { name: '图片操作', exact: true })
  await popup.click()
  const items = page.getByRole('menuitem')
  await expect(items.nth(0)).toHaveText('编辑'); await expect(items.nth(2)).toHaveText('裁剪')
  await page.getByRole('menuitem', { name: '水平翻转' }).click()
  await expect.poll(async () => (await read()).image.flipX).toBe(true)
  const flipped = await read()
  await popup.click(); await page.getByRole('menuitem', { name: '重置大小' }).click()
  await expect.poll(async () => (await read()).revision).toBe(flipped.revision + 1)
  const { image } = await read()
  expect(image.size).toEqual({ width: image.resource.width, height: image.resource.height })
  expect(image.flipX).toBe(true); expect(image.crop).toBeUndefined(); expect(image.rotation).toBe(0)
  await evaluateWorkbench(page, ({ officeAPI }) => { officeAPI.getActiveWorkbook()!.undo() })
  await expect.poll(async () => (await read()).image).toEqual(flipped.image)
})

async function openImagePair(page: Page) {
  await page.goto('/')
  await expect(page.getByRole('grid', { name: '工作表画布' })).toBeVisible()
  const initial = await evaluateWorkbench(page, async ({ studio, officeAPI }, source) => {
    officeAPI.createWorkbook({ id: 'image-panel-order', name: '图片排列' })
    const unitId = studio.activeWorkbookId, sheetId = studio.getWorkbookModel(unitId)!.sheets[0]!.id
    for (const column of [1, 4, 7]) await studio.executeCommand('sheet.command.insert-float-image', { unitId, sheetId, source, row: column, column })
    const images = studio.getWorkbookModel(unitId)!.sheets[0]!.images!, imageIds = [images[1]!.id, images[0]!.id]
    const revision = studio.getWorkbookRevision(unitId)
    await studio.executeCommand('sheet.operation.open-sheet-image-editor', { unitId, sheetId, imageId: imageIds[1], imageIds })
    return { unitId, images, revision }
  }, pixel)
  const read = () => evaluateWorkbench(page, ({ studio }, unitId) => ({ images: studio.getWorkbookModel(unitId)!.sheets[0]!.images!,
    revision: studio.getWorkbookRevision(unitId) }), initial.unitId)
  const modal = page.getByRole('dialog', { name: '图片属性' })
  await expect(modal).toBeVisible()
  const opacity = modal.getByLabel('图片透明度百分比')
  await opacity.fill('65%'); await opacity.press('Tab')
  await expect.poll(async () => (await read()).revision).toBe(initial.revision + 1)
  return { initial, read, modal, opacity }
}

test('live properties align, anchor both and change only the leading selected picture opacity', async ({ page }) => {
  const { initial, read, modal } = await openImagePair(page)
  await expect(modal.getByLabel('图片宽度')).toHaveCount(0)
  await modal.getByText('选择对齐方式', { exact: true }).click()
  await page.locator('.ant-select-dropdown:visible').getByText('左对齐', { exact: true }).click()
  await modal.getByRole('radio', { name: '与单元格一起移动和调整大小' }).check()
  await modal.getByRole('button', { name: /^应\s*用$/ }).click(); await expect(modal).toBeHidden()
  const result = await read()
  expect(result.revision).toBe(initial.revision + 3)
  expect(result.images[1]!.opacity).toBeCloseTo(0.35); expect(result.images[0]!.opacity).toEqual(initial.images[0]!.opacity)
  expect(result.images[1]!.anchor.column).toBe(initial.images[0]!.anchor.column)
  expect(result.images[1]!.anchor.row).toBe(initial.images[1]!.anchor.row)
  expect(result.images.slice(0, 2).every(image => image.anchorType === '1')).toBe(true)
  expect(result.images[2]).toEqual(initial.images[2])
  for (let i = 0; i < 3; i++) await evaluateWorkbench(page, ({ officeAPI }) => { officeAPI.getActiveWorkbook()!.undo() })
  await expect.poll(async () => (await read()).images).toEqual(initial.images)
})

test('arranging after a transparency commit keeps both changes after Cancel', async ({ page }) => {
  const { initial, read, modal, opacity } = await openImagePair(page)
  await modal.getByRole('button', { name: '置于顶层' }).click()
  await expect.poll(async () => (await read()).revision).toBe(initial.revision + 2)
  await expect(modal).toBeVisible(); await expect(opacity).toHaveValue('65%')
  await modal.getByRole('button', { name: /^取\s*消$/ }).click(); await expect(modal).toBeHidden()
  const final = await read()
  expect(final.revision).toEqual(initial.revision + 2)
  for (const image of initial.images) expect(final.images.find(item => item.id === image.id)?.opacity).toBe(image.id === initial.images[1]!.id ? 0.35 : image.opacity)
  for (let i = 0; i < 2; i++) await evaluateWorkbench(page, ({ officeAPI }) => { officeAPI.getActiveWorkbook()!.undo() })
  await expect.poll(async () => (await read()).images).toEqual(initial.images)
})

test('switching preset via public command closes once and keeps the new crop open until canceled', async ({ page }) => {
  const { target, read, initial, grid, trigger } = await openCropPreview(page)
  const changed = await evaluateWorkbench(page, ({ studio }, params) => studio.executeCommand('sheet.operation.Auto-image-crop',
    { ...params, cropType: '1' }), target)
  expect(changed).toBe(true); await expect(grid).toBeFocused()
  await expect(trigger).toHaveText('1:1')
  await expect(page.getByRole('button', { name: '完成裁剪' })).toBeVisible()
  const saved = await read()
  expect(saved.revision).toBe(initial.revision + 1); expect(saved.image.crop?.top).toBeCloseTo(6.6)
  await page.keyboard.press('Escape'); await expect(page.getByRole('button', { name: '完成裁剪' })).toBeHidden()
  expect(await read()).toEqual(saved)
})

for (const reason of ['cancel', 'edit'] as const) test('a pending preset cannot reopen after a synchronous ' + reason, async ({ page }) => {
  const { target, read, initial } = await openCropPreview(page)
  const switched = await evaluateWorkbench(page, ({ studio, officeAPI }, { target, reason }) => {
    const accepted = studio.executeCommandSync('sheet.operation.Auto-image-crop', { ...target, cropType: '1' })
    if (reason === 'cancel') studio.executeCommandSync('sheet.operation.close-image-crop', { ...target, isCancel: true })
    else officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('A1').setValue('new content')
    return accepted
  }, { target, reason })
  expect(switched).toBe(true)
  await expect(page.getByRole('button', { name: '完成裁剪' })).toBeHidden()
  const saved = await read()
  expect(saved.revision).toBe(initial.revision + (reason === 'edit' ? 2 : 1))
  expect(saved.image.crop?.top).toBeCloseTo(6.6)
})
