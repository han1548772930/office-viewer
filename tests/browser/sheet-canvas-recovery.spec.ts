import { expect, test, type Page } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

const address = 'S47'
const original = 'Before device loss'
const edited = 'Draft retained after device loss'

declare global {
  interface Window {
    sheetCanvasProbe: { devices: GPUDevice[]; frozenLabel: { x: number; y: number } | null }
  }
}

function sheetState(page: Page) {
  return evaluateWorkbench(page, ({ officeAPI, studio }, reference) => {
    const book = officeAPI.getActiveWorkbook()!, sheet = book.getActiveSheet()!
    const history = studio.editor.history.units[book.getId()]
    return {
      value: sheet.getRange(reference).getValue(), selection: sheet.getActiveRange()?.getA1Notation(),
      frozen: [sheet.getFrozenRows(), sheet.getFrozenColumns()], version: studio.getWorkbookRevision(book.getId()),
      undo: history?.undo.length ?? 0, redo: history?.redo.length ?? 0,
    }
  }, address)
}

test.use({ deviceScaleFactor: 1.25 })

test('Sheets retains the scrolled edit through real WebGPU device loss and native XLSX reopen', async ({ page }, testInfo) => {
  const errors: string[] = []
  page.on('pageerror', error => errors.push(error.message))
  await page.addInitScript(() => {
    const probe = window.sheetCanvasProbe = { devices: [], frozenLabel: null } as Window['sheetCanvasProbe']
    if (typeof GPUAdapter !== 'undefined') {
      const requestDevice = GPUAdapter.prototype.requestDevice
      GPUAdapter.prototype.requestDevice = async function (...args) {
        const device = await requestDevice.apply(this, args)
        probe.devices.push(device)
        return device
      }
    }
    const fillText = CanvasRenderingContext2D.prototype.fillText
    CanvasRenderingContext2D.prototype.fillText = function (...args: Parameters<typeof fillText>) {
      // The retained grid is painted into an offscreen canvas, then copied to the surface.
      if (args[0] === 'Frozen label' && document.querySelector('.canvas-surface canvas[data-render-backend="canvas2d"]')) {
        probe.frozenLabel = { x: args[1], y: args[2] }
      }
      return fillText.apply(this, args)
    }
  })

  await page.goto('/')
  test.skip(!(await page.evaluate(() => Boolean(navigator.gpu))), 'This browser does not expose WebGPU')
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  const canvas = grid.locator('.canvas-surface canvas'), scroll = grid.locator('.canvas-scroll')
  await expect(canvas).toHaveAttribute('data-render-backend', 'webgpu')
  await evaluateWorkbench(page, ({ officeAPI, studio }, { reference, value }) => {
    const book = officeAPI.createWorkbook({ id: 'sheet-device-recovery', name: 'Sheet device recovery' })
    const sheet = book.getActiveSheet()!
    sheet.getRange('A1').setValue('Frozen label')
    sheet.getRange(reference).setValue(value)
    sheet.setFrozenRows(2).setFrozenColumns(2)
    studio.setWorksheetZoomRatio(book.getId(), sheet.getSheetId(), 1.15)
  }, { reference: address, value: original })
  const nameBox = page.getByRole('textbox', { name: '名称框', exact: true })
  await nameBox.fill(address)
  await nameBox.press('Enter')
  await expect(grid).toBeFocused()
  const scrollPosition = () => scroll.evaluate(element => ({ left: element.scrollLeft, top: element.scrollTop }))
  await expect.poll(async () => { const { left, top } = await scrollPosition(); return left > 0 && top > 0 }).toBe(true)
  await expect(canvas).toHaveAttribute('data-render-backend', 'webgpu')
  await grid.press('F2')
  const editor = grid.locator('.canvas-cell-input input')
  await expect(editor).toBeFocused()
  await expect(editor).toHaveValue(original)
  await editor.fill(edited)
  const before = await sheetState(page)
  expect(before).toMatchObject({ value: original, selection: address, frozen: [2, 2] })
  const origin = await scrollPosition()
  const oldCanvas = await canvas.elementHandle()
  const size = () => canvas.evaluate((element: HTMLCanvasElement) => [element.width, element.height])
  const backing = await size()
  const editorBounds = await editor.boundingBox()
  await page.evaluate(() => {
    const { devices } = window.sheetCanvasProbe
    if (!devices.length) throw new Error('The worksheet did not acquire a GPU device')
    for (const device of devices) device.destroy()
  })

  await expect(canvas).toHaveAttribute('data-render-backend', 'canvas2d')
  expect(await oldCanvas!.evaluate(element => element.isConnected)).toBe(false)
  expect(await size()).toEqual(backing)
  expect(await scrollPosition()).toEqual(origin)
  await expect.poll(() => page.evaluate(() => {
    const label = window.sheetCanvasProbe.frozenLabel
    return label && label.x > 0 && label.x < 150 && label.y > 0 && label.y < 75
  })).toBe(true)
  await expect(editor).toBeFocused()
  await expect(editor).toHaveValue(edited)
  expect(await editor.boundingBox()).toEqual(editorBounds)
  expect(await sheetState(page)).toEqual(before)

  await editor.press('Enter')
  await expect(grid).toBeFocused()
  await expect.poll(() => sheetState(page)).toMatchObject({ value: edited, undo: before.undo + 1, redo: 0 })
  await grid.press('Control+z')
  await expect.poll(() => sheetState(page)).toMatchObject({ value: original, undo: before.undo, redo: 1 })
  await grid.press('Control+y')
  await expect.poll(() => sheetState(page)).toMatchObject({ value: edited, undo: before.undo + 1, redo: 0 })

  const downloadPending = page.waitForEvent('download')
  await page.getByRole('button', { name: '保存 Office 文件', exact: true }).click()
  const download = await downloadPending
  expect(download.suggestedFilename()).toMatch(/\.xlsx$/i)
  const file = testInfo.outputPath(download.suggestedFilename())
  await download.saveAs(file)
  const chooserPending = page.waitForEvent('filechooser')
  await page.getByRole('button', { name: '打开 Office 文件', exact: true }).click()
  await (await chooserPending).setFiles(file)
  await expect(page.locator('.workspace-task-strip')).toBeHidden()
  await expect.poll(() => sheetState(page)).toMatchObject({ value: edited, frozen: [2, 2], undo: 0, redo: 0 })
  expect(errors).toEqual([])
})
