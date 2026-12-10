import { expect, test, type Page } from '@playwright/test'
import { fileURLToPath } from 'node:url'
import { readFile } from 'node:fs/promises'

const sheetLayoutURL = '/@fs/' + fileURLToPath(new URL('../../packages/office-studio/src/rendering/spreadsheet/layout.ts', import.meta.url)).replace(/\\/gu, '/')
const sheetViewURL = '/@fs/' + fileURLToPath(new URL('../../packages/office-studio/src/services/excelViewAdapter.ts', import.meta.url)).replace(/\\/gu, '/')

type Runtime = typeof import('../../examples/workbench/src/runtime')
async function inspect(page: Page) {
  return page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI, studio } = await import(path) as Runtime
    const book = officeAPI.getActiveWorkbook()!, sheet = book.getActiveSheet()!, chart = sheet.getCharts()[0]!
    const history = studio.editor.history.units[book.id]!
    return { sheetId: sheet.id, type: sheet.getSheetType(), primaryId: sheet.getPrimaryChart()?.id,
      chart: chart.getInfo(), zoom: sheet.getZoom(), fit: studio.getWorksheetZoomToFit(book.id, sheet.id),
      undo: history.undo.length, redo: history.redo.length, sheetCount: book.getSheets().length }
  })
}
async function create(page: Page, report: boolean) {
  await page.goto('/')
  await expect(page.getByRole('grid', { name: '工作表画布' })).toBeVisible()
  await page.evaluate(async report => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    const book = officeAPI.createWorkbook({ id: 'chart-sheet-browser', name: '图表工作表' }), sheet = book.getActiveSheet()!
    sheet.getRange('A1:B3').setValues([['Category', 'Amount'], ['East', 7], ['West', 3]])
    const info = sheet.newChart('bar').setSource({ sheetId: sheet.id, range: { startRow: 0, endRow: 2, startCol: 0, endCol: 1 }, orientation: 'columns' }).setValueFields([1])
      .setTitle('Page chart').setAbsolutePosition(100, 100).setSize(480, 300).build()
    if (report) await book.insertChartSheet(info, { name: 'Report', index: 0 })
    else await sheet.insertChart(info)
  }, report)
  await expect(page.getByRole('button', { name: 'Page chart', exact: true })).toHaveAttribute('data-rendered', 'true')
}

test('page fitting and resize change only viewport state, with centered hit geometry and a preserved primary', async ({ page }, testInfo) => {
  await page.setViewportSize({ width: 1400, height: 900 }); await create(page, true)
  const author = await inspect(page)
  expect(author.type).toBe(3); expect(author.primaryId).toBe(author.chart.id); expect(author.fit).toBe(true)
  const bounds = async () => page.getByRole('button', { name: 'Page chart', exact: true }).evaluate(element => {
    const chart = element.closest<HTMLElement>('.chart-object')!, grid = document.querySelector<HTMLElement>('.canvas-scroll')!
    const frame = chart.getBoundingClientRect(), host = grid.getBoundingClientRect()
    return { x: frame.left - host.left, y: frame.top - host.top, width: frame.width, height: frame.height,
      availableWidth: grid.clientWidth, availableHeight: grid.clientHeight }
  })
  await expect.poll(async () => {
    const actual = await inspect(page), rect = await bounds()
    return Math.abs(actual.zoom - Math.min(rect.availableWidth / actual.chart.size.width, (rect.availableHeight - 8) / actual.chart.size.height))
  }).toBeLessThan(0.00001)
  await testInfo.attach('page-geometry.json', { contentType: 'application/json', body: Buffer.from(JSON.stringify({ model: await inspect(page), bounds: await bounds(), dom: await page.evaluate(() => {
    const names = ['.chart-object', '.chart-overlay', '.spreadsheet-canvas', '.canvas-scroll', '.canvas-surface', '.sheet-canvas-stack']
    return names.map(name => { const element = document.querySelector<HTMLElement>(name)!, rect = element.getBoundingClientRect(), style = getComputedStyle(element)
      return { name, x: rect.x, y: rect.y, width: rect.width, height: rect.height, clientWidth: element.clientWidth, clientHeight: element.clientHeight,
        transform: style.transform, left: style.left, top: style.top, borderLeft: style.borderLeftWidth, paddingLeft: style.paddingLeft } })
  }) })) })
  await expect.poll(async () => { const frame = await bounds(); return Math.abs(frame.x - (frame.availableWidth - frame.width) / 2) }).toBeLessThan(0.05)
  await expect.poll(async () => { const frame = await bounds(); return Math.abs(frame.y - (frame.availableHeight - frame.height) / 2) }).toBeLessThan(0.05)
  await page.setViewportSize({ width: 1000, height: 740 })
  await expect.poll(async () => (await inspect(page)).zoom).not.toBe(author.zoom)
  const resized = await inspect(page)
  expect(resized.chart).toEqual(author.chart); expect(resized.undo).toBe(author.undo)
  await page.getByRole('button', { name: 'Page chart', exact: true }).press('ArrowRight')
  expect((await inspect(page)).chart).toEqual(author.chart)
})

test('resize fitting respects a veto on the underlying worksheet zoom operation', async ({ page }) => {
  await page.setViewportSize({ width: 1400, height: 900 }); await create(page, true)
  const before = await inspect(page)
  await page.evaluate(async () => {
    const { studio } = await import(/* @vite-ignore */ ['/src', 'runtime.ts'].join('/')) as Runtime
    let refused = 0
    const listener = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id === 'sheet.operation.set-zoom-ratio') { event.cancel = true; refused++ }
    })
    Object.assign(window, { rejectedFit: () => refused, allowFit: () => listener.dispose() })
  })
  await page.setViewportSize({ width: 900, height: 650 })
  await expect.poll(() => page.evaluate(() => (window as Window & { rejectedFit(): number }).rejectedFit())).toBeGreaterThan(0)
  const rejected = await inspect(page)
  expect([rejected.zoom, rejected.fit, rejected.undo]).toEqual([before.zoom, true, before.undo])
  await page.evaluate(() => (window as Window & { allowFit(): void }).allowFit())
  await page.setViewportSize({ width: 1000, height: 720 })
  await expect.poll(async () => (await inspect(page)).zoom).not.toBe(before.zoom)
})

test('the Ant move dialog converts an existing chart in one history entry and undo restores its host', async ({ page }) => {
  await create(page, false)
  const before = await inspect(page)
  await page.getByRole('button', { name: 'Page chart', exact: true }).click()
  await page.getByRole('button', { name: '图表菜单', exact: true }).click()
  await page.getByRole('menuitem', { name: '移动图表', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '移动图表', exact: true })
  await expect(dialog).toBeVisible()
  await dialog.getByRole('combobox', { name: '目标类型', exact: true }).click()
  await page.locator('.ant-select-dropdown:visible').getByText('新图表工作表', { exact: true }).click()
  await dialog.getByRole('textbox', { name: /工作表名称/u }).fill('Report')
  await dialog.getByRole('button', { name: /^移\s*动$/u }).click()
  await expect(dialog).not.toBeVisible()
  await expect.poll(async () => (await inspect(page)).type).toBe(3)
  const converted = await inspect(page)
  expect(converted.chart.id).toBe(before.chart.id); expect(converted.chart.source.sheetId).toBe(before.sheetId)
  expect(converted.undo).toBe(before.undo + 1)
  await page.evaluate(async () => {
    const { officeAPI } = await import(/* @vite-ignore */ ['/src', 'runtime.ts'].join('/')) as Runtime as Runtime; await officeAPI.getActiveWorkbook()!.undo()
  })
  await expect.poll(async () => (await inspect(page)).type).toBe(0)
  expect((await inspect(page)).chart).toEqual(before.chart)
})

test('manual zoom disables fit and public save/reopen keeps the page and source grid', async ({ page }) => {
  await create(page, true)
  const result = await page.evaluate(async () => {
    const { officeAPI } = await import(/* @vite-ignore */ ['/src', 'runtime.ts'].join('/')) as Runtime as Runtime, book = officeAPI.getActiveWorkbook()!, report = book.getActiveSheet()!
    report.zoom(0.75)
    const saved = book.savePublicSnapshot(), reopened = officeAPI.createWorkbook({ ...saved, id: 'chart-sheet-reopened' })
    const page = reopened.getSheetByName('Report')!, chart = page.getPrimaryChart()!
    return { type: page.getSheetType(), zoom: page.getZoom(), primary: chart.isPrimary(), source: chart.getInfo().source.sheetId,
      sourceExists: !!reopened.getSheetBySheetId(chart.getInfo().source.sheetId!), fit: saved.sheets[report.id]?.zoomToFit }
  })
  expect(result).toMatchObject({ type: 3, zoom: 0.75, primary: true, sourceExists: true, fit: 0 })
})

test('the chart-sheet type Ribbon entry updates the fallback primary and keeps its source and page geometry', async ({ page }) => {
  await create(page, true)
  const before = await inspect(page)
  await page.getByTestId('workbench-ribbon').getByRole('tab', { name: '插入', exact: true }).click()
  const control = page.getByTestId('workbench-ribbon').getByRole('combobox', { name: '更改图表类型', exact: true })
  await control.click()
  await page.getByRole('option', { name: '折线图', exact: true }).click()
  await expect.poll(async () => (await inspect(page)).chart.type).toBe('line')
  const after = await inspect(page)
  expect(after.chart.id).toBe(before.chart.id); expect(after.chart.source).toEqual(before.chart.source)
  expect(after.chart.position).toEqual(before.chart.position); expect(after.chart.size).toEqual(before.chart.size)
  expect(after.undo).toBe(before.undo + 1)
})

test('real XLSX writer and parser reopen a native chart page and a fully selectable source merge', async ({ page }, testInfo) => {
  await create(page, true)
  const exported = await page.evaluate(async () => {
    const { officeAPI } = await import(/* @vite-ignore */ ['/src', 'runtime.ts'].join('/')) as Runtime as Runtime, book = officeAPI.getActiveWorkbook()!
    const primary = book.getActiveSheet()!.getPrimaryChart()!, source = book.getSheetBySheetId(primary.getInfo().source.sheetId!)!
    source.getRange('D5').setValue('Imported merge'); source.getRange('D5:F7').merge()
    const file = await officeAPI.exportSheetByUnitIdAsync(book.id)
    if (!file) throw new Error('Native XLSX export did not produce a file')
    return { sourceName: source.getSheetName(), bytes: Array.from(new Uint8Array(await file.arrayBuffer())), name: file.name }
  })
  const nativeInput = process.env.OFFICE_CHART_SHEET_NATIVE_INPUT
  const bytes = nativeInput ? await readFile(nativeInput) : Buffer.from(exported.bytes)
  if (nativeInput) testInfo.annotations.push({ type: 'independent-excel-save', description: nativeInput })
  expect(bytes.subarray(0, 4).toString('hex')).toBe('504b0304')
  await testInfo.attach('chart-sheet-and-merge.xlsx', { body: bytes, contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })
  const chooser = page.waitForEvent('filechooser')
  await page.getByRole('button', { name: '打开 Office 文件', exact: true }).click()
  await (await chooser).setFiles({ name: exported.name, mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer: bytes })
  await expect(page.locator('.workspace-task-strip')).toBeHidden()
  await page.getByRole('tab', { name: 'Report', exact: true }).click()
  await expect.poll(async () => (await inspect(page)).type).toBe(3)
  const reopened = await inspect(page)
  expect(reopened.primaryId).toBe(reopened.chart.id); expect(reopened.chart.title).toBe('Page chart')
  await page.getByRole('tab', { name: exported.sourceName, exact: true }).click()
  const range = await page.evaluate(async ({ layoutURL, viewURL }) => {
    const { studio } = await import(/* @vite-ignore */ ['/src', 'runtime.ts'].join('/')) as Runtime as Runtime
    const { SpreadsheetGeometry } = await import(layoutURL) as typeof import('../../packages/office-studio/src/rendering/spreadsheet/layout')
    const { toExcelWorkbookView } = await import(viewURL) as typeof import('../../packages/office-studio/src/services/excelViewAdapter')
    const book = studio.editor.workbook.model, view = toExcelWorkbookView(book)
    const sheet = view.sheets.find(item => item.id === book.activeSheetId)!
    const geometry = new SpreadsheetGeometry(sheet), grid = document.querySelector<HTMLElement>('[role="grid"][aria-label="工作表画布"]')!
    const viewport = { width: grid.clientWidth, height: grid.clientHeight, scrollLeft: 0, scrollTop: 0, zoom: studio.getWorksheetZoomRatio(book.id!, sheet.id) }
    return { member: geometry.cellRect(5, 4, viewport, false), merged: geometry.cellRect(4, 3, viewport) }
  }, { layoutURL: sheetLayoutURL, viewURL: sheetViewURL })
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true }), bounds = (await grid.boundingBox())!
  await page.mouse.click(bounds.x + range.member.x + range.member.width / 2, bounds.y + range.member.y + range.member.height / 2)
  await expect.poll(() => page.evaluate(async () => {
    const { studio } = await import(/* @vite-ignore */ ['/src', 'runtime.ts'].join('/')) as Runtime as Runtime
    return studio.getSelectionState()?.ranges.map(({ startRow, endRow, startColumn, endColumn }) => [startRow, endRow, startColumn, endColumn])
  })).toEqual([[4, 6, 3, 5]])
  await grid.press('F2')
  const editor = page.locator('.canvas-cell-input')
  await expect(editor.locator('input, textarea')).toHaveValue('Imported merge')
  const frame = (await editor.boundingBox())!
  expect(frame.width).toBeGreaterThanOrEqual(range.merged.width - 2)
  await editor.locator('input, textarea').press('Escape')
})
