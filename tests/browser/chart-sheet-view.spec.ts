import { expect, test, type Page } from '@playwright/test'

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

test('page fitting and resize change only viewport state, with centered hit geometry and a preserved primary', async ({ page }) => {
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
  const first = await bounds()
  expect(first.x).toBeCloseTo((first.availableWidth - first.width) / 2, 1)
  expect(first.y).toBeCloseTo((first.availableHeight - first.height) / 2, 1)
  await page.setViewportSize({ width: 1000, height: 740 })
  await expect.poll(async () => (await inspect(page)).zoom).not.toBe(author.zoom)
  const resized = await inspect(page)
  expect(resized.chart).toEqual(author.chart); expect(resized.undo).toBe(author.undo)
  await page.getByRole('button', { name: 'Page chart', exact: true }).press('ArrowRight')
  expect((await inspect(page)).chart).toEqual(author.chart)
})

test('the Ant move dialog converts an existing chart in one history entry and undo restores its host', async ({ page }) => {
  await create(page, false)
  const before = await inspect(page)
  await page.getByRole('button', { name: 'Page chart', exact: true }).click()
  await page.getByRole('button', { name: '图表菜单', exact: true }).click()
  await page.getByRole('menuitem', { name: '移动图表', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '移动图表', exact: true })
  await expect(dialog).toBeVisible()
  await dialog.getByRole('textbox', { name: '工作表名称', exact: true }).fill('Report')
  await dialog.getByRole('button', { name: '移动', exact: true }).click()
  await expect(dialog).not.toBeVisible()
  await expect.poll(async () => (await inspect(page)).type).toBe(3)
  const converted = await inspect(page)
  expect(converted.chart.id).toBe(before.chart.id); expect(converted.chart.source.sheetId).toBe(before.sheetId)
  expect(converted.undo).toBe(before.undo + 1)
  await page.evaluate(async () => {
    const { officeAPI } = await import('/src/runtime.ts') as Runtime; await officeAPI.getActiveWorkbook()!.undo()
  })
  await expect.poll(async () => (await inspect(page)).type).toBe(0)
  expect((await inspect(page)).chart).toEqual(before.chart)
})

test('manual zoom disables fit and public save/reopen keeps the page and source grid', async ({ page }) => {
  await create(page, true)
  const result = await page.evaluate(async () => {
    const { officeAPI } = await import('/src/runtime.ts') as Runtime, book = officeAPI.getActiveWorkbook()!, report = book.getActiveSheet()!
    report.zoom(0.75)
    const saved = book.save(), reopened = officeAPI.createWorkbook({ ...saved, id: 'chart-sheet-reopened' })
    const page = reopened.getSheetByName('Report')!, chart = page.getPrimaryChart()!
    return { type: page.getSheetType(), zoom: page.getZoom(), primary: chart.isPrimary(), source: chart.getInfo().source.sheetId,
      sourceExists: !!reopened.getSheetBySheetId(chart.getInfo().source.sheetId!), fit: saved.sheets[report.id]?.zoomToFit }
  })
  expect(result).toMatchObject({ type: 3, zoom: 0.75, primary: true, sourceExists: true, fit: 0 })
})
