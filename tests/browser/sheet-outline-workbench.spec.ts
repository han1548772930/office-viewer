import { expect, test } from '@playwright/test'

test('row grouping collapses, expands, undoes and redoes through the workbook model', async ({ page }) => {
  await page.goto('/')
  const grid = page.getByRole('grid', { name: '工作表画布' })
  await expect(grid).toBeVisible()

  await page.evaluate(async () => {
    const runtimePath = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { studio } = await import(runtimePath)
    const workbookId = studio.activeWorkbookId
    const workbook = studio.getWorkbookModel(workbookId)!
    studio.executeCommandSync('sheet.command.change-outline', {
      unitId: workbookId,
      sheetId: workbook.activeSheetId,
      action: { kind: 'group', axis: 'row', start: 1, end: 3 },
    })
  })

  const readOutline = () => page.evaluate(async () => {
    const runtimePath = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { studio } = await import(runtimePath)
    const workbook = studio.getWorkbookModel(studio.activeWorkbookId)
    return workbook?.sheets.find(sheet => sheet.id === workbook.activeSheetId)?.outline?.groups ?? []
  })
  await expect.poll(async () => readOutline()).toMatchObject([{ axis: 'row', start: 1, end: 3, collapsed: false }])
  await grid.getByRole('button', { name: '行分组折叠' }).click()
  await expect.poll(async () => readOutline()).toMatchObject([{ axis: 'row', start: 1, end: 3, collapsed: true }])

  await page.keyboard.press('Control+z')
  await expect.poll(async () => readOutline()).toMatchObject([{ axis: 'row', start: 1, end: 3, collapsed: false }])
  await page.keyboard.press('Control+y')
  await expect.poll(async () => readOutline()).toMatchObject([{ axis: 'row', start: 1, end: 3, collapsed: true }])
})

test('the outline line selects full details and a repeated level press unfolds nested groups', async ({ page }) => {
  await page.goto('/')
  const grid = page.getByRole('grid', { name: '工作表画布' })
  await expect(grid).toBeVisible()
  const read = (setup = false) => page.evaluate(async setup => {
    const path = performance.getEntriesByType('resource').find(entry => new URL(entry.name).pathname === '/src/runtime.ts')?.name ?? '/src/runtime.ts'
    const { studio } = await import(path), unitId = studio.activeWorkbookId, sheetId = studio.getWorkbookModel(unitId).activeSheetId
    if (setup) for (const [start, end] of [[1, 8], [3, 5]]) studio.executeCommandSync('sheet.command.change-outline', {
      unitId, sheetId, action: { kind: 'group', axis: 'row', start, end },
    })
    const sheet = studio.getWorkbookModel(unitId).sheets.find((item: { id: string }) => item.id === sheetId)
    return { ranges: studio.getSelectionState(unitId, sheetId)?.ranges, last: sheet.columnCount - 1,
      revision: studio.getWorkbookRevision(unitId), collapsed: sheet.outline.groups.filter((group: { collapsed: boolean }) => group.collapsed).length }
  }, setup)
  const original = await read(true)
  const levels = grid.locator('.outline-level')
  await expect(levels).toHaveCount(2)
  const control = await grid.getByRole('button', { name: '行大纲级别 1' }).boundingBox()
  const toggle = await grid.locator('.outline-toggle').first().boundingBox()
  await page.mouse.click(control!.x + 7, toggle!.y - 15)
  await expect.poll(async () => (await read()).ranges).toMatchObject([{ startRow: 1, endRow: 8, startColumn: 0, endColumn: original.last }])
  expect((await read()).revision).toBe(original.revision)
  await levels.nth(1).click(); await expect.poll(async () => (await read()).collapsed).toBe(1)
  await levels.nth(1).click(); await expect.poll(async () => (await read()).collapsed).toBe(0)
  await grid.focus(); await page.keyboard.press('Control+z'); await expect.poll(async () => (await read()).collapsed).toBe(1)
})
