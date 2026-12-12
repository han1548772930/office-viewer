import { expect, test } from '@playwright/test'

test('reviewing a move reveals either live rectangle and a row revision retains its entire axis', async ({ page }) => {
  await page.goto('/')
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  await expect(grid).toBeVisible()
  const run = (action: 'create' | 'open' | 'read') => page.evaluate(async action => {
    const path = performance.getEntriesByType('resource').find(entry => new URL(entry.name).pathname === '/src/runtime.ts')?.name ?? '/src/runtime.ts'
    const { studio } = await import(path)
    const unitId = 'review-navigation'
    if (action === 'create') {
      const model = JSON.parse(JSON.stringify(studio.getWorkbookModel(studio.activeWorkbookId)))
      const sheet = model.sheets[0]
      model.id = unitId
      model.activeSheetId = sheet.id = 'source'
      sheet.name = '来源表'
      sheet.rowCount = 1000
      sheet.columnCount = 64
      sheet.cells = {}
      sheet.mergedRanges = []
      model.sheets = [sheet, { ...structuredClone(sheet), name: '目标表', id: 'destination' }]
      model.metadata = { nativeWorkbookRevisions: { version: 1, sheets: [{ sheetKey: 'source', nativeId: 1 }, { sheetKey: 'destination', nativeId: 2 }], entries: [
        { logId: 'log', revisionId: 1, nativeSheetId: 2, kind: 'rm', author: 'Editor', dateTime: '', address: 'C201:E204', canReject: false,
          cellMove: { locationsCurrent: true, sourceNativeSheetId: 1, sourceAddress: 'B2:D5', source: { startRow: 1, endRow: 4, startCol: 1, endCol: 3 },
            destination: { startRow: 200, endRow: 203, startCol: 2, endCol: 4 } } },
        { logId: 'log', revisionId: 2, nativeSheetId: 1, kind: 'rrc', author: 'Editor', dateTime: '', canReject: false,
          rowColumn: { action: 'insertRow', start: 20, end: 22 } },
        { logId: 'log', revisionId: 3, nativeSheetId: 1, kind: 'rcc', author: 'Editor', dateTime: '', canReject: false,
          cellStyles: { before: 1, after: 2 }, currentAddress: null, address: 'A5' },
      ], restoredStyles: { 1: { numberFormat: '0.000' }, 2: { numberFormat: '0.0%' } } } }
      studio.createWorkbook(model)
    }
    if (action === 'open') studio.executeCommandSync('sheet.operation.open-workbook-revisions', { unitId })
    const id = studio.getWorkbookModel(unitId).activeSheetId
    return { id, ranges: studio.getSelectionState(unitId, id)?.ranges, history: studio.editor.history.units[unitId]?.undo.length ?? 0 }
  }, action)
  const initial = await run('create')
  const dialog = page.getByRole('dialog', { name: '工作簿修订' })
  for (const [name, id, startRow, endRow, startColumn, endColumn] of [
    ['定位目标', 'destination', 200, 203, 2, 4], ['定位来源', 'source', 1, 4, 1, 3], ['定位', 'source', 20, 22, 0, 63],
  ] as const) {
    await run('open')
    const change = dialog.locator('.revision-style').filter({ hasText: '数字格式' })
    await expect(change).toContainText('0.000')
    await expect(change).toContainText('0.0%')
    await dialog.getByRole('button', { name, exact: true }).click()
    await expect(dialog).toBeHidden()
    await expect(grid).toBeFocused()
    await expect.poll(() => run('read')).toMatchObject({ id, ranges: [{ startRow, endRow, startColumn, endColumn }], history: initial.history })
  }
})
