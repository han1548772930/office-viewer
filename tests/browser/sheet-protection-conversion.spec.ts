import { expect, test } from '@playwright/test'

test('protection detail converts a range to the whole worksheet and back with one history entry per change', async ({ page }) => {
  await page.goto('/')
  await expect(page.getByRole('grid', { name: '工作表画布', exact: true })).toBeVisible()
  const state = (create = false) => page.evaluate(async create => {
    const path = performance.getEntriesByType('resource').find(entry => new URL(entry.name).pathname === '/src/runtime.ts')?.name ?? '/src/runtime.ts'
    const { studio } = await import(path), unitId = 'protection-conversion'
    if (create) {
      const book = JSON.parse(JSON.stringify(studio.getWorkbookModel(studio.activeWorkbookId)))
      book.id = unitId
      book.activeSheetId = 'target'
      book.sheets = [{ ...book.sheets[0], id: 'target', name: 'Target', rowCount: 50, columnCount: 12,
        rangeProtectionRules: [{ id: 'first', permissionId: 'initial', ownerUserId: studio.currentUserId, description: 'Budget',
          editState: 'designedUserCanEdit', viewState: 'othersCanView', allowedUserIds: ['alpha'],
          ranges: [{ startRow: 0, startCol: 0, endRow: 0, endCol: 0 }] }] }]
      studio.createWorkbook(book)
    }
    const sheet = studio.getWorkbookModel(unitId).sheets[0], whole = sheet.worksheetProtection
    return { whole: !!whole, ranges: sheet.rangeProtectionRules?.[0]?.ranges ?? [],
      members: (whole ?? sheet.rangeProtectionRules?.[0])?.allowedUserIds, depth: studio.editor.history.units[unitId]?.undo.length ?? 0 }
  }, create)
  const { depth } = await state(true)
  await expect(page.getByRole('tab', { name: 'Target', exact: true })).toHaveAttribute('aria-selected', 'true')
  expect(await page.evaluate(async () => {
    const path = '/src/runtime.ts'
    const { studio } = await import(path)
    return studio.executeCommandSync('sheet.command.view-sheet-permission-from-sheet-bar', { unitId: 'protection-conversion', sheetId: 'target' })
  })).toBe(true)
  const entry = page.locator('.protection-list').getByText('Budget')
  await entry.click()
  await page.getByLabel('保护应用区域').fill('A1:L50')
  await page.getByRole('button', { name: '保存规则' }).click()
  await expect.poll(() => state()).toEqual({ whole: true, ranges: [], members: ['alpha'], depth: depth + 1 })
  await entry.click()
  const range = page.getByLabel('工作表保护范围')
  await expect(range).toHaveValue('A1:L50')
  await range.fill('B2:D4')
  await page.getByRole('button', { name: '保存设置' }).click()
  await expect.poll(() => state()).toEqual({ whole: false, members: ['alpha'], depth: depth + 2,
    ranges: [{ startRow: 1, startCol: 1, endRow: 3, endCol: 3 }] })
})
