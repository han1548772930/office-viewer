import { expect, test } from '@playwright/test'

test('permission operation resolves a live rule by both IDs without publishing history', async ({ page }) => {
  await page.goto('/')
  await expect(page.getByRole('grid', { name: '工作表画布', exact: true })).toBeVisible()
  const invoke = (action: 'create' | 'wrong' | 'open' | 'read') => page.evaluate(async action => {
    const path = performance.getEntriesByType('resource').find(entry => new URL(entry.name).pathname === '/src/runtime.ts')?.name ?? '/src/runtime.ts'
    const { studio } = await import(path), unitId = 'panel-by-id'
    if (action === 'create') {
      const book = JSON.parse(JSON.stringify(studio.getWorkbookModel(studio.activeWorkbookId)))
      book.id = unitId
      book.activeSheetId = 'data'
      book.sheets = [{ ...book.sheets[0], id: 'data', name: 'Data', rangeProtectionRules: [{
        id: 'rule', permissionId: 'permission', ownerUserId: studio.currentUserId, description: 'Current content',
        editState: 'onlyMe', viewState: 'othersCanView', allowedUserIds: [], ranges: [{ startRow: 1, startCol: 2, endRow: 6, endCol: 3 }],
      }] }]
      studio.createWorkbook(book)
    }
    if (action === 'create' || action === 'read') return studio.getWorkbookRevision(unitId)
    return studio.executeCommandSync('sheet-permission.operation.openPanel', { unitId, subUnitId: 'data',
      rule: { id: 'rule', permissionId: action === 'wrong' ? 'obsolete' : 'permission' } })
  }, action)
  const revision = await invoke('create')
  await expect(page.getByRole('grid', { name: '工作表画布', exact: true })).toBeVisible()
  expect(await invoke('wrong')).toBe(false)
  expect(await invoke('open')).toBe(true)
  await expect(page.getByLabel('保护应用区域')).toHaveValue('C2:D7')
  await expect(page.getByRole('textbox', { name: '说明', exact: true })).toHaveValue('Current content')
  expect(await invoke('read')).toBe(revision)
})
