import { expect, test } from '@playwright/test'

test('protection list scopes hover to the active sheet and opens a peer rule in its own editor', async ({ page }) => {
  await page.goto('/')
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  await expect(grid).toBeVisible()
  const run = (action: 'create' | 'open' | 'read') => page.evaluate(async action => {
    const path = performance.getEntriesByType('resource').find(entry => new URL(entry.name).pathname === '/src/runtime.ts')?.name ?? '/src/runtime.ts'
    const { studio } = await import(path), unitId = 'protection-sidebar'
    if (action === 'create') {
      const book = JSON.parse(JSON.stringify(studio.getWorkbookModel(studio.activeWorkbookId)))
      book.id = unitId
      book.activeSheetId = 'first'
      book.sheets = ['first', 'second'].map((id, index) => ({ ...structuredClone(book.sheets[0]), id, name: id,
        rangeProtectionRules: [{ id: 'same-id', permissionId: `permission-${id}`, ownerUserId: studio.currentUserId,
          description: `rule-${id}`, editState: 'onlyMe', viewState: 'othersCanView', allowedUserIds: [],
          ranges: [{ startRow: index, startCol: index, endRow: index + 2, endCol: index + 2 }] }] }))
      studio.createWorkbook(book)
    }
    if (action === 'open') studio.executeCommandSync('sheet.command.view-sheet-permission-from-sheet-bar', { unitId, sheetId: 'first' })
    const model = studio.getWorkbookModel(unitId)
    return { active: model.activeSheetId, selection: studio.getSelectionState(unitId, 'first'), history: studio.editor.history.units[unitId]?.undo.length ?? 0,
      descriptions: model.sheets.map((sheet: { rangeProtectionRules: { description: string }[] }) => sheet.rangeProtectionRules[0].description) }
  }, action)
  await run('create')
  const before = await run('open')
  const list = page.locator('.protection-list')
  await expect(list.getByText('rule-second')).toHaveCount(0)
  await list.getByText('rule-first').hover()
  expect(await run('read')).toEqual(before)
  await list.getByText('全部工作表').click()
  await list.getByText('rule-second').hover()
  expect(await run('read')).toEqual(before)
  await list.getByText('rule-second').click()
  await expect(page.getByLabel('保护应用区域')).toHaveValue('B2:D4')
  await page.getByLabel('保护说明', { exact: true }).fill('only-second')
  await page.getByRole('button', { name: '保存规则' }).click()
  await expect(list.getByText('only-second')).toBeVisible()
  await expect.poll(() => run('read')).toMatchObject({ active: 'second', history: before.history + 1, descriptions: ['rule-first', 'only-second'] })
})
