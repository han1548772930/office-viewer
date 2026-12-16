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
      descriptions: model.sheets.map((sheet: { rangeProtectionRules: { description: string }[] }) => sheet.rangeProtectionRules[0]?.description ?? null) }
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
  const range = page.getByLabel('保护应用区域')
  const save = page.getByRole('button', { name: '保存规则' })
  await range.fill('B2:D4,D4:F6')
  await expect(range).toHaveAttribute('aria-invalid', 'true')
  await expect(save).toBeDisabled()
  await expect(page.getByRole('button', { name: '移除所选保护规则' })).toBeEnabled()
  await range.fill('B2:D4')
  await range.dispatchEvent('compositionstart')
  await expect(save).toBeDisabled()
  await range.dispatchEvent('compositionend')
  await expect(save).toBeEnabled()
  await page.getByRole('radio', { name: '指定用户可以编辑' }).check()
  await expect(save).toBeDisabled()
  const add = page.getByRole('button', { name: '添加人员' })
  const picker = page.getByRole('dialog', { name: '添加人员' })
  await add.click()
  await picker.getByLabel('允许编辑的用户 ID').fill('removed')
  await picker.getByRole('button', { name: /取\s*消/ }).click()
  await expect(save).toBeDisabled()
  await add.click()
  await picker.getByLabel('允许编辑的用户 ID').fill('alpha, beta, alpha')
  await picker.getByRole('button', { name: /确\s*定/ }).click()
  await expect(page.locator('.member-row')).toHaveCount(2)
  await page.locator('.member-row').filter({ hasText: 'beta' }).locator('.ant-select').click()
  await page.locator('.ant-select-item-option').filter({ hasText: '删除' }).click()
  await page.getByRole('radio', { name: '仅我可以编辑' }).check()
  await expect(page.locator('.member-row')).toHaveCount(0)
  await page.getByRole('radio', { name: '指定用户可以编辑' }).check()
  await expect(page.locator('.member-row')).toHaveCount(1)
  await expect(page.locator('.member-row')).toContainText('alpha')
  expect((await run('read')).history).toEqual(before.history)
  await page.getByRole('textbox', { name: '说明', exact: true }).fill('only-second')
  await page.getByRole('button', { name: '保存规则' }).click()
  await expect(list.getByText('only-second')).toBeVisible()
  await expect.poll(() => run('read')).toMatchObject({ active: 'second', history: before.history + 1, descriptions: ['rule-first', 'only-second'] })
  await list.getByText('全部工作表').click()
  const remove = list.getByRole('button', { name: '删除 first(A1:C3)', exact: true })
  await remove.focus()
  const snapshot = await run('read')
  await remove.press('Enter')
  await expect(list.getByText('rule-first')).toHaveCount(0)
  await expect(list.getByText('only-second')).toBeVisible()
  await expect.poll(() => run('read')).toEqual({ ...snapshot, history: snapshot.history + 1, descriptions: [null, 'only-second'] })
})
