import { test, expect } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'
import { bootStatisticalWorkbench } from './helpers/chart-statistical-settings'

test('Sheets chart source picker previews another sheet and applies only once through the original chart', async ({ page }) => {
  await bootStatisticalWorkbench(page)
  const ids = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const book = officeAPI.getActiveWorkbook()!, sheet = book.getActiveSheet()!, peer = book.insertSheet("Peer's data")
    peer.getRange('D2:E4').setValues([['Week', 'Value'], ['M', 4], ['T', 6]])
    book.setActiveSheet(sheet)
    sheet.getRange('A1:B3').setValues([['Week', 'Value'], ['M', 2], ['T', 3]])
    await sheet.insertChart(sheet.newChart('line').setTitle('Source preview').setSource('A1:B3').setCategoryField(0)
      .setValueFields([1]).setAbsolutePosition(130, 110).setSize(400, 280).build())
    return { host: sheet.getSheetId(), peer: peer.getSheetId() }
  })
  const state = () => evaluateWorkbench(page, ({ studio }) => {
    const model = studio.getWorkbookModel(studio.activeWorkbookId!)!
    return { active: model.activeSheetId, revision: studio.getWorkbookRevision(model.id),
      source: model.charts?.find(chart => chart.title === 'Source preview')?.source }
  })
  await page.getByRole('button', { name: 'Source preview', exact: true }).click({ button: 'right' })
  await page.getByRole('menuitem', { name: /^编辑图表(?:\s+F2)?$/ }).click()
  const editor = page.getByRole('dialog', { name: '编辑图表', exact: true })
  const tabs = editor.getByRole('tablist').first().getByRole('tab')
  await expect(tabs).toHaveText(['类型与数据', '自定义样式'])
  await expect(tabs.first()).toHaveAttribute('aria-selected', 'true')
  await expect.poll(async () => Math.round((await editor.boundingBox())?.width ?? 0)).toBe(340)
  await expect(page.locator('.sheet-chart-editor .ant-drawer-mask')).toHaveCount(0)
  await tabs.last().click()
  await expect(editor.locator('[data-chart-route-tab="style"]')).toBeVisible()
  await tabs.first().click()
  const picker = page.getByRole('dialog', { name: '选择一个数据范围' }), before = await state()
  for (const accept of [false, true]) {
    await editor.getByRole('button', { name: '选择数据范围' }).click()
    await page.getByTestId('sheet-footer').getByRole('tab', { name: "Peer's data", exact: true }).click()
    await picker.getByRole('textbox').fill('D2:E4')
    expect(await state()).toEqual(before)
    await picker.getByRole('button', { name: accept ? '确认' : '取消', exact: true }).click()
    await expect(editor.getByRole('textbox', { name: '图表数据区域' })).toHaveValue(accept ? 'D2:E4' : 'A1:B3')
    await expect(tabs.first()).toHaveAttribute('aria-selected', 'true')
    expect(await state()).toEqual(before)
  }
  await editor.getByRole('button', { name: '应用', exact: true }).click()
  await expect.poll(state).toMatchObject({ active: ids.host, source: { sheetId: ids.peer, range: { startCol: 3, startRow: 1, endCol: 4, endRow: 3 } } })
  await editor.getByRole('button', { name: '关闭', exact: true }).last().click()
  await page.getByRole('grid', { name: '工作表画布' }).press('Control+z')
  await expect.poll(async () => (await state()).source).toEqual(before.source)
})
