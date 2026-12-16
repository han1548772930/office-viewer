import { expect, test, type Page } from '@playwright/test'
import type { WorkbookModel } from '../../packages/office-studio/src/domain/model'
import type { SheetTabUiCommandId, SheetTabUiInput } from '../../packages/office-studio/src/api/sheet-tab-ui-commands.ts'

type Runtime = typeof import('../../examples/workbench/src/runtime')

async function capture(page: Page) {
  return page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { studio } = await import(path) as Runtime
    const unitId = studio.activeWorkbookId
    const history = studio.editor.history.units[unitId]!
    return {
      model: JSON.parse(JSON.stringify(studio.getWorkbookModel(unitId))) as WorkbookModel,
      revision: studio.getWorkbookRevision(unitId), undo: history.undo.length, redo: history.redo.length,
      dirty: studio.editor.history.isDirty(unitId),
    }
  })
}

test.beforeEach(async ({ page }) => {
  await page.goto('/')
  await expect(page.getByRole('grid', { name: '工作表画布', exact: true })).toBeVisible()
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    const book = officeAPI.createWorkbook({ id: 'sheet-view-operations', name: '视图操作' })
    book.getActiveSheet()!.getRange('A1:C3').setValues([['标题', '金额', '备注'], ['东', 20, '保留'], ['西', 30, '原文']])
  })
  const name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.fill('B2')
  await name.press('Enter')
  await page.getByTestId('workbench-ribbon').getByRole('tab', { name: '视图', exact: true }).click()
})

test('crosshair toggle and color selection preserve workbook content, history and focus', async ({ page }) => {
  const ribbon = page.getByTestId('workbench-ribbon')
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  const toggle = ribbon.getByRole('button', { name: '十字高亮', exact: true })
  const options = ribbon.getByRole('button', { name: '十字高亮选项', exact: true })
  const before = await capture(page)
  await expect(toggle).toHaveAttribute('aria-pressed', 'false')
  await toggle.click()
  await expect(toggle).toHaveAttribute('aria-pressed', 'true')
  await expect(grid).toBeFocused()
  expect(await capture(page)).toEqual(before)
  await toggle.click()
  await expect(toggle).toHaveAttribute('aria-pressed', 'false')
  await options.click()
  await page.getByRole('menu', { name: '十字高亮', exact: true }).getByRole('menuitem', { name: '紫色', exact: true }).click()
  await expect(toggle).toHaveAttribute('aria-pressed', 'true')
  await expect(grid).toBeFocused()
  expect(await capture(page)).toEqual(before)
  await options.click()
  await expect(page.getByRole('menu', { name: '十字高亮', exact: true }).getByRole('menuitem', { name: '紫色', exact: true })).toHaveClass(/ant-menu-item-selected/)
})

test('crosshair Ant menu moves eight swatches per vertical arrow and activates only on Enter', async ({ page }) => {
  const ribbon = page.getByTestId('workbench-ribbon'), before = await capture(page)
  const options = ribbon.getByRole('button', { name: '十字高亮选项', exact: true })
  const toggle = ribbon.getByRole('button', { name: '十字高亮', exact: true })
  const menu = page.getByRole('menu', { name: '十字高亮', exact: true })
  const chips = menu.getByRole('menuitem')
  await options.click()
  await chips.nth(0).focus()
  await page.keyboard.press('ArrowDown')
  await expect(chips.nth(8)).toBeFocused()
  await page.keyboard.press('ArrowUp')
  await expect(chips.nth(0)).toBeFocused()
  await expect(toggle).toHaveAttribute('aria-pressed', 'false')
  await page.keyboard.press('ArrowDown')
  await expect(chips.nth(8)).toBeFocused()
  await page.keyboard.press('Enter')
  await expect(menu).not.toBeVisible()
  await expect(toggle).toHaveAttribute('aria-pressed', 'true')
  await expect(page.getByRole('grid', { name: '工作表画布', exact: true })).toBeFocused()
  await options.click()
  await expect(chips.nth(8)).toHaveClass(/ant-menu-item-selected/)
  expect(await capture(page)).toEqual(before)
})

test('crosshair operations keep the cell input draft and return focus without committing it', async ({ page }) => {
  const ribbon = page.getByTestId('workbench-ribbon')
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  const before = await capture(page)
  await grid.press('F2')
  const editor = page.locator('.canvas-cell-input input')
  await expect(editor).toBeVisible()
  await editor.fill('未提交的编辑')
  await ribbon.getByRole('button', { name: '十字高亮', exact: true }).click()
  await expect(editor).toHaveValue('未提交的编辑')
  await expect(editor).toBeFocused()
  expect(await capture(page)).toEqual(before)
  await ribbon.getByRole('button', { name: '十字高亮选项', exact: true }).click()
  await page.getByRole('menu', { name: '十字高亮', exact: true }).getByRole('menuitem', { name: '绿色', exact: true }).click()
  await expect(editor).toHaveValue('未提交的编辑')
  await expect(editor).toBeFocused()
  expect(await capture(page)).toEqual(before)
  await editor.press('Escape')
  await expect(editor).not.toBeVisible()
  expect(await capture(page)).toEqual(before)
})

test('comment host ignores a cancelled empty read and keeps the draft for one successful retry', async ({ page }) => {
  const ribbon = page.getByTestId('workbench-ribbon'), dialog = page.getByRole('dialog')
  await ribbon.getByRole('tab', { name: '协作', exact: true }).click()
  const open = ribbon.getByRole('button', { name: '新建评论', exact: true })
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { studio } = await import(path) as Runtime
    const once = new Set(['sheet.operation.read-cell-thread', 'sheet.command.change-cell-thread'])
    const hook = studio.events.addEvent('BeforeCommandExecute', event => {
      if (once.delete(event.id)) event.cancel = true
      if (!once.size) hook.dispose()
    })
  })
  const before = await capture(page)
  await open.click()
  await expect(dialog).toBeHidden()
  await open.click()
  const text = dialog.getByRole('textbox', { name: '评论内容' }), send = dialog.getByRole('button', { name: '发表评论' })
  await text.fill('保留等待重试')
  await send.click()
  await expect(dialog).toContainText('评论未能保存，请重试。')
  await expect(text).toHaveValue('保留等待重试')
  expect(await capture(page)).toEqual(before)
  await send.click()
  await expect(dialog.getByText('保留等待重试', { exact: true })).toBeVisible()
  await expect(dialog.getByRole('textbox', { name: '回复评论' })).toHaveValue('')
  expect((await capture(page)).undo).toBe(before.undo + 1)
})

test('a comment opened by the read observer owns the dialog even after the outer command returns', async ({ page }) => {
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '协作', exact: true }).click()
  const before = await capture(page)
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { studio } = await import(path) as Runtime
    const hook = studio.events.addEvent('CommandExecuted', event => {
      if (event.id !== 'sheet.operation.read-cell-thread') return
      hook.dispose()
      const unitId = studio.activeWorkbookId, sheetId = studio.getWorkbookModel(unitId)!.sheets[0]!.id
      studio.executeCommandSync('sheet.operation.open-cell-thread', { unitId, sheetId, row: 2, col: 2 })
    })
  })
  await ribbon.getByRole('button', { name: '新建评论', exact: true }).click()
  await expect(page.getByRole('dialog')).toHaveAccessibleName(/新建评论 · C3/)
  expect(await capture(page)).toEqual(before)
})

test('reply to the author binds the actual workbook person and places the caret after the mention', async ({ page }) => {
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '协作', exact: true }).click()
  await ribbon.getByRole('button', { name: '新建评论', exact: true }).click()
  const dialog = page.getByRole('dialog')
  await dialog.getByRole('textbox', { name: '评论内容', exact: true }).fill('请核对')
  await dialog.getByRole('button', { name: '发表评论', exact: true }).click()
  const root = dialog.locator('.sheet-thread__message').first()
  await root.hover()
  const before = await capture(page)
  const author = before.model.sheets[0]!.cellThreads![0]!.root.author
  const label = `@${author.displayName || author.userId || author.id}`
  await root.getByRole('button', { name: /^回复 / }).click()
  const field = dialog.getByRole('textbox', { name: '回复评论', exact: true })
  await expect(field).toBeFocused()
  await expect(field).toHaveValue(`${label} `)
  expect((await capture(page)).revision).toBe(before.revision)
  await page.keyboard.insertText('已核对')
  await root.getByRole('button', { name: '编辑', exact: true }).click()
  await dialog.getByRole('textbox', { name: '编辑评论', exact: true }).fill('不提交的编辑')
  await dialog.getByRole('button', { name: '取消编辑', exact: true }).click()
  await expect(field).toHaveValue(`${label} 已核对`)
  expect((await capture(page)).revision).toBe(before.revision)
  await dialog.getByRole('button', { name: '发送回复', exact: true }).click()
  await expect(dialog.locator('.sheet-thread__message')).toHaveCount(2)
  const reply = (await capture(page)).model.sheets[0]!.cellThreads![0]!.replies![0]!
  expect(reply.text).toBe(`${label} 已核对`)
  expect(reply.mentions).toMatchObject([{ person: author, start: 0, length: label.length }])
  await dialog.getByRole('button', { name: '解决评论', exact: true }).click()
  await expect(dialog.locator('.sheet-thread__reply')).toHaveCount(0)
  await expect(dialog.locator('.sheet-thread__message').last().getByRole('button', { name: '删除' })).toHaveCount(0)
  await dialog.getByRole('button', { name: '重新打开', exact: true }).click()
  const last = dialog.locator('.sheet-thread__message').last()
  await last.hover()
  await last.getByRole('button', { name: /^回复 / }).click()
  await expect(field).toHaveValue(`${label} `)
  await dialog.getByRole('button', { name: '取消回复', exact: true }).click()
  await expect(field).toHaveValue('')
  await expect(dialog.locator('.sheet-thread__message')).toHaveCount(2)
})

test('workbook comments compose, reply and resolve through the same modal and retain worksheet focus', async ({ page }) => {
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '协作', exact: true }).click()
  await ribbon.getByRole('button', { name: '新建评论', exact: true }).click()
  const dialog = page.getByRole('dialog')
  await expect(dialog).toHaveAccessibleName(/新建评论 · B2/)
  await dialog.getByRole('textbox', { name: '评论内容', exact: true }).fill('保留原单元格')
  await dialog.getByRole('button', { name: '发表评论', exact: true }).click()
  await expect(dialog.getByText('保留原单元格', { exact: true })).toBeVisible()
  await dialog.getByRole('textbox', { name: '回复评论', exact: true }).fill('回复已处理')
  await dialog.getByRole('button', { name: '发送回复', exact: true }).click()
  await expect(dialog.getByText('回复已处理', { exact: true })).toBeVisible()
  await dialog.getByRole('button', { name: '解决评论', exact: true }).click()
  await expect(dialog.getByText('已解决', { exact: true })).toBeVisible()
  await expect(dialog.getByRole('textbox', { name: '回复评论', exact: true })).toHaveCount(0)
  await dialog.getByRole('button', { name: '关闭', exact: true }).last().click()
  await expect(page.getByRole('grid', { name: '工作表画布', exact: true })).toBeFocused()
  const { model } = await capture(page)
  expect(model.sheets[0]?.cellThreads?.[0]?.resolved).toBe(true)
  expect(model.sheets[0]?.cells['1:1']?.value).toBe(20)
})


test('Insert media opens the selected-cell discussion by shortcut and lists it without changing history', async ({ page }) => {
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '插入', exact: true }).click()
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  await grid.press('Control+Alt+m')
  const editor = page.getByRole('dialog', { name: /B2/ })
  await editor.getByRole('textbox', { name: '评论内容' }).fill('media thread')
  await editor.getByRole('button', { name: '发表评论' }).click()
  await expect(editor.getByText('media thread', { exact: true })).toBeVisible()
  await editor.getByRole('button', { name: '关闭', exact: true }).last().click()
  const before = await capture(page)
  await ribbon.getByRole('button', { name: '打开评论', exact: true }).click()
  const panel = page.getByRole('dialog', { name: '评论管理' })
  await expect(panel).toContainText('media thread')
  await panel.locator('.ant-select').last().click()
  await page.locator('.ant-select-item-option').filter({ hasText: /^已解决$/ }).click()
  await expect(panel).toContainText('暂无评论')
  await panel.getByRole('button', { name: '重置' }).click()
  await panel.locator('.ant-select').last().click()
  await page.locator('.ant-select-item-option').filter({ hasText: '与我有关' }).click()
  const location = panel.getByRole('button', { name: /!B2$/ })
  const focusErrors: string[] = []
  const collect = (error: Error) => { focusErrors.push(error.message) }
  page.on('pageerror', collect)
  try {
    await location.focus()
    await location.evaluate(node => {
      node.dispatchEvent(new FocusEvent('focusout', { bubbles: true, relatedTarget: node.ownerDocument.defaultView }))
    })
    await location.hover()
    await expect(panel).toContainText('media thread')
    expect(focusErrors).toEqual([])
  } finally { page.off('pageerror', collect) }
  expect(await capture(page)).toEqual(before)
  const body = panel.locator('.thread-card p').filter({ hasText: 'media thread' })
  await body.evaluate(node => {
    const selection = node.ownerDocument.getSelection()!
    selection.selectAllChildren(node)
    if (node instanceof HTMLElement) node.click()
  })
  await expect(editor).not.toBeVisible()
  await body.evaluate(node => {
    const selection = node.ownerDocument.getSelection()!, range = node.ownerDocument.createRange()
    range.setStart(node.closest('.thread-rows')!, 0); range.setEnd(node, node.childNodes.length)
    selection.removeAllRanges(); selection.addRange(range)
    if (node instanceof HTMLElement) node.click()
  })
  await expect(editor).not.toBeVisible()
  await body.evaluate(node => node.ownerDocument.getSelection()?.removeAllRanges())
  await body.click()
  await expect(editor.getByText('media thread', { exact: true })).toBeVisible()
  await expect(panel.locator('.thread-card[aria-current="true"]')).toHaveText(/media thread/)
  await editor.getByRole('button', { name: '关闭', exact: true }).last().click()
  await expect(panel.locator('.thread-card[aria-current]')).toHaveCount(0)
  await panel.getByRole('button', { name: /!B2$/ }).press('Enter')
  await expect(editor.getByText('media thread', { exact: true })).toBeVisible()
  expect(await capture(page)).toEqual(before)
})

test('freeze first row at a scrolled origin and undo through the same workbook history', async ({ page }) => {
  const ribbon = page.getByTestId('workbench-ribbon')
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  const scroller = page.locator('.canvas-scroll').filter({ visible: true })
  await scroller.evaluate(element => { element.scrollTop = 212 })
  await expect.poll(() => scroller.evaluate(element => element.scrollTop)).toBeGreaterThan(150)
  const initial = await capture(page)
  await ribbon.getByRole('button', { name: '冻结窗格', exact: true }).click()
  const menu = page.getByRole('menu', { name: '冻结窗格', exact: true })
  expect(await capture(page)).toEqual(initial)
  await expect(menu.getByRole('menuitem')).toHaveCount(6)
  await menu.getByRole('menuitem', { name: '冻结顶行', exact: true }).click()
  const frozen = await capture(page), sheet = frozen.model.sheets[0]!
  expect(sheet.frozenRows).toBe(1)
  expect(sheet.frozenFirstRow).toBeGreaterThan(0)
  expect(frozen.undo).toBe(initial.undo + 1)
  await expect(grid).toBeFocused()
  await grid.press('Control+z')
  await expect.poll(async () => (await capture(page)).model.sheets[0]!.frozenRows).toBe(0)
  expect((await capture(page)).model.sheets[0]!.frozenFirstRow).toBeUndefined()
})


test('footer palette shares toolbar state and the gridline button owns the same content command', async ({ page }) => {
  const before = await capture(page), footer = page.getByTestId('sheet-footer'), ribbon = page.getByTestId('workbench-ribbon')
  await footer.getByRole('button', { name: '底栏十字高亮颜色', exact: true }).click()
  const colors = page.getByRole('group', { name: '十字高亮颜色', exact: true })
  await expect(colors.getByRole('button')).toHaveCount(16)
  await colors.getByRole('button', { name: '浅绿色', exact: true }).click()
  await expect(footer.getByRole('button', { name: '底栏十字高亮', exact: true })).toHaveAttribute('aria-pressed', 'true')
  await expect(ribbon.getByRole('button', { name: '十字高亮', exact: true })).toHaveAttribute('aria-pressed', 'true')
  expect(await capture(page)).toEqual(before)
  await footer.getByRole('button', { name: '底栏网格线', exact: true }).click()
  await expect(ribbon.getByRole('button', { name: '网格线', exact: true })).toHaveAttribute('aria-pressed', 'false')
  expect((await capture(page)).undo).toBe(before.undo + 1)
})

test('worksheet slider keys change the view in tens and hundreds without touching content history', async ({ page }) => {
  const slider = page.getByTestId('sheet-footer').getByRole('slider', { name: '工作表缩放' })
  const before = await capture(page)
  for (const [key, value] of [['Home', '10'], ['ArrowRight', '20'], ['PageUp', '120'], ['ArrowLeft', '110'], ['End', '400'], ['PageDown', '300']] as const) {
    await slider.press(key)
    await expect(slider).toHaveAttribute('aria-valuenow', value)
  }
  const after = await capture(page)
  expect([after.revision, after.undo, after.redo, after.dirty]).toEqual([before.revision, before.undo, before.redo, before.dirty])
})

test('a worksheet operation lock disables both zoom entries and releasing it restores footer input', async ({ page }) => {
  const footer = page.getByTestId('sheet-footer'), zoomIn = footer.getByRole('button', { name: '放大工作表', exact: true })
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').find(entry => new URL(entry.name).pathname === '/src/runtime.ts')?.name ?? '/src/runtime.ts'
    const { studio } = await import(path) as Runtime
    const lock = studio.acquireCommandLock(['sheet.operation.set-zoom-ratio'], { id: 'view-zoom', message: 'zoom locked' }, { unitId: studio.activeWorkbookId })
    Object.assign(window, { unlockViewZoom: () => lock.dispose() })
  })
  await expect(zoomIn).toBeDisabled()
  await expect(footer.getByRole('slider', { name: '工作表缩放' })).toHaveAttribute('aria-disabled', 'true')
  await expect(page.locator('[data-ribbon-item="sheet.operation.set-zoom"]:visible').getByRole('combobox')).toBeDisabled()
  await page.evaluate(() => (window as Window & { unlockViewZoom(): void }).unlockViewZoom())
  await expect(zoomIn).toBeEnabled()
})

test('zoom scales the current origin and returning to a tab restores its own zoom and scroll without an edit', async ({ page }) => {
  const firstName = await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    const book = officeAPI.getActiveWorkbook()!, first = book.getActiveSheet()!
    book.insertSheet('另一张表').zoom(1.5)
    book.setActiveSheet(first)
    return first.getSheetName()
  })
  const footer = page.getByTestId('sheet-footer'), scroller = page.locator('.canvas-scroll').filter({ visible: true })
  const readScroll = () => scroller.evaluate(element => [element.scrollLeft, element.scrollTop])
  await page.setViewportSize({ width: 1440, height: 1000 })
  await expect.poll(() => scroller.evaluate(el => el.scrollWidth - el.clientWidth)).toBeGreaterThanOrEqual(224)
  await scroller.evaluate(element => { element.scrollTo(224, 260) })
  await expect.poll(readScroll).toEqual([224, 260])
  const before = await capture(page)
  await footer.getByRole('button', { name: '放大工作表', exact: true }).click()
  await expect(footer.getByRole('button', { name: '恢复工作表缩放', exact: true })).toHaveText('110%')
  await expect.poll(async () => { const [left, top] = await readScroll(); return Math.abs(left! - 246.4) < 1 && Math.abs(top! - 286) < 1 }).toBe(true)
  expect(await capture(page)).toEqual(before)
  await footer.getByRole('tab', { name: '另一张表', exact: true }).click()
  await expect(footer.getByRole('button', { name: '恢复工作表缩放', exact: true })).toHaveText('150%')
  await expect.poll(readScroll).toEqual([0, 0])
  await scroller.evaluate(element => { element.scrollTo(80, 96) })
  await expect.poll(readScroll).toEqual([80, 96])
  await footer.getByRole('tab', { name: firstName, exact: true }).click()
  await expect(footer.getByRole('button', { name: '恢复工作表缩放', exact: true })).toHaveText('110%')
  await expect.poll(async () => { const [left, top] = await readScroll(); return Math.abs(left! - 246.4) < 1 && Math.abs(top! - 286) < 1 }).toBe(true)
})

test('formula bar drag picks a range while preserving the edited cell and adds a single history on confirm', async ({ page }) => {
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true }), name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.fill('C1')
  await name.press('Enter')
  await page.getByTestId('sheet-footer').getByRole('button', { name: '底栏十字高亮', exact: true }).click()
  const editor = page.getByRole('textbox', { name: '公式编辑', exact: true })
  await editor.fill('=SUM(')
  await expect(editor).toBeFocused()
  const before = await capture(page), box = (await grid.boundingBox())!
  // Default 44/26 headers, 112px columns and 26px rows; select B2 through B3.
  const x = box.x + 44 + 112 + 40, y = box.y + 26 + 26 + 10
  await page.mouse.move(x, y)
  await page.mouse.down()
  await page.mouse.move(x, y + 26, { steps: 4 })
  expect(await capture(page)).toEqual(before)
  await page.mouse.up()
  await expect(editor).toHaveValue('=SUM(B2:B3')
  await expect(editor).toBeFocused()
  await expect(name).toHaveValue('C1')
  expect(await capture(page)).toEqual(before)
  await editor.press('End')
  await page.keyboard.insertText(')')
  await editor.press('Enter')
  await expect.poll(async () => {
    const after = await capture(page)
    const cell = Object.values(after.model.sheets[0]!.cells).find(cell => cell.row === 0 && cell.col === 2)
    return [cell?.formula, after.undo - before.undo]
  }).toEqual(['=SUM(B2:B3)', 1])
})

async function addReferencePeer(page: Page): Promise<string> {
  return page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    const book = officeAPI.getActiveWorkbook()!, owner = book.getActiveSheet()!
    const peer = book.insertSheet("Peer's data")
    peer.getRange('B2:B3').setValues([[7], [11]])
    book.setActiveSheet(owner)
    return owner.getSheetName()
  })
}
async function dragReference(page: Page): Promise<void> {
  const box = (await page.getByRole('grid', { name: '工作表画布', exact: true }).boundingBox())!
  const x = box.x + 44 + 112 + 40, y = box.y + 26 + 26 + 10
  await page.mouse.move(x, y); await page.mouse.down()
  await page.mouse.move(x, y + 26, { steps: 4 }); await page.mouse.up()
}

test('peer tab formula picking keeps the authoring cell, escapes names and commits one owner-only transaction', async ({ page }) => {
  const ownerName = await addReferencePeer(page), footer = page.getByTestId('sheet-footer')
  const name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.fill('C1'); await name.press('Enter')
  const editor = page.getByRole('textbox', { name: '公式编辑', exact: true })
  await editor.fill('=SUM(')
  const before = await capture(page), cells = before.model.sheets.map(sheet => sheet.cells)
  await footer.getByRole('tab', { name: "Peer's data", exact: true }).click()
  await expect(editor).toHaveValue('=SUM('); await expect(name).toHaveValue('C1')
  await expect(page.locator('.canvas-cell-input')).toHaveCount(0)
  await dragReference(page)
  await expect(editor).toHaveValue("=SUM('Peer''s data'!B2:B3"); await expect(editor).toBeFocused()
  const picking = await capture(page)
  expect([picking.undo, picking.revision, picking.model.sheets.map(sheet => sheet.cells)]).toEqual([before.undo, before.revision, cells])
  await editor.press('End'); await page.keyboard.insertText(')'); await editor.press('Enter')
  await expect(footer.getByRole('tab', { name: ownerName, exact: true })).toHaveAttribute('aria-selected', 'true')
  await expect.poll(async () => {
    const after = await capture(page), cell = after.model.sheets[0]!.cells['0:2']
    return [cell?.formula, after.undo - before.undo, after.model.sheets[1]!.cells]
  }).toEqual(["=SUM('Peer''s data'!B2:B3)", 1, before.model.sheets[1]!.cells])
  await page.getByRole('grid', { name: '工作表画布', exact: true }).press('Control+z')
  await expect.poll(async () => (await capture(page)).model.sheets[0]!.cells['0:2']?.formula ?? null).toBe(before.model.sheets[0]!.cells['0:2']?.formula ?? null)
})

test('peer selection Escape restores the owner without edits and ordinary tab switching still commits ordinary input', async ({ page }) => {
  const ownerName = await addReferencePeer(page), footer = page.getByTestId('sheet-footer')
  const editor = page.getByRole('textbox', { name: '公式编辑', exact: true }), before = await capture(page)
  await editor.fill('=SUM(')
  await footer.getByRole('tab', { name: "Peer's data", exact: true }).click(); await dragReference(page)
  await editor.press('Escape')
  await expect(footer.getByRole('tab', { name: ownerName, exact: true })).toHaveAttribute('aria-selected', 'true')
  expect((await capture(page)).undo).toBe(before.undo)
  expect((await capture(page)).model.sheets.map(sheet => sheet.cells)).toEqual(before.model.sheets.map(sheet => sheet.cells))
  await page.getByRole('grid', { name: '工作表画布', exact: true }).press('F2')
  await page.locator('.canvas-cell-input input').fill('普通编辑')
  await footer.getByRole('tab', { name: "Peer's data", exact: true }).click()
  await expect.poll(async () => (await capture(page)).model.sheets[0]!.cells['1:1']?.value).toBe('普通编辑')
})

test('function parameter range selector supports peer drag, cancel and restores its captured insertion cell', async ({ page }) => {
  const ownerName = await addReferencePeer(page), footer = page.getByTestId('sheet-footer'), ribbon = page.getByTestId('workbench-ribbon')
  const address = page.getByRole('textbox', { name: '名称框', exact: true })
  await address.fill('C1'); await address.press('Enter')
  await ribbon.getByRole('tab', { name: '公式', exact: true }).click()
  await ribbon.getByRole('button', { name: '常用与统计', exact: true }).click()
  await page.getByRole('menu', { name: '常用与统计', exact: true }).getByRole('menuitem', { name: '插入函数', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '插入函数', exact: true }), before = await capture(page)
  await dialog.getByRole('button', { name: '选择参数 1 区域', exact: true }).click()
  const selector = page.getByRole('dialog', { name: '选择函数参数区域', exact: true })
  await expect(dialog).toBeHidden()
  await footer.getByRole('tab', { name: "Peer's data", exact: true }).click(); await dragReference(page)
  await expect(selector.getByRole('textbox', { name: '函数区域引用', exact: true })).toHaveValue("'Peer''s data'!B2:B3")
  await selector.getByRole('button', { name: '完成区域选择', exact: true }).click()
  await expect(dialog).toBeVisible()
  await expect(dialog.getByRole('textbox', { name: /^函数参数 1 / })).toHaveValue("'Peer''s data'!B2:B3")
  await dialog.getByRole('button', { name: '选择参数 1 区域', exact: true }).click()
  await selector.getByRole('textbox', { name: '函数区域引用', exact: true }).fill('A1')
  await selector.getByRole('button', { name: '取消区域选择', exact: true }).click()
  await expect(dialog.getByRole('textbox', { name: /^函数参数 1 / })).toHaveValue("'Peer''s data'!B2:B3")
  await dialog.getByRole('button', { name: '插入到公式栏', exact: true }).click()
  await expect(footer.getByRole('tab', { name: ownerName, exact: true })).toHaveAttribute('aria-selected', 'true')
  const formula = page.getByRole('textbox', { name: '公式编辑', exact: true })
  await expect(formula).toHaveValue("=SUM('Peer''s data'!B2:B3)")
  expect((await capture(page)).undo).toBe(before.undo)
  await formula.press('Enter')
  await expect.poll(async () => (await capture(page)).model.sheets[0]!.cells['0:2']?.formula).toBe("=SUM('Peer''s data'!B2:B3)")
  expect((await capture(page)).undo).toBe(before.undo + 1)
})

test('function range selection rejects a changed owner revision and cannot insert into the displayed peer', async ({ page }) => {
  await addReferencePeer(page)
  const ribbon = page.getByTestId('workbench-ribbon'), footer = page.getByTestId('sheet-footer')
  await ribbon.getByRole('tab', { name: '公式', exact: true }).click()
  await ribbon.getByRole('button', { name: '常用与统计', exact: true }).click()
  await page.getByRole('menu', { name: '常用与统计', exact: true }).getByRole('menuitem', { name: '插入函数', exact: true }).click()
  await page.getByRole('dialog', { name: '插入函数', exact: true }).getByRole('button', { name: '选择参数 1 区域', exact: true }).click()
  await footer.getByRole('tab', { name: "Peer's data", exact: true }).click()
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('D5').setValue('新的外部编辑')
  })
  const changed = await capture(page), selector = page.getByRole('dialog', { name: '选择函数参数区域', exact: true })
  await expect(selector.getByRole('button', { name: '完成区域选择', exact: true })).toBeDisabled()
  await dragReference(page)
  expect((await capture(page)).model.sheets.map(sheet => sheet.cells)).toEqual(changed.model.sheets.map(sheet => sheet.cells))
  await selector.getByRole('button', { name: '取消区域选择', exact: true }).click()
  await expect(page.getByRole('dialog', { name: '插入函数', exact: true }).getByRole('button', { name: '插入到公式栏', exact: true })).toBeDisabled()
})

test('accepted worksheet tab navigation returns focus to the canvas without entering content history', async ({ page }) => {
  const ownerName = await addReferencePeer(page), before = await capture(page)
  const footer = page.getByTestId('sheet-footer'), canvas = page.getByRole('grid', { name: '工作表画布', exact: true })
  const owner = footer.getByRole('tab', { name: ownerName, exact: true })
  const peer = footer.getByRole('tab', { name: "Peer's data", exact: true })
  await owner.focus()
  await page.keyboard.press('ArrowLeft')
  await expect(owner).toBeFocused()
  await page.keyboard.press('ArrowRight')
  await expect(peer).toHaveAttribute('aria-selected', 'true')
  await expect(canvas).toBeFocused()
  const peerView = structuredClone(before)
  peerView.model.activeSheetId = peerView.model.sheets.find(sheet => sheet.name === "Peer's data")!.id
  expect(await capture(page)).toEqual(peerView)
  await owner.click()
  await expect(owner).toHaveAttribute('aria-selected', 'true')
  await expect(canvas).toBeFocused()
  expect(await capture(page)).toEqual(before)
})

test('tab navigation keeps focus moved by an accepted selection observer', async ({ page }) => {
  const ownerName = await addReferencePeer(page), footer = page.getByTestId('sheet-footer')
  const owner = footer.getByRole('tab', { name: ownerName, exact: true })
  const peer = footer.getByRole('tab', { name: "Peer's data", exact: true })
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { studio } = await import(path) as Runtime
    const target = studio.getWorkbookModel(studio.activeWorkbookId)?.sheets.find(sheet => sheet.name === "Peer's data")?.id
    const input = document.querySelector<HTMLTextAreaElement>('textarea[aria-label="公式编辑"]')!
    const listener = studio.events.addEvent('SelectionsChanged', event => {
      if (event.sheetId !== target) return
      listener.dispose()
      input.focus()
    })
  })
  await owner.press('ArrowRight')
  await expect(peer).toHaveAttribute('aria-selected', 'true')
  await page.evaluate(() => new Promise<void>(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))))
  await expect(page.getByRole('textbox', { name: '公式编辑', exact: true })).toBeFocused()
})

test('keyboard activation rechecks the workbook after a candidate tab focus listener edits it', async ({ page }) => {
  const ownerName = await addReferencePeer(page), before = await capture(page), footer = page.getByTestId('sheet-footer')
  const owner = footer.getByRole('tab', { name: ownerName, exact: true })
  const peer = footer.getByRole('tab', { name: "Peer's data", exact: true })
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    const sheet = officeAPI.getActiveWorkbook()!.getActiveSheet()!
    document.querySelector('[role="tab"][aria-label="Peer\'s data"]')!.addEventListener('focus', () => {
      sheet.getRange('D5').setValue('Newer edit')
    }, { once: true })
  })
  await owner.press('ArrowRight')
  await expect(owner).toHaveAttribute('aria-selected', 'true')
  await expect(peer).toHaveAttribute('aria-selected', 'false')
  const after = await capture(page)
  expect(after.model.activeSheetId).toBe(before.model.activeSheetId)
  expect(after.model.sheets.find(sheet => sheet.id === after.model.activeSheetId)?.cells['4:3']?.value).toBe('Newer edit')
  expect(after.undo).toBe(before.undo + 1)
})

test('secondary window sheet tabs commit the current draft and restore its own native selection without moving the main tab', async ({ page }) => {
  page.on('pageerror', reason => console.log('secondary error', reason.message))
  const ownerName = await addReferencePeer(page)
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    const book = officeAPI.getActiveWorkbook()!, first = book.getActiveSheet()!.getSheetId(), peer = book.getSheetByName("Peer's data")!.getSheetId()
    book.setNativeWorkbookWindows([{ ...book.getNativeWorkbookWindows()[0]!, activeSheetId: first }, { activeSheetId: first, visibility: 'visible', sheetViews: [
      { sheetId: first, activeCell: 'A1', ranges: ['A1'] }, { sheetId: peer, activeCell: 'C5', ranges: ['C5'], zoomPercent: 140 },
    ] }])
  })
  const ribbon = page.getByTestId('workbench-ribbon'), entry = ribbon.getByRole('button', { name: '工作簿窗口', exact: true })
  if (!await entry.isVisible()) await ribbon.getByRole('button', { name: '更多', exact: true }).click()
  await page.getByRole('button', { name: '工作簿窗口', exact: true }).click()
  const settings = page.getByRole('dialog', { name: '工作簿窗口', exact: true })
  await settings.getByRole('combobox', { name: '选择工作簿窗口', exact: true }).click()
  const secondaryOption = page.locator('.ant-select-dropdown:visible .ant-select-item-option').filter({ hasText: /^窗口 2$/ })
  await secondaryOption.click()
  const openSecondary = settings.getByRole('button', { name: '打开次窗口', exact: true })
  const sheetTabs = settings.getByRole('checkbox', { name: '工作表标签' })
  const draftSnapshot = await capture(page)
  await sheetTabs.click()
  await expect(openSecondary).toHaveCount(0)
  await expect(settings.getByText('请先应用窗口设置，再打开次窗口。')).toBeVisible()
  expect(await capture(page)).toEqual(draftSnapshot)
  await settings.getByRole('button', { name: '关闭', exact: true }).last().click()
  await expect(settings).toBeHidden()
  if (!await entry.isVisible()) await ribbon.getByRole('button', { name: '更多', exact: true }).click()
  await page.getByRole('button', { name: '工作簿窗口', exact: true }).click()
  await settings.getByRole('combobox', { name: '选择工作簿窗口', exact: true }).click()
  await secondaryOption.click()
  await expect(sheetTabs).toBeChecked()
  await openSecondary.click()

  const window = page.locator('[data-sheet-workbook-window]'), tabs = window.locator('.sheet-workbook-window-tabs')
  const first = tabs.getByRole('tab', { name: ownerName, exact: true }), peer = tabs.getByRole('tab', { name: "Peer's data", exact: true })
  const address = window.getByRole('textbox', { name: '名称框', exact: true })
  const before = await capture(page)
  await expect(first).toHaveAttribute('aria-selected', 'true')
  await expect(window.getByRole('button', { name: '保存窗口设置' })).toBeEnabled()
  console.log('secondary ready', await window.evaluate(el => el.innerText.slice(0, 300)))
  await expect(peer).toBeEnabled()
  await expect(address).toHaveValue('A1')
  await window.getByRole('grid', { name: '工作表画布', exact: true }).press('F2')
  const input = window.locator('.canvas-cell-input input')
  await input.fill('Secondary window draft')
  await input.dispatchEvent('compositionstart', { data: '' })
  await peer.dispatchEvent('click')
  await expect(first).toHaveAttribute('aria-selected', 'true')
  await expect(input).toHaveValue('Secondary window draft')
  expect(await capture(page)).toEqual(before)
  await input.dispatchEvent('compositionend', { data: 'Secondary window draft' })
  await peer.click()
  await expect(peer).toHaveAttribute('aria-selected', 'true')
  await expect(address).toHaveValue('C5')
  await expect(window.getByTestId('sheet-footer').getByRole('slider', { name: '工作表缩放' })).toHaveAttribute('aria-valuenow', '140')
  const after = await capture(page)
  expect(after.model.activeSheetId).toBe(before.model.activeSheetId)
  expect(after.model.sheets.find(sheet => sheet.id === after.model.activeSheetId)?.cells['0:0']?.value).toBe('Secondary window draft')
  expect(after.undo).toBe(before.undo + 1)
})

for (const command of ['sheet.command.set-worksheet-activate', 'sheet.operation.set-worksheet-active', 'sheet.operation.set-active-sheet']) {
  test(`the ${command} lock disables footer tabs, keyboard activation and all-sheet menu entries`, async ({ page }) => {
    const ownerName = await addReferencePeer(page), before = await capture(page), footer = page.getByTestId('sheet-footer')
    await page.evaluate(async commandId => {
      const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
      const { studio } = await import(path) as Runtime
      const lock = studio.acquireCommandLock([commandId], { id: 'footer-activation', message: 'activation locked' }, { unitId: studio.activeWorkbookId })
      Object.assign(window, { unlockFooterActivation: () => lock.dispose() })
    }, command)
    const owner = footer.getByRole('tab', { name: ownerName, exact: true }), peer = footer.getByRole('tab', { name: "Peer's data", exact: true })
    await expect(owner).toBeDisabled(); await expect(peer).toBeDisabled()
    await owner.dispatchEvent('keydown', { key: 'ArrowRight' })
    expect(await capture(page)).toEqual(before)
    await footer.getByRole('button', { name: '所有工作表', exact: true }).click()
    const item = page.getByRole('menuitem', { name: "Peer's data", exact: true })
    await expect(item).toHaveAttribute('aria-disabled', 'true')
    expect(await capture(page)).toEqual(before)
    await page.evaluate(() => (window as Window & { unlockFooterActivation(): void }).unlockFooterActivation())
    await expect(peer).toBeEnabled(); await expect(item).toBeEnabled()
    await item.click()
    await expect(peer).toHaveAttribute('aria-selected', 'true')
    const expected = structuredClone(before)
    expected.model.activeSheetId = expected.model.sheets.find(sheet => sheet.name === "Peer's data")!.id
    expect(await capture(page)).toEqual(expected)
  })
}

test('canceling footer activation keeps the protection panel closed until that tab can activate', async ({ page }) => {
  await addReferencePeer(page)
  const before = await capture(page), peer = page.getByTestId('sheet-footer').getByRole('tab', { name: "Peer's data", exact: true })
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { studio } = await import(path) as Runtime
    const hook = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'sheet.operation.set-active-sheet') event.cancel = true })
    Object.assign(window, { releaseFooterActivationCancellation: () => hook.dispose() })
  })
  await peer.click({ button: 'right' })
  await expect(peer).toHaveAttribute('aria-selected', 'false')
  await expect(page.getByRole('menuitem', { name: '保护工作表', exact: true })).toHaveCount(0)
  await expect(page.getByRole('dialog', { name: '保护工作表', exact: true })).toHaveCount(0)
  expect(await capture(page)).toEqual(before)
  await page.evaluate(() => (window as Window & { releaseFooterActivationCancellation(): void }).releaseFooterActivationCancellation())
  await peer.click({ button: 'right' })
  await page.getByRole('menuitem', { name: '保护工作表', exact: true }).click()
  await expect(page.getByRole('dialog', { name: '保护工作表', exact: true })).toBeVisible()
  await expect(peer).toHaveAttribute('aria-selected', 'true')
  const expected = structuredClone(before)
  expected.model.activeSheetId = expected.model.sheets.find(sheet => sheet.name === "Peer's data")!.id
  expect(await capture(page)).toEqual(expected)
})

async function openTabColor(page: Page, name: string) {
  await page.getByTestId('sheet-footer').getByRole('tab', { name, exact: true }).click({ button: 'right' })
  await page.getByRole('menuitem', { name: '标签颜色', exact: true }).hover()
  await page.getByRole('menuitem', { name: '自定义颜色…', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: `标签颜色 · ${name}`, exact: true })
  await expect(dialog).toBeVisible()
  return dialog
}
async function openInlineTabPalette(page: Page, name: string) {
  await page.getByTestId('sheet-footer').getByRole('tab', { name, exact: true }).click({ button: 'right' })
  await page.getByRole('menuitem', { name: '标签颜色', exact: true }).hover()
  const palette = page.locator('.sheet-tab-color-picker:visible .sheet-color-panel')
  await expect(palette).toBeVisible()
  return palette
}
async function setTabColorDraft(page: Page, name: string, color = '112233') {
  const dialog = await openTabColor(page, name)
  await dialog.locator('.ant-color-picker-trigger[aria-label="工作表标签颜色"]').click()
  const hex = page.locator('.ant-color-picker-hex-input:visible input, input.ant-color-picker-hex-input:visible')
  await hex.fill(color); await hex.press('Enter')
  await dialog.locator('.ant-modal-title').click()
  await expect(hex).toBeHidden()
  return dialog
}
async function beginTabDrag(page: Page, name: string) {
  const tab = page.getByTestId('sheet-footer').getByRole('tab', { name, exact: true }), bounds = (await tab.boundingBox())!
  await page.mouse.move(bounds.x + bounds.width / 2, bounds.y + bounds.height / 2)
  await page.mouse.down()
  await expect(tab).toHaveClass(/dragging/)
  return { tab, bounds }
}
async function moveTabPastPeer(page: Page) {
  const peer = page.getByTestId('sheet-footer').getByRole('tab', { name: "Peer's data", exact: true }), bounds = (await peer.boundingBox())!
  await page.mouse.move(bounds.x + bounds.width - 1, bounds.y + bounds.height / 2, { steps: 5 })
}

test('a footer pointer press activates the peer before release while content and history remain unchanged', async ({ page }) => {
  await addReferencePeer(page)
  const before = await capture(page), peer = page.getByTestId('sheet-footer').getByRole('tab', { name: "Peer's data", exact: true })
  const bounds = (await peer.boundingBox())!
  await page.mouse.move(bounds.x + bounds.width / 2, bounds.y + bounds.height / 2); await page.mouse.down()
  await expect(peer).toHaveAttribute('aria-selected', 'true')
  const expected = structuredClone(before)
  expected.model.activeSheetId = expected.model.sheets.find(sheet => sheet.name === "Peer's data")!.id
  expect(await capture(page)).toEqual(expected)
  await page.mouse.up()
  expect(await capture(page)).toEqual(expected)
})

test('the long-press tab preview leaves the model intact and release publishes one reversible move', async ({ page }) => {
  const name = await addReferencePeer(page), before = await capture(page)
  await beginTabDrag(page, name); await moveTabPastPeer(page)
  expect(await capture(page)).toEqual(before)
  await page.mouse.up()
  await expect.poll(async () => (await capture(page)).model.sheets.map(sheet => sheet.name)).toEqual(["Peer's data", name])
  expect((await capture(page)).undo).toBe(before.undo + 1)
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  await grid.press('Control+z')
  await expect.poll(async () => (await capture(page)).model.sheets.map(sheet => sheet.id)).toEqual(before.model.sheets.map(sheet => sheet.id))
  await grid.press('Control+y')
  await expect.poll(async () => (await capture(page)).model.sheets.map(sheet => sheet.name)).toEqual(["Peer's data", name])
})

test('a short pointer press and Escape after the drag preview leave tab order and history unchanged', async ({ page }) => {
  const name = await addReferencePeer(page), before = await capture(page), tab = page.getByTestId('sheet-footer').getByRole('tab', { name, exact: true })
  const bounds = (await tab.boundingBox())!
  await page.mouse.move(bounds.x + bounds.width / 2, bounds.y + bounds.height / 2); await page.mouse.down()
  await moveTabPastPeer(page); await page.mouse.up()
  expect(await capture(page)).toEqual(before)
  await beginTabDrag(page, name); await moveTabPastPeer(page)
  await page.keyboard.press('Escape'); await expect(tab).not.toHaveClass(/dragging/); await page.mouse.up()
  expect(await capture(page)).toEqual(before)
})

test('a content edit during the tab preview cancels the old drag and preserves that edit as the only history item', async ({ page }) => {
  const name = await addReferencePeer(page), before = await capture(page)
  await beginTabDrag(page, name); await moveTabPastPeer(page)
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('D1').setValue('Newer edit')
  })
  const changed = await capture(page)
  await expect(page.getByTestId('sheet-footer').getByRole('tab', { name, exact: true })).not.toHaveClass(/dragging/)
  await page.mouse.up()
  expect(await capture(page)).toEqual(changed)
  expect(changed.model.sheets.map(sheet => sheet.id)).toEqual(before.model.sheets.map(sheet => sheet.id))
  expect(changed.undo).toBe(before.undo + 1)
})

test('drag order maps through a hidden worksheet and saves the original hidden sheet with one move', async ({ page }) => {
  const name = await addReferencePeer(page)
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    const book = officeAPI.getActiveWorkbook()!, owner = book.getActiveSheet()!
    const hidden = book.insertSheet('Hidden tab', { index: 1 })
    hidden.getRange('A1').setValue('Hidden content'); hidden.hideSheet(); book.setActiveSheet(owner)
  })
  await expect(page.getByTestId('sheet-footer').getByRole('tab')).toHaveCount(2)
  const before = await capture(page), hidden = before.model.sheets.find(sheet => sheet.name === 'Hidden tab')!
  await beginTabDrag(page, name); await moveTabPastPeer(page); await page.mouse.up()
  await expect.poll(async () => (await capture(page)).model.sheets.map(sheet => sheet.name)).toEqual(['Hidden tab', "Peer's data", name])
  const after = await capture(page)
  expect(after.undo).toBe(before.undo + 1)
  expect(after.model.sheets.find(sheet => sheet.id === hidden.id)).toEqual(hidden)
  const saved = await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    const snapshot = officeAPI.getActiveWorkbook()!.save(), reopened = officeAPI.createWorkbook({ ...snapshot, id: 'footer-hidden-reopened' })
    return { names: reopened.getSheets().map(sheet => sheet.getSheetName()), hidden: reopened.getSheets()[0]!.isSheetHidden(),
      content: reopened.getSheets()[0]!.getRange('A1').getValue() }
  })
  expect(saved).toEqual({ names: ['Hidden tab', "Peer's data", name], hidden: true, content: 'Hidden content' })
})

test('dominant footer wheel deltas scroll tab overflow by the fixed source modes without changing content', async ({ page }) => {
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    const book = officeAPI.getActiveWorkbook()!, first = book.getActiveSheet()!
    for (let at = 0; at < 20; at++) book.insertSheet(`Overflow worksheet ${at}`)
    book.setActiveSheet(first)
  })
  const before = await capture(page), tabs = page.getByTestId('sheet-footer').getByRole('tablist')
  await tabs.evaluate(element => { element.scrollLeft = 0 })
  await tabs.dispatchEvent('wheel', { deltaX: 5, deltaY: 3, deltaMode: 1 })
  await expect.poll(() => tabs.evaluate(element => element.scrollLeft)).toBe(80)
  await tabs.dispatchEvent('wheel', { deltaX: 2, deltaY: 40, deltaMode: 0 })
  await expect.poll(() => tabs.evaluate(element => element.scrollLeft)).toBe(120)
  expect(await capture(page)).toEqual(before)
})

test('canceling custom tab color restores the current tab and creates no content history', async ({ page }) => {
  const name = await addReferencePeer(page), before = await capture(page), dialog = await setTabColorDraft(page, name)
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(dialog).toBeHidden()
  await expect(page.getByTestId('sheet-footer').getByRole('tab', { name, exact: true })).toBeFocused()
  expect(await capture(page)).toEqual(before)
})

test('custom tab color confirmation commits once, returns tab focus and survives undo, redo and reopen', async ({ page }) => {
  const name = await addReferencePeer(page), before = await capture(page), dialog = await setTabColorDraft(page, name)
  await dialog.getByRole('button', { name: '确定', exact: true }).click()
  await expect(dialog).toBeHidden()
  await expect(page.getByTestId('sheet-footer').getByRole('tab', { name, exact: true })).toBeFocused()
  const after = await capture(page)
  expect(after.model.sheets[0]!.tabColor).toBe('#112233'); expect(after.undo).toBe(before.undo + 1)
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  await grid.press('Control+z'); await expect.poll(async () => (await capture(page)).model.sheets[0]!.tabColor ?? null).toBe(null)
  await grid.press('Control+y'); await expect.poll(async () => (await capture(page)).model.sheets[0]!.tabColor).toBe('#112233')
  expect(await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    const snapshot = officeAPI.getActiveWorkbook()!.save()
    return officeAPI.createWorkbook({ ...snapshot, id: 'footer-color-reopened' }).getSheets()[0]!.getTabColor()
  })).toBe('#112233')
})

test('a canceled color command keeps the dialog draft until a later accepted confirmation', async ({ page }) => {
  const name = await addReferencePeer(page), before = await capture(page), dialog = await setTabColorDraft(page, name)
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { studio } = await import(path) as Runtime
    const hook = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'sheet.command.set-tab-color') event.cancel = true })
    Object.assign(window, { releaseFooterColorCancellation: () => hook.dispose() })
  })
  await dialog.getByRole('button', { name: '确定', exact: true }).click()
  await expect(dialog).toBeVisible(); expect(await capture(page)).toEqual(before)
  await page.evaluate(() => (window as Window & { releaseFooterColorCancellation(): void }).releaseFooterColorCancellation())
  await dialog.getByRole('button', { name: '确定', exact: true }).click()
  await expect(dialog).toBeHidden()
  expect((await capture(page)).undo).toBe(before.undo + 1)
  expect((await capture(page)).model.sheets[0]!.tabColor).toBe('#112233')
})

test('a color close callback leaves a newer formula draft focused and does not commit it', async ({ page }) => {
  const name = await addReferencePeer(page), before = await capture(page), dialog = await openTabColor(page, name)
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
  const formula = page.getByRole('textbox', { name: '公式编辑', exact: true })
  await formula.fill('New focused draft')
  await expect(dialog).toBeHidden(); await expect(formula).toBeFocused(); await expect(formula).toHaveValue('New focused draft')
  expect(await capture(page)).toEqual(before)
})

test('an obsolete color dialog cannot steal focus after switching its workbook host', async ({ page }) => {
  const name = await addReferencePeer(page), original = await capture(page), dialog = await openTabColor(page, name)
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    officeAPI.createWorkbook({ id: 'footer-color-new-owner', name: 'New host' })
  })
  await expect(dialog).toBeHidden()
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  await grid.press('F2')
  const editor = page.locator('.canvas-cell-input input')
  await editor.fill('New host draft'); await expect(editor).toBeFocused()
  const current = await capture(page)
  expect(current.model.id).toBe('footer-color-new-owner'); expect(current.undo).toBe(0)
  expect(await page.evaluate(async id => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { studio } = await import(path) as Runtime
    return JSON.parse(JSON.stringify(studio.getWorkbookModel(id)))
  }, original.model.id!)).toEqual(original.model)
})

test('the tab picker exposes 45 source colors and applies a preset through one reversible content command', async ({ page }) => {
  const name = await addReferencePeer(page), before = await capture(page), palette = await openInlineTabPalette(page, name)
  await expect(palette.locator('.sheet-color-preset-row')).toHaveCount(5)
  await expect(palette.getByRole('button', { name: /^#[0-9A-F]{6}$/ })).toHaveCount(45)
  await palette.getByRole('button', { name: '#0DA471', exact: true }).click()
  await expect(palette).toBeHidden()
  const after = await capture(page)
  expect(after.model.sheets.find(sheet => sheet.name === name)!.tabColor).toBe('#0da471')
  expect(after.undo).toBe(before.undo + 1)
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  await grid.press('Control+z')
  await expect.poll(async () => (await capture(page)).model.sheets.find(sheet => sheet.name === name)!.tabColor ?? null).toBe(null)
  await grid.press('Control+y')
  await expect.poll(async () => (await capture(page)).model.sheets.find(sheet => sheet.name === name)!.tabColor).toBe('#0da471')
  expect(await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    const snapshot = officeAPI.getActiveWorkbook()!.save()
    return officeAPI.createWorkbook({ ...snapshot, id: 'footer-inline-preset-reopened' }).getSheets()[0]!.getTabColor()
  })).toBe('#0da471')
})

test('inline custom color cancel restores its palette without changing content, and nested format options retain the host', async ({ page }) => {
  const name = await addReferencePeer(page), before = await capture(page), palette = await openInlineTabPalette(page, name)
  await palette.getByRole('button', { name: '更多颜色', exact: true }).click()
  await palette.getByRole('textbox', { name: 'HEX', exact: true }).fill('112233')
  await palette.getByRole('combobox', { name: '颜色格式', exact: true }).click()
  await page.locator('.ant-select-dropdown:visible .ant-select-item-option').filter({ hasText: /^RGB$/ }).click()
  await expect(palette).toBeVisible()
  await palette.getByRole('button', { name: '取消', exact: true }).click()
  await expect(palette.getByRole('button', { name: '更多颜色', exact: true })).toBeFocused()
  await expect(palette.getByRole('button', { name: /^#[0-9A-F]{6}$/ })).toHaveCount(45)
  expect(await capture(page)).toEqual(before)
})

test('a canceled native inline color command retains the draft for one later accepted confirmation', async ({ page }) => {
  const name = await addReferencePeer(page), before = await capture(page), palette = await openInlineTabPalette(page, name)
  await palette.getByRole('button', { name: '更多颜色', exact: true }).click()
  const input = palette.getByRole('textbox', { name: 'HEX', exact: true })
  await input.fill('112233')
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { studio } = await import(path) as Runtime
    const hook = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'sheet.command.set-tab-color') event.cancel = true })
    Object.assign(window, { releaseFooterInlineColorCancellation: () => hook.dispose() })
  })
  await palette.getByRole('button', { name: '确定', exact: true }).click()
  await expect(palette).toBeVisible(); await expect(input).toHaveValue('112233')
  expect(await capture(page)).toEqual(before)
  await page.evaluate(() => (window as Window & { releaseFooterInlineColorCancellation(): void }).releaseFooterInlineColorCancellation())
  await palette.getByRole('button', { name: '确定', exact: true }).click()
  await expect(palette).toBeHidden()
  expect((await capture(page)).undo).toBe(before.undo + 1)
  expect((await capture(page)).model.sheets.find(sheet => sheet.name === name)!.tabColor).toBe('#112233')
})

test('composing Enter and Escape stay within the inline custom picker and do not dismiss or publish its draft', async ({ page }) => {
  const name = await addReferencePeer(page), before = await capture(page), palette = await openInlineTabPalette(page, name)
  await palette.getByRole('button', { name: '更多颜色', exact: true }).click()
  const input = palette.getByRole('textbox', { name: 'HEX', exact: true })
  await input.dispatchEvent('compositionstart', { data: '' }); await input.fill('112233')
  for (const key of ['Enter', 'Escape']) await input.dispatchEvent('keydown', { key, isComposing: true, keyCode: 229 })
  await expect(palette).toBeVisible(); expect(await capture(page)).toEqual(before)
  await input.dispatchEvent('compositionend', { data: '112233' })
  await input.press('Escape')
  await expect(palette.getByRole('button', { name: '更多颜色', exact: true })).toBeFocused()
  expect(await capture(page)).toEqual(before)
})

test('a large-sheet delete keeps the accepted content history and omits an incorrect irreversible-delete warning', async ({ page }) => {
  await addReferencePeer(page)
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    const sheet = officeAPI.getActiveWorkbook()!.getActiveSheet()!
    if (sheet.getMaxColumns() < 60) sheet.insertColumnsAfter(sheet.getMaxColumns() - 1, 60 - sheet.getMaxColumns())
    sheet.getRange('A1:BH100')
      .setValues(Array.from({ length: 100 }, (_, row) => Array.from({ length: 60 }, (_, column) => row * 60 + column)))
  })
  const before = await capture(page), name = before.model.sheets.find(sheet => sheet.id === before.model.activeSheetId)!.name
  await page.getByTestId('sheet-footer').getByRole('tab', { name, exact: true }).click({ button: 'right' })
  await page.getByRole('menuitem', { name: '删除工作表', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '删除工作表', exact: true })
  await expect(dialog.getByText('确认删除此工作表？', { exact: true })).toBeVisible()
  await expect(dialog.getByText(/不可找回|无法复原/)).toHaveCount(0)
  await dialog.getByRole('button', { name: '确定', exact: true }).click()
  await expect(dialog).toBeHidden()
  expect((await capture(page)).undo).toBe(before.undo + 1)
  await page.getByRole('grid', { name: '工作表画布', exact: true }).press('Control+z')
  await expect.poll(async () => (await capture(page)).model.sheets.map(sheet => sheet.id)).toEqual(before.model.sheets.map(sheet => sheet.id))
  expect((await capture(page)).model.sheets.find(sheet => sheet.id === before.model.activeSheetId)!.cells).toEqual(
    before.model.sheets.find(sheet => sheet.id === before.model.activeSheetId)!.cells)
})

// New tab UI drafts remain unrun until the final unified validation queue.
async function invokeTabUi(page: Page, id: SheetTabUiCommandId, input: SheetTabUiInput = {}): Promise<boolean> {
  return page.evaluate(async ({ id, input }) => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    return officeAPI.getActiveWorkbook()!.executeTabUiCommand(id, input)
  }, { id, input })
}

test('the tab context menu anchors six pixels above the tab and exposes the source root order', async ({ page }) => {
  await page.setViewportSize({ width: 1440, height: 960 })
  const name = await addReferencePeer(page), footer = page.getByTestId('sheet-footer'), before = await capture(page)
  const tab = footer.getByRole('tab', { name, exact: true })
  await tab.press('Shift+F10')
  const menu = page.getByRole('menu', { name: '工作表上下文菜单', exact: true })
  await expect(menu).toBeVisible()
  expect(await menu.locator(':scope > .ant-menu-item, :scope > .ant-menu-submenu').allTextContents()).toEqual([
    '删除工作表', '复制工作表', '重命名', '标签颜色', '隐藏工作表', '显示工作表', '保护工作表', '查看所有保护区域',
  ])
  const anchor = (await tab.boundingBox())!, bounds = (await page.locator('.sheet-tab-context-menu').boundingBox())!
  expect(Math.abs(anchor.y - bounds.y - bounds.height - 6)).toBeLessThan(1)
  await menu.press('Escape'); await expect(menu).toBeHidden(); await expect(tab).toBeFocused()
  expect(await capture(page)).toEqual(before)
})

test('double-click inline rename uses one public UI request and one reversible content command', async ({ page }) => {
  const name = await addReferencePeer(page), before = await capture(page)
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { studio } = await import(path) as Runtime, events: string[] = []
    const registration = studio.events.addEvent('CommandExecuted', event => { if (['sheet.operation.rename-sheet', 'sheet.command.set-worksheet-name'].includes(event.id)) events.push(event.id) })
    Object.assign(window, { footerRenameEvents: events, releaseFooterRenameEvents: () => registration.dispose() })
  })
  await page.getByTestId('sheet-footer').getByRole('tab', { name, exact: true }).dblclick()
  const input = page.getByRole('textbox', { name: '工作表名称', exact: true })
  await expect(input).toBeFocused(); await expect(input).toHaveValue(name); expect(await capture(page)).toEqual(before)
  await input.fill('Inline renamed'); await input.press('Enter'); await expect(input).toBeHidden()
  await expect(page.getByTestId('sheet-footer').getByRole('tab', { name: 'Inline renamed', exact: true })).toBeFocused()
  const after = await capture(page)
  expect(after.model.sheets[0]!.name).toBe('Inline renamed'); expect(after.undo).toBe(before.undo + 1)
  expect(after.model.sheets[0]!.cells).toEqual(before.model.sheets[0]!.cells)
  expect(await page.evaluate(() => (window as Window & { footerRenameEvents: string[] }).footerRenameEvents)).toEqual(['sheet.operation.rename-sheet', 'sheet.command.set-worksheet-name'])
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  await grid.press('Control+z'); await expect.poll(async () => (await capture(page)).model.sheets[0]!.name).toBe(name)
  await grid.press('Control+y'); await expect.poll(async () => (await capture(page)).model.sheets[0]!.name).toBe('Inline renamed')
  expect(await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime, snapshot = officeAPI.getActiveWorkbook()!.save()
    return officeAPI.createWorkbook({ ...snapshot, id: 'inline-rename-reopened' }).getSheets()[0]!.getSheetName()
  })).toBe('Inline renamed')
})

test('the public rename command opens an inline draft and Escape cancels it without history', async ({ page }) => {
  const name = await addReferencePeer(page), before = await capture(page)
  expect(await invokeTabUi(page, 'sheet.operation.rename-sheet')).toBe(true)
  const input = page.getByRole('textbox', { name: '工作表名称', exact: true })
  await input.fill('Canceled inline name'); await input.press('Escape'); await expect(input).toBeHidden()
  await expect(page.getByTestId('sheet-footer').getByRole('tab', { name, exact: true })).toBeFocused()
  expect(await capture(page)).toEqual(before)
})

test('invalid and duplicate inline names preserve the draft and restore selected input after the error dialog', async ({ page }) => {
  await addReferencePeer(page); const before = await capture(page)
  expect(await invokeTabUi(page, 'sheet.operation.rename-sheet')).toBe(true)
  const input = page.getByRole('textbox', { name: '工作表名称', exact: true }), dialog = page.getByRole('dialog', { name: '工作表名称错误', exact: true })
  for (const name of ['bad/name', "Peer's data"]) {
    await input.fill(name); await input.press('Enter'); await expect(dialog).toBeVisible()
    expect(await capture(page)).toEqual(before)
    await dialog.getByRole('button', { name: '确定', exact: true }).click(); await expect(dialog).toBeHidden(); await expect(input).toBeFocused()
    expect(await input.evaluate(element => [(element as HTMLInputElement).selectionStart, (element as HTMLInputElement).selectionEnd])).toEqual([0, name.length])
  }
  await input.fill('Valid worksheet'); await input.press('Enter'); await expect(input).toBeHidden()
  expect((await capture(page)).undo).toBe(before.undo + 1)
})

test('inline paste strips whitespace and synthetic IME does not commit until composition has ended', async ({ page }) => {
  await addReferencePeer(page); const before = await capture(page)
  expect(await invokeTabUi(page, 'sheet.operation.rename-sheet')).toBe(true)
  const input = page.getByRole('textbox', { name: '工作表名称', exact: true })
  await input.fill('')
  await input.evaluate(element => {
    const transfer = new DataTransfer(); transfer.setData('text/plain', ' 新 名\t称\r\n')
    element.dispatchEvent(new ClipboardEvent('paste', { bubbles: true, cancelable: true, clipboardData: transfer }))
  })
  await expect(input).toHaveValue('新名称'); expect(await capture(page)).toEqual(before)
  await input.dispatchEvent('compositionstart', { data: '' }); await input.fill('组合姓名'); await input.press('Enter')
  await expect(input).toBeVisible(); expect(await capture(page)).toEqual(before)
  await input.dispatchEvent('compositionend', { data: '组合姓名' }); await input.press('Enter'); await expect(input).toBeHidden()
  const after = await capture(page); expect(after.model.sheets[0]!.name).toBe('组合姓名'); expect(after.undo).toBe(before.undo + 1)
})

test('a rejected rename content command leaves the current inline draft until a later accepted Enter', async ({ page }) => {
  await addReferencePeer(page); const before = await capture(page)
  expect(await invokeTabUi(page, 'sheet.operation.rename-sheet')).toBe(true)
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { studio } = await import(path) as Runtime
    const registration = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'sheet.command.set-worksheet-name') event.cancel = true })
    Object.assign(window, { releaseInlineRenameCancellation: () => registration.dispose() })
  })
  const input = page.getByRole('textbox', { name: '工作表名称', exact: true })
  await input.fill('Retry inline rename'); await input.press('Enter'); await expect(input).toHaveValue('Retry inline rename')
  expect(await capture(page)).toEqual(before)
  await page.evaluate(() => (window as Window & { releaseInlineRenameCancellation(): void }).releaseInlineRenameCancellation())
  await input.press('Enter'); await expect(input).toBeHidden(); expect((await capture(page)).undo).toBe(before.undo + 1)
})

test('replacing the workbook closes an obsolete inline draft and leaves the new editor focused', async ({ page }) => {
  await addReferencePeer(page); const original = await capture(page)
  expect(await invokeTabUi(page, 'sheet.operation.rename-sheet')).toBe(true)
  await page.getByRole('textbox', { name: '工作表名称', exact: true }).fill('Obsolete rename')
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    officeAPI.createWorkbook({ id: 'inline-rename-new-owner', name: 'New workbook' })
  })
  await expect(page.getByRole('textbox', { name: '工作表名称', exact: true })).toBeHidden()
  await page.getByRole('grid', { name: '工作表画布', exact: true }).press('F2')
  const input = page.locator('.canvas-cell-input input'); await input.fill('New owner draft'); await expect(input).toBeFocused()
  expect((await capture(page)).undo).toBe(0)
  expect(await page.evaluate(async id => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { studio } = await import(path) as Runtime
    return JSON.parse(JSON.stringify(studio.getWorkbookModel(id)))
  }, original.model.id!)).toEqual(original.model)
})

test('delete confirmation and cancellation preserve content until the accepted content command', async ({ page }) => {
  await addReferencePeer(page); const before = await capture(page), dialog = page.getByRole('dialog', { name: '删除工作表', exact: true })
  expect(await invokeTabUi(page, 'sheet.command.remove-sheet-confirm')).toBe(true)
  await expect(dialog).toBeVisible(); expect(await capture(page)).toEqual(before)
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click(); await expect(dialog).toBeHidden(); expect(await capture(page)).toEqual(before)
  expect(await invokeTabUi(page, 'sheet.command.remove-sheet-confirm')).toBe(true)
  await dialog.getByRole('button', { name: '确定', exact: true }).click(); await expect(dialog).toBeHidden()
  const after = await capture(page); expect(after.model.sheets.map(sheet => sheet.name)).toEqual(["Peer's data"]); expect(after.undo).toBe(before.undo + 1)
  await page.getByRole('grid', { name: '工作表画布', exact: true }).press('Control+z')
  await expect.poll(async () => (await capture(page)).model.sheets).toEqual(before.model.sheets)
})

test('a content revision invalidates an old delete confirmation without removing the newer edit', async ({ page }) => {
  await addReferencePeer(page); const before = await capture(page)
  expect(await invokeTabUi(page, 'sheet.command.remove-sheet-confirm')).toBe(true)
  const dialog = page.getByRole('dialog', { name: '删除工作表', exact: true }); await expect(dialog).toBeVisible()
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('D1').setValue('Surviving edit')
  })
  await expect(dialog).toBeHidden()
  const after = await capture(page); expect(after.model.sheets).toHaveLength(2); expect(after.model.sheets[0]!.cells['0:3']!.value).toBe('Surviving edit')
  expect(after.undo).toBe(before.undo + 1)
})

test('the public all-sheet UI lists ordinary hidden pages and keeps veryHidden pages out through save and reopen', async ({ page }) => {
  await addReferencePeer(page)
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime, book = officeAPI.getActiveWorkbook()!, owner = book.getActiveSheet()!
    const hidden = book.insertSheet('Ordinary hidden'); hidden.getRange('A1').setValue('Hidden content'); hidden.hideSheet()
    const veryHidden = book.insertSheet('Very hidden'); veryHidden.getRange('A1').setValue('Private content'); veryHidden.setHiddenState(2)
    book.setActiveSheet(owner)
  })
  const before = await capture(page), footer = page.getByTestId('sheet-footer')
  expect(await invokeTabUi(page, 'ui-sheet.command.show-menu-list')).toBe(true)
  await expect(page.getByRole('menuitem', { name: /^Ordinary hidden/ })).toBeVisible()
  await expect(page.getByRole('menuitem', { name: /Very hidden/ })).toHaveCount(0)
  await page.getByRole('menuitem', { name: /^Ordinary hidden/ }).click(); await expect(footer.getByRole('tab', { name: 'Ordinary hidden', exact: true })).toBeVisible()
  expect((await capture(page)).undo).toBe(before.undo + 1)
  expect(await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime, snapshot = officeAPI.getActiveWorkbook()!.save()
    const reopened = officeAPI.createWorkbook({ ...snapshot, id: 'very-hidden-reopened' }), sheet = reopened.getSheets().find(sheet => sheet.getSheetName() === 'Very hidden')!
    return { state: sheet.getHiddenState(), content: sheet.getRange('A1').getValue() }
  })).toEqual({ state: 2, content: 'Private content' })
  expect(await invokeTabUi(page, 'ui-sheet.command.show-menu-list')).toBe(true)
  await expect(page.getByRole('menuitem', { name: /Very hidden/ })).toHaveCount(0)
})

test('opening the worksheet list is cancelable and its visible tab choice uses the delayed activation command', async ({ page }) => {
  await addReferencePeer(page)
  const before = await capture(page), footer = page.getByTestId('sheet-footer')
  const list = footer.getByRole('button', { name: '所有工作表', exact: true })
  const peer = page.getByRole('menuitem', { name: "Peer's data", exact: true })
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { studio } = await import(path) as Runtime
    const log: string[] = [], ids = ['ui-sheet.command.show-menu-list', 'sheet.command.set-worksheet-activate', 'sheet.operation.set-worksheet-active']
    const cancel = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === ids[0]) event.cancel = true })
    studio.events.addEvent('BeforeCommandExecute', event => { if (ids.includes(event.id)) log.push(event.id) })
    Object.assign(window, { sheetListCommands: log, allowSheetList: () => { cancel.dispose(); log.length = 0 } })
  })
  await list.click()
  await expect(peer).toBeHidden()
  expect(await capture(page)).toEqual(before)
  await page.evaluate(() => (window as Window & { allowSheetList(): void }).allowSheetList())
  await list.click(); await expect(peer).toBeVisible(); await peer.click()
  await expect(footer.getByRole('tab', { name: "Peer's data", exact: true })).toHaveAttribute('aria-selected', 'true')
  expect(await page.evaluate(() => (window as Window & { sheetListCommands: string[] }).sheetListCommands)).toEqual([
    'ui-sheet.command.show-menu-list', 'sheet.command.set-worksheet-activate', 'sheet.operation.set-worksheet-active',
  ])
  const after = await capture(page)
  expect(after.undo).toBe(before.undo)
  expect(after.revision).toBe(before.revision)
  expect(after.model.sheets).toEqual(before.model.sheets)
})

test('footer menu configuration and plugin unload share real commands and current content history', async ({ page }) => {
  const name = await addReferencePeer(page)
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    officeAPI.updateMenuConfig({ 'sheet.command.copy-sheet': { hidden: true }, 'sheet.operation.rename-sheet': { title: 'Configured inline rename', order: -1 },
      'sheet.command.remove-sheet-confirm': { disabled: true } })
    const contribution = officeAPI.createMenu({ id: 'footer-contract-plugin', title: 'Footer plugin action', action: () => {
      officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('D1').setValue('Plugin content')
    } })
    contribution.appendTo(['contextMenu.footerTabs', 'contextMenu.footer-contract-group'])
    Object.assign(window, { releaseFooterPlugin: () => contribution.dispose() })
  })
  const before = await capture(page), tab = page.getByTestId('sheet-footer').getByRole('tab', { name, exact: true })
  await tab.click({ button: 'right' })
  const menu = page.getByRole('menu', { name: '工作表上下文菜单', exact: true })
  await expect(menu.getByRole('menuitem', { name: '复制工作表', exact: true })).toHaveCount(0)
  await expect(menu.getByRole('menuitem', { name: '删除工作表', exact: true })).toHaveAttribute('aria-disabled', 'true')
  expect((await menu.locator(':scope > .ant-menu-item, :scope > .ant-menu-submenu').allTextContents())[0]).toBe('Configured inline rename')
  await menu.getByRole('menuitem', { name: 'Footer plugin action', exact: true }).click()
  await expect.poll(async () => (await capture(page)).model.sheets[0]!.cells['0:3']?.value).toBe('Plugin content')
  expect((await capture(page)).undo).toBe(before.undo + 1)
  await tab.click({ button: 'right' }); await page.evaluate(() => (window as Window & { releaseFooterPlugin(): void }).releaseFooterPlugin())
  await expect(menu.getByRole('menuitem', { name: 'Footer plugin action', exact: true })).toHaveCount(0)
  await menu.getByRole('menuitem', { name: 'Configured inline rename', exact: true }).click()
  await expect(page.getByRole('textbox', { name: '工作表名称', exact: true })).toBeVisible()
  await page.getByRole('textbox', { name: '工作表名称', exact: true }).press('Escape')
  expect((await capture(page)).undo).toBe(before.undo + 1)
})

test('implicit public UI dispatch rejects two focused hosts while explicit Footer ownership reaches only the mounted view', async ({ page }) => {
  await addReferencePeer(page); const before = await capture(page), footer = page.getByTestId('sheet-footer')
  await page.getByRole('grid', { name: '工作表画布', exact: true }).focus()
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime, requests: string[] = []
    const binding = officeAPI.getActiveWorkbook()!.bindTabUiHost({ id: 'second-footer-owner', active: () => true, focused: () => true,
      run: request => { request.assertCurrent(); requests.push(request.commandId); return true } })
    Object.assign(window, { secondFooterRequests: requests, releaseSecondFooter: () => binding.dispose() })
  })
  expect(await invokeTabUi(page, 'sheet.operation.rename-sheet')).toBe(false)
  await expect(page.getByRole('textbox', { name: '工作表名称', exact: true })).toHaveCount(0)
  const owner = (await footer.getAttribute('data-ribbon-editor-owner'))!
  expect(await invokeTabUi(page, 'sheet.operation.rename-sheet', { hostId: owner })).toBe(true)
  await page.getByRole('textbox', { name: '工作表名称', exact: true }).press('Escape')
  expect(await page.evaluate(() => (window as Window & { secondFooterRequests: string[] }).secondFooterRequests)).toEqual([])
  await page.evaluate(() => (window as Window & { releaseSecondFooter(): void }).releaseSecondFooter())
  expect(await capture(page)).toEqual(before)
})

test('the footer keeps its swatch token across live highlight palette changes without dirtying the sheet', async ({ page }) => {
  const before = await capture(page), footer = page.getByTestId('sheet-footer')
  const open = footer.getByRole('button', { name: '底栏十字高亮颜色', exact: true })
  const group = page.getByRole('group', { name: '十字高亮颜色', exact: true })
  await open.click()
  const chips = group.getByRole('button')
  await expect(chips).toHaveCount(16)
  await expect.poll(async () => (await chips.first().boundingBox())?.width).toBe(20)
  await expect.poll(async () => {
    const first = (await chips.first().boundingBox())!, next = (await chips.nth(1).boundingBox())!, below = (await chips.nth(8).boundingBox())!
    return [first.width, first.height, next.x - first.x, below.y - first.y]
  }).toEqual([20, 20, 28, 32])
  await chips.nth(8).click()
  await page.evaluate(async () => {
    const path = performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/src/runtime.ts').at(-1)?.name ?? '/src/runtime.ts'
    const { officeAPI } = await import(path) as Runtime
    const next = officeAPI.getCurrentTheme()
    next.highlight.background[9] = { color: '#112233', alpha: 0.42 }
    officeAPI.setTheme(next)
  })
  await open.click()
  await expect(chips.nth(8)).toHaveAttribute('aria-pressed', 'true')
  await expect(chips.nth(8).locator('.sheet-footer-swatch')).toHaveCSS('background-color', 'rgba(17, 34, 51, 0.42)')
  expect(await capture(page)).toEqual(before)
})


test('comment composition protects the draft and a repeated same-turn action publishes once', async ({ page }) => {
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '协作', exact: true }).click()
  await ribbon.getByRole('button', { name: '新建评论', exact: true }).click()
  const modal = page.getByRole('dialog'), editor = modal.getByRole('textbox', { name: '评论内容' })
  await editor.fill('第一行')
  await editor.press('Enter')
  await editor.pressSequentially('second')
  await expect(editor).toHaveValue('第一行\nsecond')
  await editor.dispatchEvent('compositionstart')
  const publish = modal.getByRole('button', { name: '发表评论' })
  await expect(publish).toBeDisabled()
  await editor.press('Escape')
  await expect(modal).toBeVisible()
  await editor.evaluate(node => {
    node.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true }))
    node.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
  })
  await expect(modal).toBeVisible()
  await expect(publish).toBeEnabled()
  const before = await capture(page)
  await publish.evaluate(button => { (button as HTMLElement).click(); (button as HTMLElement).click() })
  await expect(modal.getByRole('textbox', { name: '回复评论' })).toBeVisible()
  const after = await capture(page)
  expect(after.undo).toBe(before.undo + 1)
  expect(after.model.sheets[0]?.cellThreads?.[0]?.root.text).toBe('第一行\nsecond')
  await modal.getByRole('button', { name: '编辑', exact: true }).click()
  const edit = modal.getByRole('textbox', { name: '编辑评论' })
  await expect(edit).toBeFocused()
  expect(await edit.evaluate(node => (node as HTMLTextAreaElement).selectionStart)).toBe('第一行\nsecond'.length)
})

test('a note keeps its multiline draft while composing and saves one transaction', async ({ page }) => {
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '协作', exact: true }).click()
  await ribbon.getByRole('button', { name: '添加批注', exact: true }).click()
  const popup = page.locator('.cell-note-editor'), editor = popup.getByRole('textbox', { name: '批注', exact: true })
  await expect(editor).toBeFocused()
  await editor.dispatchEvent('compositionstart')
  const before = await capture(page)
  await editor.fill('甲\n乙')
  const options = popup.getByRole('button', { name: '批注选项', exact: true })
  await expect(options).toBeDisabled()
  await editor.press('Escape')
  await expect(editor).toHaveValue('甲\n乙')
  await editor.evaluate(node => {
    node.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true }))
    node.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'Escape' }))
  })
  await expect(options).toBeEnabled()
  await options.click()
  const modal = page.getByRole('dialog'), save = modal.getByRole('button', { name: '保存', exact: true })
  await expect(modal.getByRole('textbox', { name: '批注', exact: true })).toHaveValue('甲\n乙')
  await save.evaluate(button => { (button as HTMLElement).click(); (button as HTMLElement).click() })
  await expect(modal).toBeHidden()
  const after = await capture(page)
  expect(after.undo).toBe(before.undo + 1)
  expect(after.model.sheets[0]?.cellNotes?.[0]?.text).toBe('甲\n乙')
})


test('footer crosshair arrows share the eight-column path and Escape returns to the same trigger', async ({ page }) => {
  const before = await capture(page), footer = page.getByTestId('sheet-footer')
  const trigger = footer.getByRole('button', { name: '底栏十字高亮颜色', exact: true })
  const toggle = footer.getByRole('button', { name: '底栏十字高亮', exact: true })
  const group = page.getByRole('group', { name: '十字高亮颜色', exact: true })
  const chips = group.getByRole('button')
  await trigger.press('ArrowUp')
  await expect(chips.first()).toBeFocused()
  await page.keyboard.press('ArrowDown')
  await expect(chips.nth(8)).toBeFocused()
  await page.keyboard.press('ArrowRight')
  await expect(chips.nth(9)).toBeFocused()
  await chips.nth(9).dispatchEvent('keydown', { key: 'ArrowUp', isComposing: true })
  await expect(chips.nth(9)).toBeFocused()
  await page.keyboard.press('Escape')
  await expect(group).toBeHidden()
  await expect(trigger).toBeFocused()
  await expect(toggle).toHaveAttribute('aria-pressed', 'false')
  await trigger.press('Enter')
  await page.keyboard.press('ArrowDown')
  await expect(chips.nth(8)).toBeFocused()
  await page.keyboard.press('Space')
  await expect(group).toBeHidden()
  await expect(toggle).toHaveAttribute('aria-pressed', 'true')
  await trigger.press('ArrowDown')
  await expect(chips.nth(8)).toBeFocused()
  await expect(chips.nth(8)).toHaveAttribute('aria-pressed', 'true')
  expect(await capture(page)).toEqual(before)
})
