import { expect, test, type Page } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'
import type { DocumentModel } from '../../packages/office-studio/src/domain/model'
import type { DocumentTable } from '../../packages/office-studio/src/features/document/model/document-model'

// Deferred 1.6.3 UI/Facade drafts using the existing shared Workbench server.
const PROPERTIES = 'doc.operation.open-table-properties' as const
const FLOATING = 'docs-table-ui.operation.toggle-floating-toolbar' as const
const ribbon = (page: Page) => page.getByTestId('workbench-ribbon')
const input = (page: Page) => page.getByLabel('文档文字输入', { exact: true })
const dialog = (page: Page) => page.getByRole('dialog', { name: '行高与跨页', exact: true })
const floating = (page: Page) => ribbon(page).locator('[data-ribbon-item="doc-table-floating-toolbar"]:visible').getByRole('button')
const tableToolbar = (page: Page) => page.getByRole('toolbar', { name: '表格浮动工具栏', exact: true })
const contextMenu = (page: Page) => page.locator('.document-context-menu:visible')
const table = (model: DocumentModel): DocumentTable => model.blocks.find(block => block.id === 'table-ui-browser')!.metadata.table as DocumentTable

async function seed(page: Page, variant: 'classic' | 'grid'): Promise<void> {
  await evaluateWorkbench(page, ({ officeAPI }, variant) => {
    officeAPI.setRibbonType(variant)
    const document = officeAPI.getActiveDocument()!
    document.insertTable(2, 3, { tableId: 'table-ui-browser', values: [['A', 'B', 'C'], ['D', 'E', 'F']] })
    const source = document.getModel().blocks.find(block => block.id === 'table-ui-browser')!.metadata.table as DocumentTable
    const point = { blockId: 'table-ui-browser', row: 0, col: 0, cellBlockId: source.rows[0]!.cells[0]!.blocks[0]!.id, offset: 0 }
    document.setInputSelection({ anchor: point, focus: point })
  }, variant)
  await expect(ribbon(page).getByRole('tab', { name: '表格', exact: true })).toBeVisible()
}
async function snapshot(page: Page) {
  return evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const document = officeAPI.getActiveDocument()!
    return JSON.parse(JSON.stringify({ model: document.getModel(), input: document.getInputState(),
      undo: studio.editor.history.units[document.id]?.undo.length ?? 0 })) as { model: DocumentModel; input: unknown; undo: number }
  })
}
async function openProperties(page: Page): Promise<boolean> {
  return evaluateWorkbench(page, ({ officeAPI }, id) => officeAPI.getActiveDocument()!.executeTableUiCommand(id, { kind: 'row' }), PROPERTIES)
}

test.beforeEach(async ({ page }) => {
  await page.setViewportSize({ width: 1800, height: 1000 })
  await page.goto('/')
  await page.getByRole('tab', { name: '文档', exact: true }).click()
  await expect(page.getByRole('region', { name: '文档画布编辑区', exact: true })).toBeVisible()
})

test('floating table tools use the structural selection and merge or split through one history operation', async ({ page }) => {
  await seed(page, 'grid')
  const toolbar = tableToolbar(page), original = await snapshot(page)
  expect(await evaluateWorkbench(page, ({ officeAPI }, id) => officeAPI.getActiveDocument()!.executeTableUiCommand(id), FLOATING)).toBe(true)
  await expect(toolbar).toBeHidden()
  const selectRange = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.getTables()[0]!.selectRange({
    startRow: 0, endRow: 0, startColumn: 0, endColumn: 1,
  }))
  expect(await selectRange()).toBe(true)
  await expect(toolbar).toBeVisible()
  await expect(toolbar.getByRole('button', { name: '删除行', exact: true })).toHaveCount(0)
  await toolbar.getByRole('button', { name: '合并单元格', exact: true }).click()
  await expect.poll(async () => table((await snapshot(page)).model).rows[0]!.cells[0]!.colSpan).toBe(2)
  expect((await snapshot(page)).undo).toBe(original.undo + 1)
  await expect(input(page)).toBeFocused()
  expect(await selectRange()).toBe(true)
  await toolbar.getByRole('button', { name: '拆分单元格', exact: true }).click()
  await expect.poll(async () => table((await snapshot(page)).model).rows[0]!.cells.length).toBe(3)
  expect((await snapshot(page)).undo).toBe(original.undo + 2)
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.undo())
  expect(table((await snapshot(page)).model).rows[0]!.cells[0]!.colSpan).toBe(2)
})

test('only row or column kinds expose floating deletion and the actual content command lock is enforced', async ({ page }) => {
  await seed(page, 'classic')
  expect(await evaluateWorkbench(page, ({ officeAPI }, id) => officeAPI.getActiveDocument()!.executeTableUiCommand(id), FLOATING)).toBe(true)
  const toolbar = tableToolbar(page), depth = (await snapshot(page)).undo
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.getTables()[0]!.selectRow(1))).toBe(true)
  await expect(toolbar.getByRole('button', { name: '删除列', exact: true })).toHaveCount(0)
  const deleteRow = toolbar.getByRole('button', { name: '删除行', exact: true })
  await deleteRow.hover()
  await expect(page.getByRole('button', { name: '选择第 2 行', exact: true })).toHaveClass(/table-header-delete-preview/)
  await expect(page.getByRole('button', { name: '选择第 1 行', exact: true })).not.toHaveClass(/table-header-delete-preview/)
  expect((await snapshot(page)).undo).toBe(depth)
  await deleteRow.click()
  await expect.poll(async () => table((await snapshot(page)).model).rows.length).toBe(1)
  expect((await snapshot(page)).undo).toBe(depth + 1)

  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.getTables()[0]!.selectColumn(1))).toBe(true)
  const deleteColumn = toolbar.getByRole('button', { name: '删除列', exact: true })
  await expect(deleteColumn).toBeEnabled()
  await expect(toolbar.getByRole('button', { name: '删除行', exact: true })).toHaveCount(0)
  await evaluateWorkbench(page, ({ studio }) => {
    studio.acquireCommandLock(['doc.command.table-delete-columns'], { id: 'floating-column-lock', message: '列删除已锁定' }, { unitId: studio.activeDocumentId })
  })
  await expect(deleteColumn).toBeDisabled()
  await expect(page.locator('.table-header-delete-preview')).toHaveCount(0)
  expect(table((await snapshot(page)).model).rows[0]!.cells.length).toBe(3)
  expect((await snapshot(page)).undo).toBe(depth + 1)
})

test('floating toolbar owns its dropdown and reads back the active paragraph style of the top-left cell', async ({ page }) => {
  await seed(page, 'grid')
  expect(await evaluateWorkbench(page, ({ officeAPI }, id) => officeAPI.getActiveDocument()!.executeTableUiCommand(id), FLOATING)).toBe(true)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.getTables()[0]!.selectRange({
    startRow: 0, endRow: 1, startColumn: 0, endColumn: 1,
  }))).toBe(true)
  const before = await snapshot(page), toolbar = tableToolbar(page)
  const style = toolbar.locator('.table-floating-style')
  await expect(style).toContainText('正文')
  await style.click()
  const options = page.locator('.document-table-floating-popup-host .ant-select-dropdown:visible')
  await expect(options).toBeVisible()
  await options.getByText('标题 2', { exact: true }).click()
  await expect(style).toContainText('标题 2')
  const after = await snapshot(page)
  expect(after.undo).toBe(before.undo + 1)
  expect(table(after.model).rows[0]!.cells[0]!.blocks[0]!.metadata.namedStyleType).toBe('heading2')
  expect(table(after.model).rows[0]!.cells[1]).toEqual(table(before.model).rows[0]!.cells[1])
  expect(table(after.model).rows[1]).toEqual(table(before.model).rows[1])
  await style.click()
  await options.getByText('编号列表', { exact: true }).click()
  await expect(style).toContainText('编号列表')
  const listed = await snapshot(page)
  expect(table(listed.model).rows[0]!.cells[0]!.blocks[0]!.list?.preset).toBe('ORDER_LIST')
  expect(table(listed.model).rows[0]!.cells[1]).toEqual(table(before.model).rows[0]!.cells[1])
  expect(listed.undo).toBe(after.undo + 1)
  await expect(input(page)).toBeFocused()
  await ribbon(page).getByRole('tab', { name: '表格', exact: true }).click()
  await expect(toolbar).toBeHidden()
  expect((await snapshot(page)).undo).toBe(listed.undo)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.getTables()[0]!.selectColumn(1))).toBe(true)
  await expect(toolbar).toBeVisible()
})

test('floating table font and size inputs format the entire selection, with one history step each', async ({ page }) => {
  await seed(page, 'classic')
  expect(await evaluateWorkbench(page, ({ officeAPI }, id) => officeAPI.getActiveDocument()!.executeTableUiCommand(id), FLOATING)).toBe(true)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.getTables()[0]!.selectRange({
    startRow: 0, endRow: 0, startColumn: 0, endColumn: 1,
  }))).toBe(true)
  const toolbar = tableToolbar(page), before = await snapshot(page)
  const family = toolbar.getByLabel('字体', { exact: true }), size = toolbar.getByLabel('字号', { exact: true })
  await family.fill('Verdana')
  await family.press('Enter')
  await expect(family).toHaveValue('Verdana')
  await size.fill('17.5')
  await size.press('Enter')
  await expect(size).toHaveValue('17.5')
  const after = await snapshot(page), beforeRow = table(before.model).rows[0]!, afterRow = table(after.model).rows[0]!
  for (const cell of afterRow.cells.slice(0, 2)) {
    expect(cell.blocks[0]!.runs[0]!.fontFamily).toBe('Verdana')
    expect(cell.blocks[0]!.runs[0]!.fontSize).toBe(17.5)
  }
  expect(afterRow.cells[2]).toEqual(beforeRow.cells[2])
  expect(after.undo).toBe(before.undo + 2)
  await expect(input(page)).toBeFocused()
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.undo())
  const undone = table((await snapshot(page)).model).rows[0]!.cells[0]!.blocks[0]!.runs[0]!
  expect(undone.fontFamily).toBe('Verdana')
  expect(undone.fontSize).toBe(beforeRow.cells[0]!.blocks[0]!.runs[0]!.fontSize)
})

test('floating border fields keep their parent open and applying a preset replaces inactive edges', async ({ page }) => {
  await seed(page, 'grid')
  expect(await evaluateWorkbench(page, ({ officeAPI }, id) => officeAPI.getActiveDocument()!.executeTableUiCommand(id), FLOATING)).toBe(true)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.getTables()[0]!.selectRange({
    startRow: 0, endRow: 0, startColumn: 0, endColumn: 1,
  }))).toBe(true)
  const before = await snapshot(page)
  const button = tableToolbar(page).getByRole('button', { name: '表格边框', exact: true })
  await button.click()
  const panel = page.getByRole('group', { name: '表格边框', exact: true })
  await expect(panel).toBeVisible()
  await expect(panel.locator('.document-table-border-presets button')).toHaveCount(10)
  await panel.getByLabel('边框宽度', { exact: true }).click()
  await panel.locator('.ant-select-dropdown:visible').getByText('2.25 pt', { exact: true }).click()
  await expect(button).toHaveAttribute('aria-expanded', 'true')
  await panel.getByLabel('边框样式', { exact: true }).click()
  await panel.locator('.ant-select-dropdown:visible').getByText('虚线', { exact: true }).click()
  await expect(panel).toBeVisible()
  const styled = await snapshot(page)
  expect(styled.undo).toBe(before.undo + 2)
  for (const cell of table(styled.model).rows[0]!.cells.slice(0, 2)) {
    expect(cell.style.borders?.top?.width).toBe(3)
    expect(cell.style.borders?.top?.style).toBe('dash')
  }
  await panel.getByRole('button', { name: '上边框', exact: true }).click()
  await expect(panel).toBeHidden()
  await expect(input(page)).toBeFocused()
  const after = await snapshot(page), cells = table(after.model).rows[0]!.cells
  expect(after.undo).toBe(before.undo + 3)
  for (const cell of cells.slice(0, 2)) {
    expect(cell.style.borders?.top?.width).toBe(1)
    expect(cell.style.borders?.top?.style).toBe('solid')
    expect(cell.style.borders?.bottom?.width).toBe(0)
  }
  expect(cells[2]!.blocks).toEqual(table(before.model).rows[0]!.cells[2]!.blocks)
})

test('floating paragraph format panel remains open across text and alignment changes and returns Escape focus', async ({ page }) => {
  await seed(page, 'classic')
  expect(await evaluateWorkbench(page, ({ officeAPI }, id) => officeAPI.getActiveDocument()!.executeTableUiCommand(id), FLOATING)).toBe(true)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.getTables()[0]!.selectRange({
    startRow: 0, endRow: 0, startColumn: 0, endColumn: 1,
  }))).toBe(true)
  const before = await snapshot(page), button = tableToolbar(page).getByRole('button', { name: '文字格式', exact: true })
  await button.click()
  const panel = page.getByRole('group', { name: '文字格式', exact: true })
  const bold = panel.getByRole('button', { name: '粗体', exact: true })
  await bold.click()
  await expect(bold).toHaveAttribute('aria-pressed', 'true')
  await panel.getByRole('button', { name: '两端对齐', exact: true }).click()
  await panel.getByRole('button', { name: '底端对齐', exact: true }).click()
  await expect(panel).toBeVisible()
  await page.keyboard.press('Escape')
  await expect(panel).toBeHidden()
  await expect(button).toBeFocused()
  const after = await snapshot(page), cells = table(after.model).rows[0]!.cells
  expect(after.undo).toBe(before.undo + 3)
  for (const cell of cells.slice(0, 2)) {
    expect(cell.blocks[0]!.runs[0]!.bold).toBe(true)
    expect(cell.blocks[0]!.style.align).toBe('justify')
    expect(cell.style.verticalAlign).toBe('bottom')
  }
  expect(cells[2]).toEqual(table(before.model).rows[0]!.cells[2])
})

test.describe('touch table tools', () => {
  test.use({ hasTouch: true })

  test('narrow table selection opens style and layout drawers with the same table commands', async ({ page }) => {
    await seed(page, 'grid')
    await page.setViewportSize({ width: 560, height: 850 })
    expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.getTables()[0]!.selectRange({
      startRow: 0, endRow: 0, startColumn: 0, endColumn: 0,
    }))).toBe(true)
    const before = await snapshot(page), toolbar = tableToolbar(page)
    await toolbar.getByRole('button', { name: '表格样式', exact: true }).tap()
    const style = page.getByRole('dialog', { name: '表格样式', exact: true })
    await style.getByRole('tab', { name: '单元格', exact: true }).tap()
    const align = style.getByRole('button', { name: '底端对齐', exact: true })
    await align.tap()
    await expect(align).toHaveAttribute('aria-pressed', 'true')
    const changed = await snapshot(page)
    expect(table(changed.model).rows[0]!.cells[0]!.style.verticalAlign).toBe('bottom')
    expect(table(changed.model).rows[0]!.cells[1]!.style.verticalAlign).toBe(table(before.model).rows[0]!.cells[1]!.style.verticalAlign)
    expect(changed.undo).toBe(before.undo + 1)
    await align.press('Escape')
    await expect(style).toBeHidden()
    await expect(input(page)).toBeFocused()

    await toolbar.getByRole('button', { name: '表格布局', exact: true }).tap()
    const layout = page.getByRole('dialog', { name: '表格布局', exact: true })
    await layout.getByRole('menuitem', { name: '插入', exact: true }).tap()
    await layout.getByRole('menuitem', { name: '在下方插入行', exact: true }).tap()
    await expect.poll(async () => table((await snapshot(page)).model).rows.length).toBe(3)
    expect((await snapshot(page)).undo).toBe(before.undo + 2)
  })
})

test('table header context actions clear the selected cells or delete their row through separate commands', async ({ page }) => {
  await seed(page, 'grid')
  const before = await snapshot(page), menu = contextMenu(page)
  const header = page.getByRole('button', { name: '选择第 2 行', exact: true })
  await header.click({ button: 'right' })
  await expect(menu).toBeVisible()
  await expect(menu.getByRole('menuitem', { name: '段落设置', exact: true })).toHaveCount(0)
  await menu.getByRole('menuitem', { name: '插入', exact: true }).hover()
  const insert = menu.getByRole('menuitem', { name: '在上方插入行', exact: true })
  await expect(insert).toBeEnabled()
  await menu.getByRole('menuitem', { name: '清除文本内容', exact: true }).click()
  const rowText = (model: DocumentModel, row: number) => table(model).rows[row]!.cells.map(cell => cell.blocks.flatMap(block => block.runs).map(run => run.text).join(''))
  await expect.poll(async () => rowText((await snapshot(page)).model, 1)).toEqual(['', '', ''])
  expect(rowText((await snapshot(page)).model, 0)).toEqual(['A', 'B', 'C'])
  expect((await snapshot(page)).undo).toBe(before.undo + 1)
  await expect(input(page)).toBeFocused()
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.undo())
  await expect.poll(async () => rowText((await snapshot(page)).model, 1)).toEqual(['D', 'E', 'F'])

  await header.click({ button: 'right' })
  await menu.getByRole('menuitem', { name: '删除', exact: true }).hover()
  const deleteRow = menu.getByRole('menuitem', { name: /^(删除行|删除所选行)$/ })
  await expect(deleteRow).toBeEnabled()
  await deleteRow.click()
  await expect(menu).toBeHidden()
  await expect.poll(async () => table((await snapshot(page)).model).rows.length).toBe(1)
  expect((await snapshot(page)).undo).toBe(before.undo + 1)
  await expect(input(page)).toBeFocused()
})

test('a table context submenu closes when its input selection changes', async ({ page }) => {
  await seed(page, 'classic')
  const menu = contextMenu(page)
  await page.getByRole('button', { name: '选择第 2 行', exact: true }).click({ button: 'right' })
  await menu.getByRole('menuitem', { name: '插入', exact: true }).hover()
  await expect(menu.getByRole('menuitem', { name: '在上方插入行', exact: true })).toBeVisible()
  const before = await snapshot(page)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.getTables()[0]!.selectColumn(1))).toBe(true)
  await expect(menu).toBeHidden()
  const after = await snapshot(page)
  expect(after.model).toEqual(before.model)
  expect(after.undo).toBe(before.undo)
})

test('content control tools take priority within tables and respect a manually chosen ordinary Ribbon tab', async ({ page }) => {
  await seed(page, 'grid')
  const tabs = ribbon(page), tableTab = tabs.getByRole('tab', { name: '表格', exact: true })
  const controlTab = tabs.getByRole('tab', { name: '内容控件', exact: true })
  const insert = tabs.getByRole('tab', { name: '插入', exact: true })
  const selectCellText = (column: number, addControl = false) => evaluateWorkbench(page, ({ officeAPI }, args) => {
    const document = officeAPI.getActiveDocument()!
    const table = document.getModel().blocks.find(block => block.id === 'table-ui-browser')!.metadata.table as DocumentTable
    const blockId = table.rows[0]!.cells[args.column]!.blocks[0]!.id
    if (args.addControl) document.addContentControl({ id: 'table-ribbon-control', blockId, type: 'text', startOffset: 0, endOffset: 1 })
    const point = { blockId: 'table-ui-browser', row: 0, col: args.column, cellBlockId: blockId, offset: 0 }
    return document.setInputSelection({ anchor: point, focus: { ...point, offset: 1 } })
  }, { column, addControl })
  expect(await selectCellText(0, true)).toBe(true)
  await expect(controlTab).toHaveAttribute('aria-selected', 'true')
  await expect(tableTab).toBeVisible()
  await insert.click()
  expect(await selectCellText(1)).toBe(true)
  await expect(controlTab).toBeHidden()
  await expect(insert).toHaveAttribute('aria-selected', 'true')
  expect(await selectCellText(0)).toBe(true)
  await expect(controlTab).toHaveAttribute('aria-selected', 'true')
  expect(await selectCellText(1)).toBe(true)
  await expect(tableTab).toHaveAttribute('aria-selected', 'true')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => {
    const document = officeAPI.getActiveDocument()!
    const point = { blockId: document.getModel().blocks.find(block => block.type === 'paragraph')!.id, offset: 0 }
    return document.setInputSelection({ anchor: point, focus: point })
  })).toBe(true)
  await expect(tableTab).toBeHidden()
  await expect(insert).toHaveAttribute('aria-selected', 'true')
})

test('pin header sets the prefix through the selected row and records a single table history entry', async ({ page }) => {
  await seed(page, 'grid')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.getTables()[0]!.selectRow(1))).toBe(true)
  const before = await snapshot(page)
  await ribbon(page).getByRole('tab', { name: '表格', exact: true }).click()
  const pin = ribbon(page).locator('[data-ribbon-item="doc-table-header"]:visible').getByRole('button', { name: '固定表头', exact: true })
  await pin.click()
  await expect.poll(async () => table((await snapshot(page)).model).headerRowCount).toBe(2)
  await expect(input(page)).toBeFocused()
  expect((await snapshot(page)).undo).toBe(before.undo + 1)
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.undo())
  expect(table((await snapshot(page)).model).headerRowCount).toBe(table(before.model).headerRowCount)
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.redo())
  expect(table((await snapshot(page)).model).headerRowCount).toBe(2)
})

for (const variant of ['classic', 'grid'] as const) {
  test(`${variant} public table properties preserve their target, apply one edit and restore Canvas focus`, async ({ page }) => {
    await seed(page, variant)
    const before = await snapshot(page)
    expect(await openProperties(page)).toBe(true)
    await expect(dialog(page)).toBeVisible()
    expect(await snapshot(page)).toEqual(before)
    await dialog(page).getByRole('checkbox', { name: '允许', exact: true }).uncheck()
    await dialog(page).getByRole('button', { name: /^应\s*用$/ }).click()
    await expect(dialog(page)).toBeHidden()
    await expect(input(page)).toBeFocused()
    const applied = await snapshot(page)
    expect(table(applied.model).rows[0]!.allowSplit).toBe(false)
    expect(applied.undo).toBe(before.undo + 1)
    await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.undo())
    expect((await snapshot(page)).model).toEqual(before.model)
    await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.redo())
    expect((await snapshot(page)).model).toEqual(applied.model)
  })

  test(`${variant} the upstream floating-toolbar command and legacy alias share one view preference`, async ({ page }) => {
    await seed(page, variant)
    await ribbon(page).getByRole('tab', { name: '表格', exact: true }).click()
    const before = await snapshot(page)
    expect(await evaluateWorkbench(page, ({ officeAPI }, id) => officeAPI.getActiveDocument()!.executeTableUiCommand(id), FLOATING)).toBe(true)
    await expect(floating(page)).toHaveAttribute('aria-pressed', 'true')
    expect(await snapshot(page)).toEqual(before)
    expect(await evaluateWorkbench(page, ({ studio }) => studio.executeCommandSync('doc.operation.toggle-table-floating-toolbar'))).toBe(true)
    await expect(floating(page)).toHaveAttribute('aria-pressed', 'false')
    expect(await snapshot(page)).toEqual(before)
  })

  test(`${variant} a table content command lock disables the properties draft without dropping it`, async ({ page }) => {
    await seed(page, variant)
    const before = await snapshot(page)
    expect(await openProperties(page)).toBe(true)
    await dialog(page).getByRole('checkbox', { name: '允许', exact: true }).uncheck()
    const apply = dialog(page).getByRole('button', { name: /^应\s*用$/ })
    await expect(apply).toBeEnabled()
    await evaluateWorkbench(page, ({ studio }) => {
      studio.acquireCommandLock(['doc.command.table-resize-row'], { id: 'table-ui-content-lock', message: '行属性已锁定' }, { unitId: studio.activeDocumentId })
    })
    await expect(apply).toBeDisabled(); await expect(dialog(page)).toBeVisible()
    await dialog(page).getByRole('button', { name: /^取\s*消$/ }).click()
    await expect(dialog(page)).toBeHidden()
    expect(await snapshot(page)).toEqual(before)
  })

  test(`${variant} a changed table caret closes the old properties window without taking focus from the new tab`, async ({ page }) => {
    await seed(page, variant)
    expect(await openProperties(page)).toBe(true)
    await expect(dialog(page)).toBeVisible()
    const next = ribbon(page).getByRole('tab', { name: '插入', exact: true })
    await next.focus()
    const before = await snapshot(page)
    await evaluateWorkbench(page, ({ officeAPI }) => {
      const document = officeAPI.getActiveDocument()!, source = document.getModel().blocks.find(block => block.id === 'table-ui-browser')!.metadata.table as DocumentTable
      const point = { blockId: 'table-ui-browser', row: 1, col: 1, cellBlockId: source.rows[1]!.cells[1]!.blocks[0]!.id, offset: 0 }
      document.setInputSelection({ anchor: point, focus: point })
    })
    await expect(dialog(page)).toBeHidden(); await expect(next).toBeFocused()
    const changed = await snapshot(page)
    expect(changed.model).toEqual(before.model); expect(changed.undo).toBe(before.undo)
  })
}

test('canceling the registered properties command leaves the window and history unchanged', async ({ page }) => {
  await seed(page, 'grid')
  await evaluateWorkbench(page, ({ studio }) => studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === 'doc.operation.open-table-properties') event.cancel = true
  }))
  const before = await snapshot(page)
  expect(await openProperties(page)).toBe(false)
  await expect(dialog(page)).toBeHidden()
  expect(await snapshot(page)).toEqual(before)
})

test('both public floating-toolbar IDs obey the same unit lock from the Ribbon and API', async ({ page }) => {
  await seed(page, 'classic')
  await ribbon(page).getByRole('tab', { name: '表格', exact: true }).click()
  await evaluateWorkbench(page, ({ studio }) => {
    studio.acquireCommandLock(['doc.operation.toggle-table-floating-toolbar'], { id: 'table-ui-preference-lock', message: '浮动工具栏已锁定' }, { unitId: studio.activeDocumentId })
  })
  const before = await snapshot(page)
  await expect(floating(page)).toBeDisabled()
  expect(await evaluateWorkbench(page, ({ officeAPI }, id) => officeAPI.getActiveDocument()!.executeTableUiCommand(id), FLOATING)).toBe(false)
  expect(await snapshot(page)).toEqual(before)
})

test('closing the owning document releases its old properties window and callback', async ({ page }) => {
  await seed(page, 'grid')
  expect(await openProperties(page)).toBe(true)
  await expect(dialog(page)).toBeVisible()
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const document = officeAPI.getActiveDocument()!, id = document.id, saved = document.save()
    officeAPI.disposeUnit(id)
    officeAPI.createDocument(saved)
  })
  await expect(dialog(page)).toBeHidden()
  await expect(page.getByRole('region', { name: '文档画布编辑区', exact: true })).toBeVisible()
  expect((await snapshot(page)).undo).toBe(0)
})
