import { expect, test, type Page } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'
import type { DocumentModel } from '../../packages/office-studio/src/domain/model'
import type { DocumentLayout } from '../../packages/office-studio/src/features/document/layout/document-layout'
import type { DocumentViewport } from '../../packages/office-studio/src/features/document/rendering/document-scene'
import type { DocumentSelection, DocumentTable } from '../../packages/office-studio/src/features/document/model/document-model'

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

async function seed(page: Page, variant: 'classic' | 'grid', blankFirst = false): Promise<void> {
  await evaluateWorkbench(page, ({ officeAPI }, { variant, blankFirst }) => {
    officeAPI.setRibbonType(variant)
    const document = officeAPI.getActiveDocument()!
    document.insertTable(2, 3, { tableId: 'table-ui-browser', values: [[blankFirst ? '' : 'A', 'B', 'C'], ['D', 'E', 'F']] })
    const source = document.getModel().blocks.find(block => block.id === 'table-ui-browser')!.metadata.table as DocumentTable
    const point = { blockId: 'table-ui-browser', row: 0, col: 0, cellBlockId: source.rows[0]!.cells[0]!.blocks[0]!.id, offset: 0 }
    document.setInputSelection({ anchor: point, focus: point })
  }, { variant, blankFirst })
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
  const family = toolbar.getByLabel('字体', { exact: true }).locator('input'), size = toolbar.getByLabel('字号', { exact: true }).locator('input')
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
  const bottom = panel.getByRole('button', { name: '底端对齐', exact: true })
  await bottom.click()
  await expect(bottom).toBeFocused()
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

  async function firstCellCenter(page: Page, padding = false) {
    return page.locator('.document-scroll').first().evaluate((element, padding) => {
      let component = element.__vueParentComponent
      while (component && component.type?.__name !== 'DocumentCanvasViewport') component = component.parent
      const state = component?.setupState as { editingLayout?: DocumentLayout; viewport?: DocumentViewport } | undefined
      const layout = state?.editingLayout, viewport = state?.viewport
      if (!layout || !viewport || viewport.width > 640 || viewport.width !== element.clientWidth) return null
      const cell = layout.cells.find(entry => entry.tableId === 'table-ui-browser' && entry.row === 0 && entry.columnIndex === 0)
      if (!cell) return null
      const scale = viewport.zoom / 100, rect = element.getBoundingClientRect()
      const origin = viewport.pageAlign === 'start' ? (viewport.pagePaddingX ?? 0) - (layout.pages[0]?.x ?? 0) * scale
        : Math.max(0, (element.clientWidth - layout.width * scale) / 2)
      const x = origin + (cell.x + (padding ? cell.width - 2 : cell.width / 2)) * scale - element.scrollLeft
      const y = (cell.y + cell.height / 2) * scale - element.scrollTop
      return x > 0 && x < viewport.width && y > 0 && y < viewport.height ? { x: rect.left + x, y: rect.top + y } : null
    }, padding)
  }

  async function bodySelection(page: Page) {
    const state = (await snapshot(page)).input as { location?: { kind: string; selection?: DocumentSelection } }
    return state?.location?.kind === 'body' ? state.location.selection : undefined
  }

  test('touching an actual cell selects table then cell and a repeat enters text without a content edit', async ({ page }) => {
    await seed(page, 'grid')
    await page.setViewportSize({ width: 560, height: 850 })
    await expect.poll(() => firstCellCenter(page)).not.toBeNull()
    const before = await snapshot(page), first = (await firstCellCenter(page))!
    await page.touchscreen.tap(first.x, first.y)
    await expect.poll(async () => (await bodySelection(page))?.tableSelection?.kind).toBe('table')
    await expect(tableToolbar(page)).toBeVisible()
    await expect(input(page)).not.toBeFocused()
    const point = (await firstCellCenter(page))!
    await page.touchscreen.tap(point.x, point.y)
    const cell = await bodySelection(page)
    await page.touchscreen.tap(point.x, point.y)
    expect(cell?.tableSelection).toMatchObject({ kind: 'cell', range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } })
    await expect(input(page)).toBeFocused()
    await expect(tableToolbar(page)).toBeHidden()
    const caret = await bodySelection(page)
    expect(caret?.tableSelection).toBeUndefined()
    expect(caret?.focus).toMatchObject({ blockId: 'table-ui-browser', row: 0, col: 0 })
    expect(caret?.focus).toEqual(caret?.anchor)
    const after = await snapshot(page)
    expect(after.model).toEqual(before.model)
    expect(after.undo).toBe(before.undo)
  })

  test('a repeat in empty cell padding focuses its original paragraph without changing history', async ({ page }) => {
    await seed(page, 'grid', true)
    await page.setViewportSize({ width: 560, height: 850 })
    await expect.poll(() => firstCellCenter(page, true)).not.toBeNull()
    const before = await snapshot(page), original = table(before.model).rows[0]!.cells[0]!.blocks[0]!.id
    const center = (await firstCellCenter(page))!
    await page.touchscreen.tap(center.x, center.y)
    await expect.poll(async () => (await bodySelection(page))?.tableSelection?.kind).toBe('table')
    const padding = (await firstCellCenter(page, true))!
    await page.touchscreen.tap(padding.x, padding.y)
    await page.touchscreen.tap(padding.x, padding.y)
    await expect(input(page)).toBeFocused()
    await expect(tableToolbar(page)).toBeHidden()
    const caret = await bodySelection(page), after = await snapshot(page)
    expect(caret?.focus).toMatchObject({ blockId: 'table-ui-browser', row: 0, col: 0, cellBlockId: original, offset: 0 })
    expect(caret?.anchor).toEqual(caret?.focus)
    expect(caret?.tableSelection).toBeUndefined()
    expect(after.undo).toBe(before.undo)
    expect(after.model).toEqual(before.model)
  })

  test('touch on a continuation header selects its physical slice and never edits a repeated paragraph', async ({ page }) => {
    await evaluateWorkbench(page, ({ officeAPI }) => {
      officeAPI.setRibbonType('grid')
      const doc = officeAPI.getActiveDocument()!
      doc.insertTable(80, 2, { tableId: 'table-ui-browser', headerRowCount: 1,
        columnWidths: [108, 108], rowHeights: Array(80).fill(46),
        values: Array.from({ length: 80 }, (_, row) => [`L${row}`, `R${row}`]) })
      const model = doc.getModel(), source = model.blocks.find(block => block.id === 'table-ui-browser')!.metadata.table as DocumentTable
      const point = { blockId: 'table-ui-browser', row: 0, col: 0, cellBlockId: source.rows[0]!.cells[0]!.blocks[0]!.id, offset: 0 }
      doc.setInputSelection({ anchor: point, focus: point })
    })
    await page.setViewportSize({ width: 560, height: 850 })
    const continuation = () => page.locator('.document-scroll').first().evaluate(element => {
      let component = element.__vueParentComponent
      while (component && component.type?.__name !== 'DocumentCanvasViewport') component = component.parent
      const state = component?.setupState as { editingLayout?: DocumentLayout; viewport?: DocumentViewport } | undefined
      const layout = state?.editingLayout, viewport = state?.viewport
      if (!layout || !viewport || viewport.width > 640 || viewport.width !== element.clientWidth) return null
      const header = layout.cells.find(cell => cell.tableId === 'table-ui-browser' && cell.repeatedHeader && cell.columnIndex === 0)
      if (!header) return null
      const rows = layout.cells.filter(cell => cell.tableId === header.tableId && cell.page === header.page
        && cell.column === header.column && !cell.repeatedHeader && cell.columnIndex === 0 && cell.row !== undefined)
      const first = rows[0], last = rows.at(-1)
      if (!first || !last || first.row! <= 1 || last.row! >= 79) return null
      const scale = viewport.zoom / 100, rect = element.getBoundingClientRect()
      const origin = viewport.pageAlign === 'start' ? (viewport.pagePaddingX ?? 0) - (layout.pages[0]?.x ?? 0) * scale
        : Math.max(0, (element.clientWidth - layout.width * scale) / 2)
      const scroll = Math.max(0, header.y * scale - 135)
      if (Math.abs(element.scrollTop - scroll) > 1) { element.scrollTop = scroll; return null }
      if (Math.abs(viewport.scrollTop - element.scrollTop) > 1) return null
      const x = rect.left + origin + (header.x + header.width / 2) * scale - element.scrollLeft
      const y = (cell: DocumentLayout['cells'][number]) => rect.top + (cell.y + cell.height / 2) * scale - element.scrollTop
      return { x, headerY: y(header), bodyY: y(first), page: header.page, first: first.row!, last: last.row! }
    })
    await expect.poll(continuation).not.toBeNull()
    const before = await snapshot(page), start = (await continuation())!
    await page.touchscreen.tap(start.x, start.headerY)
    await expect.poll(async () => (await bodySelection(page))?.tableSelection).toMatchObject({
      tableId: 'table-ui-browser', pageAffinity: start.page, kind: 'range',
      range: { startRow: 0, endRow: start.last, startColumn: 0, endColumn: 1 },
    })
    await expect.poll(continuation).not.toBeNull()
    const repeated = (await continuation())!
    await page.touchscreen.tap(repeated.x, repeated.headerY)
    await page.touchscreen.tap(repeated.x, repeated.headerY)
    await expect(input(page)).not.toBeFocused()
    await expect.poll(async () => ((await snapshot(page)).input as { valid: boolean }).valid).toBe(false)
    await expect(tableToolbar(page)).toBeHidden()
    await input(page).evaluate(element => element.focus())
    await expect(input(page)).not.toBeFocused()
    await page.keyboard.type('stale')
    expect((await snapshot(page)).model).toEqual(before.model)
    await expect.poll(continuation).not.toBeNull()
    const body = (await continuation())!
    await page.touchscreen.tap(body.x, body.bodyY)
    await page.touchscreen.tap(body.x, body.bodyY)
    await expect(input(page)).toBeFocused()
    const caret = await bodySelection(page), after = await snapshot(page)
    expect(caret?.tableSelection).toBeUndefined()
    expect(caret?.focus).toMatchObject({ blockId: 'table-ui-browser', row: body.first, col: 0, pageAffinity: body.page })
    expect(caret?.anchor).toEqual(caret?.focus)
    expect(after.undo).toBe(before.undo)
    expect(after.model).toEqual(before.model)
  })

  test('physical table drawer resizes this canvas, retains selection through insertion and restores it on close', async ({ page }) => {
    await seed(page, 'grid')
    await page.setViewportSize({ width: 560, height: 850 })
    await expect.poll(() => firstCellCenter(page)).not.toBeNull()
    const before = await snapshot(page), first = (await firstCellCenter(page))!
    await page.touchscreen.tap(first.x, first.y)
    const viewport = page.locator('.document-scroll').first()
    const height = () => viewport.evaluate(node => node.clientHeight)
    const full = await height()
    await tableToolbar(page).getByRole('button', { name: '表格布局', exact: true }).tap()
    const layout = page.getByRole('dialog', { name: '表格布局', exact: true })
    await expect(layout).toBeVisible()
    await expect.poll(height).toBeLessThan(full)
    await layout.getByRole('button', { name: '展开表格面板' }).tap()
    await expect.poll(async () => {
      const box = await viewport.boundingBox(), sheet = await layout.boundingBox()
      return !!box && !!sheet && box.height >= full * 0.4 - 1 && box.y + box.height <= sheet.y + 1
    }).toBe(true)
    await layout.getByRole('menuitem', { name: '插入', exact: true }).tap()
    const insert = page.getByRole('dialog', { name: '插入', exact: true })
    await insert.getByRole('menuitem', { name: '在下方插入行', exact: true }).tap()
    // Boundary insertion preserves the original cells, now a range inside a larger table.
    await expect.poll(async () => table((await snapshot(page)).model).rows.length).toBe(4)
    await expect.poll(async () => (await bodySelection(page))?.tableSelection).toMatchObject({
      tableId: 'table-ui-browser', kind: 'range', range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 2 },
    })
    await expect(insert).toBeVisible()
    await insert.getByRole('button', { name: '收起表格面板' }).press('Escape')
    await expect.poll(height).toBe(full)
    expect((await snapshot(page)).undo).toBe(before.undo + 1)
  })

  test('drawer snap and palette navigation keep the cell target and only applying the fill changes history', async ({ page }) => {
    await seed(page, 'grid')
    await page.setViewportSize({ width: 560, height: 850 })
    expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.getTables()[0]!.selectRange({
      startRow: 0, endRow: 0, startColumn: 0, endColumn: 1,
    }))).toBe(true)
    const before = await snapshot(page)
    const open = tableToolbar(page).getByRole('button', { name: '表格样式', exact: true })
    await open.tap()
    await expect(open).toBeHidden()
    const style = page.getByRole('dialog', { name: '表格样式', exact: true })
    await style.getByRole('button', { name: '展开表格面板' }).tap()
    await expect(style.getByRole('button', { name: '收起表格面板' })).toHaveAttribute('aria-expanded', 'true')
    await style.getByRole('tab', { name: '单元格', exact: true }).tap()
    const fill = style.getByRole('button', { name: '背景色', exact: true })
    await fill.tap()
    const palette = page.getByRole('dialog', { name: '背景色', exact: true })
    await palette.getByRole('button', { name: '返回表格样式' }).tap()
    await expect(fill).toBeFocused()
    expect((await snapshot(page)).undo).toBe(before.undo)
    await fill.tap()
    const more = palette.getByRole('button', { name: '更多颜色', exact: true })
    await more.tap()
    const custom = page.locator('.document-table-floating-popup-host .document-color-custom:visible')
    await expect(custom).toBeVisible()
    await custom.getByRole('button', { name: /^取\s*消$/ }).tap()
    await expect(custom).toBeHidden()
    await expect(more).toBeFocused()
    expect((await snapshot(page)).undo).toBe(before.undo)
    await palette.getByRole('button', { name: '#3F83F8', exact: true }).tap()
    await expect.poll(async () => table((await snapshot(page)).model).rows[0]!.cells[0]!.style.fill?.toLowerCase()).toBe('#3f83f8')
    const after = await snapshot(page), painted = table(after.model).rows[0]!.cells
    expect(painted[1]!.style.fill?.toLowerCase()).toBe('#3f83f8')
    expect(painted[2]).toEqual(table(before.model).rows[0]!.cells[2])
    expect(after.undo).toBe(before.undo + 1)
    await palette.getByRole('button', { name: '返回表格样式' }).tap()
    await style.getByRole('button', { name: '收起表格面板' }).tap()
    await style.getByRole('button', { name: '展开表格面板' }).press('Escape')
    await expect(open).toBeVisible()
    await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.undo())
    expect(table((await snapshot(page)).model).rows).toEqual(table(before.model).rows)
  })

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
    const insert = page.getByRole('dialog', { name: '插入', exact: true })
    await insert.getByRole('button', { name: '返回表格布局' }).tap()
    expect((await snapshot(page)).undo).toBe(before.undo + 1)
    await layout.getByRole('menuitem', { name: '插入', exact: true }).tap()
    await insert.getByRole('menuitem', { name: '在下方插入行', exact: true }).tap()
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
  await menu.getByRole('menuitem').filter({ hasText: /^插入$/ }).hover()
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
  await menu.getByRole('menuitem').filter({ hasText: /^删除$/ }).hover()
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
  await menu.getByRole('menuitem').filter({ hasText: /^插入$/ }).hover()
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
    await dialog(page).getByRole('checkbox', { name: '允许跨页拆分同一行 允许', exact: true }).uncheck()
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
    await dialog(page).getByRole('checkbox', { name: '允许跨页拆分同一行 允许', exact: true }).uncheck()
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
    await expect.poll(async () => (await dialog(page).boundingBox())?.width).toBeCloseTo(440, 0)
    await next.focus()
    await expect(next).toBeFocused()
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


test('wide table wheel projects body and hit cells together without changing author data or native scroll', async ({ page }) => {
  await seed(page, 'grid')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const table = officeAPI.getActiveDocument()!.getTables()[0]!
    for (const column of [0, 1, 2]) table.setColumnWidth(column, 800)
  })
  const probe = () => page.locator('.document-scroll').first().evaluate(element => {
    let component = element.__vueParentComponent
    while (component && component.type?.__name !== 'DocumentCanvasViewport') component = component.parent
    const state = component?.setupState as { editingLayout?: DocumentLayout; viewport?: DocumentViewport } | undefined
    const layout = state?.editingLayout, viewport = state?.viewport
    if (!layout || !viewport) return null
    const cell = layout.cells.find(item => item.tableId === 'table-ui-browser' && item.row === 0 && item.columnIndex === 0)
    if (!cell?.clip || cell.width < 700) return null
    const scale = viewport.zoom / 100, box = element.getBoundingClientRect()
    const origin = viewport.pageAlign === 'start' ? (viewport.pagePaddingX ?? 0) - (layout.pages[0]?.x ?? 0) * scale
      : Math.max(0, (element.clientWidth - layout.width * scale) / 2)
    const line = layout.lines.find(item => item.tableCellId === cell.cellId)
    if (!line) return null
    return { x: box.left + origin + (cell.x + 55) * scale - element.scrollLeft,
      y: box.top + (cell.y + cell.height / 2) * scale - element.scrollTop, left: element.scrollLeft, top: element.scrollTop,
      text: line.x * scale, clip: cell.clip.x, cell: cell.x * scale }
  })
  await expect.poll(probe).not.toBeNull()
  const start = (await probe())!, before = await snapshot(page)
  await page.mouse.move(start.x, start.y)
  await page.mouse.wheel(100, 0)
  await expect.poll(async () => (await probe())?.cell).toBeCloseTo(start.cell - 100, 1)
  const after = (await probe())!
  expect(after.text).toBeCloseTo(start.text - 100, 1)
  expect(after.clip).toBe(start.clip)
  expect(after.left).toBe(start.left)
  expect(after.top).toBe(start.top)
  expect(await snapshot(page)).toEqual(before)
})

test('Docs Facade reveals the last cell, clamps negative positions and keeps selection and history intact', async ({ page }) => {
  await seed(page, 'grid')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const table = officeAPI.getActiveDocument()!.getTables()[0]!
    for (const column of [0, 1, 2]) table.setColumnWidth(column, 800)
  })
  const offset = () => page.locator('.document-scroll').first().evaluate(element => {
    let component = element.__vueParentComponent
    while (component && component.type?.__name !== 'DocumentCanvasViewport') component = component.parent
    const state = component?.setupState as { tableWindows?: Map<string, { tableId: string; maxScroll: number; scrollLeft: number }> } | undefined
    const region = [...(state?.tableWindows?.values() ?? [])].find(item => item.tableId === 'table-ui-browser')
    return region && { left: region.scrollLeft, max: region.maxScroll }
  })
  await expect.poll(async () => (await offset())?.max ?? 0).toBeGreaterThan(0)
  const before = await snapshot(page)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.getTables()[0]!.getCell(1, 2)!.ensureColumnsVisible())).toBe(true)
  await expect.poll(async () => (await offset())?.left).toBeCloseTo((await offset())!.max, 2)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.getTables()[0]!.setScrollLeft(-12))).toBe(true)
  await expect.poll(async () => (await offset())?.left).toBe(0)
  expect(await snapshot(page)).toEqual(before)
})


test('holding a wide-table selection at either edge keeps scrolling, release stops without adding an edit', async ({ page }) => {
  await seed(page, 'grid')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const table = officeAPI.getActiveDocument()!.getTables()[0]!
    for (const column of [0, 1, 2]) table.setColumnWidth(column, 800)
  })
  const position = () => page.locator('.document-scroll').first().evaluate(element => {
    let component = element.__vueParentComponent
    while (component && component.type?.__name !== 'DocumentCanvasViewport') component = component.parent
    const state = component?.setupState as { viewport: DocumentViewport; editingLayout: DocumentLayout
      tableWindows: Map<string, { tableId: string; x: number; width: number; scrollLeft: number }> } | undefined
    const region = [...(state?.tableWindows?.values() ?? [])].find(item => item.tableId === 'table-ui-browser')
    if (!region || !state) return null
    const { viewport, editingLayout: layout } = state, scale = viewport.zoom / 100
    const cell = layout.cells.find(item => item.tableId === region.tableId && item.row === 0 && item.columnIndex === 0)
    if (!cell || cell.width < 700) return null
    const box = element.getBoundingClientRect()
    const origin = viewport.pageAlign === 'start' ? (viewport.pagePaddingX ?? 0) - (layout.pages[0]?.x ?? 0) * scale
      : Math.max(0, (element.clientWidth - layout.width * scale) / 2)
    const x = box.left + origin - element.scrollLeft
    return { offset: region.scrollLeft, left: x + region.x * scale + 2, right: x + (region.x + region.width) * scale - 2,
      start: x + (cell.x + 55) * scale, y: box.top + (cell.y + cell.height / 2) * scale - element.scrollTop }
  })
  await expect.poll(position).not.toBeNull()
  const point = (await position())!, before = await snapshot(page)
  await page.mouse.move(point.start, point.y)
  await page.mouse.down()
  try {
    await page.mouse.move(point.right, point.y)
    await expect.poll(async () => (await position())?.offset).toBeGreaterThan(72)
    await page.mouse.move(point.left, point.y)
    await expect.poll(async () => (await position())?.offset).toBe(0)
  } finally { await page.mouse.up() }
  const after = await snapshot(page)
  expect(after.model).toEqual(before.model)
  expect(after.undo).toBe(before.undo)
  expect((await position())?.offset).toBe(0)
})

test('desktop interior insertions use the source row and column and each create one history entry', async ({ page }) => {
  await seed(page, 'grid')
  const original = await snapshot(page)
  const row = page.getByRole('button', { name: '在第 1 行下方插入', exact: true })
  await row.hover()
  expect((await row.boundingBox())!.width).toBeCloseTo(6)
  await row.click()
  await expect.poll(async () => table((await snapshot(page)).model).rows.length).toBe(3)
  const column = page.getByRole('button', { name: '在第 1 列右侧插入', exact: true })
  await column.click()
  await expect.poll(async () => table((await snapshot(page)).model).rows[0]!.cells.length).toBe(4)
  expect((await snapshot(page)).undo).toBe(original.undo + 2)
})

test('row header bottom seam inserts below once and leaves column count unchanged', async ({ page }) => {
  await seed(page, 'classic')
  const original = await snapshot(page)
  const row = page.locator('.table-row-select').first(), box = (await row.boundingBox())!
  await page.mouse.click(box.x + box.width / 2, box.y + box.height - 2)
  await expect.poll(async () => table((await snapshot(page)).model).rows.length).toBe(3)
  const after = await snapshot(page)
  expect(table(after.model).rows[0]!.cells.length).toBe(3)
  expect(after.undo).toBe(original.undo + 1)
})

test('resize hover feedback is transient and never writes to document history', async ({ page }) => {
  await seed(page, 'grid')
  const before = await snapshot(page)
  const row = page.locator('.table-row-resize').first(), column = page.locator('.table-column-resize').first()
  await row.hover()
  await expect(row).toHaveCSS('cursor', 'ns-resize')
  await column.hover()
  await expect(column).toHaveCSS('cursor', 'ew-resize')
  await expect(row).not.toHaveClass(/table-resize-ready/)
  await page.mouse.move(1, 1)
  await expect(page.locator('.table-resize-ready')).toHaveCount(0)
  expect((await snapshot(page)).undo).toBe(before.undo)
})

test('structural bands track only the selected axis and keep labels accessible', async ({ page }) => {
  await seed(page, 'grid')
  const row = page.getByRole('button', { name: '选择第 1 行', exact: true })
  const column = page.getByRole('button', { name: '选择第 2 列', exact: true })
  await expect(row).toHaveAttribute('aria-pressed', 'false')
  await row.click()
  await expect(row).toHaveAttribute('aria-pressed', 'true')
  await expect(column).toHaveAttribute('aria-pressed', 'false')
  await column.click()
  await expect(column).toHaveAttribute('aria-pressed', 'true')
  await expect(row).toHaveAttribute('aria-pressed', 'false')
  await page.getByRole('button', { name: '选择整个表格', exact: true }).click()
  await expect(page.locator('.table-row-select[aria-pressed="true"], .table-column-select[aria-pressed="true"]')).toHaveCount(0)
})

test('resize release with original width, including orthogonal movement, preserves history', async ({ page }) => {
  await seed(page, 'grid')
  const before = await snapshot(page)
  const box = (await page.locator('.table-column-resize').first().boundingBox())!
  const x = box.x + box.width / 2, y = box.y + box.height / 4
  await page.mouse.move(x, y)
  await page.mouse.down()
  await page.mouse.move(x + 14, y)
  await page.mouse.move(x, y + 6)
  await page.mouse.up()
  const after = await snapshot(page)
  expect(after.undo).toBe(before.undo)
  expect(table(after.model)).toEqual(table(before.model))
})


test('one corner handle defers whole-table selection until release and accepts keyboard activation', async ({ page }) => {
  await seed(page, 'classic')
  const before = await snapshot(page), corner = page.getByRole('button', { name: '选择整个表格', exact: true })
  await expect(page.locator('.table-move:not(.table-select)')).toHaveCount(0)
  const box = (await corner.boundingBox())!
  await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2)
  await page.mouse.down()
  await expect(corner).toHaveAttribute('aria-pressed', 'false')
  await page.mouse.up()
  await expect(corner).toHaveAttribute('aria-pressed', 'true')
  await page.getByRole('button', { name: '选择第 1 列', exact: true }).click()
  await expect(corner).toHaveAttribute('aria-pressed', 'false')
  await corner.press('Enter')
  await expect(corner).toHaveAttribute('aria-pressed', 'true')
  expect((await snapshot(page)).undo).toBe(before.undo)
})

test('Escape cancels corner dragging before the offset command or click can change the table', async ({ page }) => {
  await seed(page, 'grid')
  const before = await snapshot(page), corner = page.locator('.table-select').first()
  await corner.hover()
  await page.keyboard.down('Control')
  await page.mouse.down()
  const box = (await corner.boundingBox())!
  await page.mouse.move(box.x + 40, box.y + 32)
  await page.keyboard.press('Escape')
  await page.mouse.up()
  await page.keyboard.up('Control')
  await expect(corner).toHaveAttribute('aria-pressed', 'false')
  const after = await snapshot(page)
  expect(after.undo).toBe(before.undo)
  expect(table(after.model)).toEqual(table(before.model))
})

for (const mode of ['classic', 'grid'] as const) test(`dropdown column type applies directly and undoes once in ${mode}`, async ({ page }) => {
  await seed(page, mode)
  const before = await snapshot(page)
  await ribbon(page).locator('[data-ribbon-item="doc-table-column-type"]:visible').getByRole('button').first().click()
  await page.getByText('下拉列表', { exact: true }).last().click()
  await expect.poll(async () => table((await snapshot(page)).model).columnTypes?.[0]).toEqual({ type: 'dropdown', dropdownOptions: [] })
  await expect(page.getByRole('dialog', { name: '列类型选项' })).toHaveCount(0)
  expect((await snapshot(page)).undo).toBe(before.undo + 1)
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.undo())
  expect(table((await snapshot(page)).model).columnTypes).toEqual(table(before.model).columnTypes)
})


for (const mode of ['classic', 'grid'] as const) test(`checkbox value, focus and undo use the active painted cell in ${mode}`, async ({ page }) => {
  await seed(page, mode)
  await ribbon(page).locator('[data-ribbon-item="doc-table-column-type"]:visible').getByRole('button').first().click()
  await page.getByText('复选框', { exact: true }).last().click()
  const before = await snapshot(page)
  const checkbox = page.getByRole('checkbox', { name: '第 2 行复选框', exact: true })
  await expect(checkbox).toBeVisible()
  await checkbox.click()
  await expect.poll(async () => table((await snapshot(page)).model).rows[1]!.cells[0]!.blocks[0]!.runs[0]!.text).toBe('true')
  await expect(input(page)).toBeFocused()
  expect((await snapshot(page)).undo).toBe(before.undo + 1)
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.undo())
  expect(table((await snapshot(page)).model).rows).toEqual(table(before.model).rows)
})


test('table properties persist explicit zero spacing, clearing and undo as separate edits', async ({ page }) => {
  await seed(page, 'grid')
  const original = await snapshot(page)
  const setSpacing = async (value: string) => {
    expect(await evaluateWorkbench(page, ({ officeAPI }, id) => officeAPI.getActiveDocument()!.executeTableUiCommand(id, { kind: 'table' }), PROPERTIES)).toBe(true)
    const modal = page.getByRole('dialog')
    const field = modal.getByLabel('单元格间距（px）')
    await field.fill(value)
    await field.blur()
    await modal.getByRole('button', { name: /^应\s*用$/ }).click()
    await expect(modal).toBeHidden()
  }
  await setSpacing('0')
  expect(table((await snapshot(page)).model).style?.cellSpacing).toBe(0)
  await setSpacing('')
  const cleared = await snapshot(page)
  expect(table(cleared.model).style?.cellSpacing).toBeUndefined()
  expect(cleared.undo).toBe(original.undo + 2)
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.undo())
  expect(table((await snapshot(page)).model).style?.cellSpacing).toBe(0)
})
