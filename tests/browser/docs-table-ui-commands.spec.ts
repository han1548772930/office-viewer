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
