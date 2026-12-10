import { expect, test, type Page } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

// Deferred 1.6.3 drafts: use the shared Workbench service in the final browser queue.
const ribbon = (page: Page) => page.getByTestId('workbench-ribbon')
const button = (page: Page, id: string) => ribbon(page).locator(`[data-ribbon-item="${id}"]:visible`).getByRole('button')
const properties = (page: Page) => page.getByRole('dialog', { name: '内容控件属性', exact: true })

async function seed(page: Page, variant: 'classic' | 'grid', picture = false): Promise<string> {
  return evaluateWorkbench(page, ({ officeAPI }, { variant, picture }) => {
    officeAPI.setRibbonType(variant)
    const document = officeAPI.getActiveDocument()!
    const blockId = document.appendParagraph(picture ? 'P' : 'AvalueZ').getInfo().blockId
    if (picture) document.addContentControl({ id: 'selected-picture', type: 'picture', blockId, startOffset: 0, endOffset: 1,
      alias: 'Picture', value: 'P', placeholder: 'Choose picture', lock: 'unlocked' })
    else {
      document.addContentControl({ id: 'selected-parent', type: 'richText', blockId, startOffset: 0, endOffset: 7, alias: 'Parent', lock: 'unlocked' })
      document.addContentControl({ id: 'selected-child', type: 'text', blockId, startOffset: 1, endOffset: 6,
        alias: 'Child', parentId: 'selected-parent', lock: 'unlocked' })
    }
    document.setInputSelection({ anchor: { blockId, offset: picture ? 0 : 1 }, focus: { blockId, offset: picture ? 1 : 6 } })
    return blockId
  }, { variant, picture })
}
async function snapshot(page: Page) {
  return evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const document = officeAPI.getActiveDocument()!
    return JSON.parse(JSON.stringify({ model: document.getModel(), input: document.getInputState(),
      undo: studio.editor.history.units[document.id]?.undo.length ?? 0 }))
  })
}
test.beforeEach(async ({ page }) => {
  await page.setViewportSize({ width: 1800, height: 1000 })
  await page.goto('/')
  await page.getByRole('tab', { name: '文档', exact: true }).click()
  await expect(page.getByRole('region', { name: '文档画布编辑区', exact: true })).toBeVisible()
})

for (const variant of ['classic', 'grid'] as const) {
  test(`${variant} selected-control properties open without history and save through one existing content command`, async ({ page }) => {
    await seed(page, variant)
    await ribbon(page).getByRole('tab', { name: '内容控件', exact: true }).click()
    const before = await snapshot(page)
    await button(page, 'doc-controls-properties').click()
    await expect(properties(page)).toBeVisible()
    expect(await snapshot(page)).toEqual(before)
    await properties(page).getByLabel('标题', { exact: true }).fill('Reviewed child')
    await properties(page).getByRole('button', { name: /^保\s*存$/ }).click()
    await expect(properties(page)).toBeHidden()
    await expect.poll(async () => (await snapshot(page)).model.contentControls.find((control: { id: string }) => control.id === 'selected-child').alias)
      .toBe('Reviewed child')
    expect((await snapshot(page)).undo).toBe(before.undo + 1)
    await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.undo())
    expect((await snapshot(page)).model).toEqual(before.model)
    await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.redo())
    expect((await snapshot(page)).model.contentControls.find((control: { id: string }) => control.id === 'selected-child').alias).toBe('Reviewed child')
  })

  test(`${variant} parent selection changes only the checked input range and parent context`, async ({ page }) => {
    const blockId = await seed(page, variant)
    await ribbon(page).getByRole('tab', { name: '内容控件', exact: true }).click()
    const before = await snapshot(page)
    await button(page, 'doc-controls-select-parent').click()
    await expect.poll(async () => (await snapshot(page)).input.location.selection).toEqual({
      anchor: { blockId, offset: 0 }, focus: { blockId, offset: 7 },
    })
    const selected = await snapshot(page)
    expect(selected.input.generation).toBe(before.input.generation + 1)
    expect(selected.model).toEqual(before.model); expect(selected.undo).toBe(before.undo)
    await expect(button(page, 'doc-controls-select-parent')).toBeDisabled()
    await button(page, 'doc-controls-properties').click()
    await expect(properties(page).getByLabel('标题', { exact: true })).toHaveValue('Parent')
    await page.keyboard.press('Escape')
    await expect(properties(page)).toBeHidden()
    expect(await snapshot(page)).toEqual(selected)
  })

  test(`${variant} the public picture UI command opens the selected field and cancel preserves its history`, async ({ page }) => {
    await seed(page, variant, true)
    await ribbon(page).getByRole('tab', { name: '内容控件', exact: true }).click()
    const before = await snapshot(page)
    expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!
      .executeContentControlCommand('doc.command.change-selected-sdt-picture', { controlId: 'selected-picture' }))).toBe(true)
    const image = page.getByRole('dialog').filter({ has: page.getByLabel('图片地址', { exact: true }) })
    await expect(image).toBeVisible()
    expect(await snapshot(page)).toEqual(before)
    await image.getByRole('button', { name: /^取\s*消$/ }).click()
    await expect(image).toBeHidden()
    expect(await snapshot(page)).toEqual(before)
  })
}

test('canceling the stable properties command keeps both the dialog and content history untouched', async ({ page }) => {
  await seed(page, 'grid')
  await evaluateWorkbench(page, ({ studio }) => {
    studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'doc.command.open-selected-sdt-properties') event.cancel = true })
  })
  await ribbon(page).getByRole('tab', { name: '内容控件', exact: true }).click()
  const before = await snapshot(page)
  await button(page, 'doc-controls-properties').click()
  await expect(properties(page)).toBeHidden()
  expect(await snapshot(page)).toEqual(before)
})

test('canceling the inner input operation also cancels parent selection from the Ribbon', async ({ page }) => {
  await seed(page, 'classic')
  await evaluateWorkbench(page, ({ studio }) => {
    studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'doc.operation.set-input-selection') event.cancel = true })
  })
  await ribbon(page).getByRole('tab', { name: '内容控件', exact: true }).click()
  const before = await snapshot(page)
  await button(page, 'doc-controls-select-parent').click()
  expect(await snapshot(page)).toEqual(before)
  await expect(button(page, 'doc-controls-select-parent')).toBeEnabled()
})
