import { expect, test, type Page } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

const popup = (page: Page) => page.locator('.cell-note-editor')
const area = (page: Page) => popup(page).getByRole('textbox', { name: '批注', exact: true })
function snapshot(page: Page) {
  return evaluateWorkbench(page, ({ studio }) => {
    const unitId = studio.activeWorkbookId, book = studio.getWorkbookModel(unitId)!
    return { notes: book.sheets[0]!.cellNotes?.map(n => [n.row, n.col, n.text, n.visible]) ?? [],
      undo: studio.editor.history.units[unitId]!.undo.length, revision: studio.getWorkbookRevision(unitId) }
  })
}
function open(page: Page, row = 0, col = 0) {
  return evaluateWorkbench(page, ({ studio }, cell) => {
    const unitId = studio.activeWorkbookId, sheetId = studio.getWorkbookModel(unitId)!.sheets[0]!.id
    return studio.executeCommandSync<object, boolean>('sheet.operation.open-cell-note', { unitId, sheetId, ...cell })
  }, { row, col })
}
test.beforeEach(async ({ page }) => {
  await page.goto('/')
  await expect(page.getByRole('grid', { name: '工作表画布' })).toBeVisible()
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const book = officeAPI.createWorkbook({ id: 'note-inline', name: '原位批注' })
    book.getActiveSheet()!.setCellNote(0, 0, { text: 'initial', visible: true })
  })
  await expect(page.locator('.cell-note-preview[data-sheet-note="A1"]')).toBeVisible()
})

test('an unfocused pinned note scrolls independently of the worksheet', async ({ page }) => {
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.getActiveWorkbook()!.getActiveSheet()!.setCellNote(0, 0, { text: 'long note\n'.repeat(60), visible: true })
  })
  const preview = page.locator('.cell-note-preview[data-sheet-note="A1"] textarea')
  const sheet = page.locator('.canvas-scroll')
  await expect(preview).not.toBeFocused()
  await preview.hover()
  const before = await sheet.evaluate(element => element.scrollTop)
  await page.mouse.wheel(0, 90)
  await expect.poll(() => preview.evaluate(element => element.scrollTop)).toBeGreaterThan(0)
  await expect(sheet).toHaveJSProperty('scrollTop', before)
})

test('protected notes stay read-only in the preview, inline editor and details dialog', async ({ page }) => {
  expect(await evaluateWorkbench(page, ({ officeAPI }) =>
    officeAPI.getActiveWorkbook()!.getActiveSheet()!.protectSheet('', { objects: true }))).toBe(true)
  const before = await snapshot(page)
  const preview = page.locator('.cell-note-preview[data-sheet-note="A1"] textarea')
  await expect(preview).toHaveJSProperty('readOnly', true)
  await preview.click()
  await expect(area(page)).toHaveJSProperty('readOnly', true)
  await expect(area(page)).toHaveCSS('resize', 'none')
  await area(page).press('x')
  await expect(area(page)).toHaveValue('initial')
  await popup(page).getByRole('button', { name: '批注选项', exact: true }).click()
  const dialog = page.getByRole('dialog')
  const text = dialog.getByRole('textbox', { name: '批注', exact: true })
  await expect(text).toHaveJSProperty('readOnly', true)
  await text.press('x')
  await expect(text).toHaveValue('initial')
  await expect(dialog.getByRole('switch')).toBeDisabled()
  await expect(dialog.getByRole('button', { name: /^保\s*存$/u })).toHaveCount(0)
  await dialog.press('Escape')
  await expect(dialog).toBeHidden()
  expect(await snapshot(page)).toEqual(before)
})

test('pinned note reuses the focused textarea across two receipts, then cancels a pending burst', async ({ page }) => {
  const before = await snapshot(page)
  await page.locator('.cell-note-preview[data-sheet-note="A1"] textarea').click()
  await expect(area(page)).toBeFocused()
  await expect(page.locator('.cell-note-preview[data-sheet-note="A1"]')).toHaveCount(0)
  const first = await area(page).elementHandle()
  for (const [index, text] of ['one', 'two'].entries()) {
    await area(page).fill(text)
    await expect.poll(async () => (await snapshot(page)).notes).toEqual([[0, 0, text, true]])
    expect((await snapshot(page)).undo).toBe(before.undo + index + 1)
    expect(await first!.evaluate(element => element.isConnected && document.activeElement === element)).toBe(true)
  }
  await area(page).fill('late')
  await area(page).press('Escape')
  await expect(popup(page)).toHaveCount(0)
  await page.waitForTimeout(400)
  expect((await snapshot(page)).notes).toEqual([[0, 0, 'two', true]])
  await page.getByRole('grid', { name: '工作表画布' }).press('Control+z')
  await expect.poll(async () => (await snapshot(page)).notes).toEqual([[0, 0, 'one', true]])
})

test('cancelled read cannot create a blank draft and reentrant read leaves the newer owner intact', async ({ page }) => {
  await evaluateWorkbench(page, ({ studio }) => {
    const block = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id === 'sheet.operation.read-cell-note') { event.cancel = true; block.dispose() }
    })
  })
  expect(await open(page, 1, 1)).toBe(false)
  await expect(popup(page)).toHaveCount(0)
  await evaluateWorkbench(page, ({ studio }) => {
    const listener = studio.events.addEvent('CommandExecuted', event => {
      if (event.id !== 'sheet.operation.read-cell-note') return
      listener.dispose()
      const unitId = studio.activeWorkbookId, sheetId = studio.getWorkbookModel(unitId)!.sheets[0]!.id
      studio.executeCommandSync('sheet.operation.open-cell-note', { unitId, sheetId, row: 0, col: 0 })
    })
  })
  expect(await open(page, 1, 1)).toBe(false)
  await expect(area(page)).toHaveValue('initial')
  await area(page).fill('discarded')
  expect(await open(page, 0, 0)).toBe(true)
  await expect(area(page)).toHaveValue('initial')
  await page.waitForTimeout(400)
  expect((await snapshot(page)).notes).toEqual([[0, 0, 'initial', true]])
})

test('failed set restores the previous text, a second edit succeeds, and an unrelated history change drops the timer', async ({ page }) => {
  const before = await snapshot(page)
  await open(page)
  await evaluateWorkbench(page, ({ studio }) => {
    const cancel = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id === 'sheet.command.set-cell-note') { event.cancel = true; cancel.dispose() }
    })
  })
  await area(page).fill('denied')
  await expect(area(page)).toHaveValue('initial')
  expect(await snapshot(page)).toEqual(before)
  await area(page).fill('ok')
  await expect.poll(async () => (await snapshot(page)).undo).toBe(before.undo + 1)
  await area(page).fill('late')
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveWorkbook()!.getActiveSheet()!.setCellNote(1, 0, { text: 'peer' }))
  await expect(popup(page)).toHaveCount(0)
  await page.waitForTimeout(400)
  expect((await snapshot(page)).notes).toEqual([[0, 0, 'ok', true], [1, 0, 'peer', false]])
})

test('merged notes keep the clicked physical anchor and never replace their sibling', async ({ page }) => {
  await evaluateWorkbench(page, ({ studio }) => studio.commitWorkbook(studio.activeWorkbookId, 'merged fixture', draft => {
    const sheet = draft.sheets[0]!
    sheet.mergedRanges.push({ startRow: 0, startCol: 0, endRow: 1, endCol: 1 })
    sheet.cellNotes = [{ row: 0, col: 0, text: 'first', author: 'Alice', visible: false },
      { row: 1, col: 1, text: 'second', author: 'Bob', visible: true }]
  }))
  const preview = page.locator('.cell-note-preview[data-sheet-note="B2"] textarea')
  await expect(preview).toHaveAccessibleName('批注 B2')
  await expect(preview).toHaveValue('second')
  await preview.click()
  const dialog = page.getByRole('dialog'), text = dialog.getByRole('textbox', { name: '批注', exact: true })
  await expect(dialog).toContainText('B2')
  await expect(text).toHaveValue('second')
  await text.fill('changed')
  await dialog.getByRole('button', { name: '保存', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).notes).toEqual([[0, 0, 'first', false], [1, 1, 'changed', true]])
})

test('offscreen command falls back to the dialog and a disappearing anchor keeps its pending draft without firing', async ({ page }) => {
  const dialog = page.getByRole('dialog'), text = dialog.getByRole('textbox', { name: '批注', exact: true })
  const before = await snapshot(page)
  expect(await open(page, 999, 1)).toBe(true)
  await expect(dialog).toContainText('B1000')
  await text.fill('offscreen')
  await dialog.getByRole('button', { name: '取消', exact: true }).click()
  await open(page)
  await area(page).fill('moved')
  await page.locator('.excel-workbench .canvas-scroll').evaluate(el => { el.scrollTop = 1000 })
  await expect(text).toHaveValue('moved')
  await page.waitForTimeout(400)
  expect(await snapshot(page)).toEqual(before)
  await dialog.getByRole('button', { name: '删除批注', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).notes).toEqual([])
})


test('resizing an editable note follows the text receipt path and survives reopening the popup', async ({ page }) => {
  const before = await snapshot(page)
  await open(page)
  await expect(area(page)).toBeFocused()
  await expect(area(page)).toHaveCSS('resize', 'both')
  await area(page).evaluate(el => { el.style.width = '249px'; el.style.height = '103px' })
  await expect.poll(async () => (await snapshot(page)).undo).toBe(before.undo + 1)
  await area(page).press('Escape')
  const preview = page.locator('.cell-note-preview[data-sheet-note="A1"]')
  await expect(preview).toHaveCSS('width', '249px')
  await expect(preview).toHaveCSS('height', '103px')
  await open(page)
  await expect(popup(page)).toHaveCSS('width', '249px')
  await expect(area(page)).toHaveValue('initial')
  await page.waitForTimeout(400)
  expect((await snapshot(page)).undo).toBe(before.undo + 1)
})

test('an outside pointer cannot discard IME input before its final composition event', async ({ page }) => {
  await open(page)
  const editor = area(page), before = await snapshot(page)
  await expect(editor).toBeFocused()
  await editor.dispatchEvent('compositionstart')
  await editor.fill('候选')
  const cancelled = await page.evaluate(() => !document.body.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, cancelable: true })))
  expect(cancelled).toBe(true)
  await expect(editor).toBeFocused()
  await page.waitForTimeout(400)
  expect(await snapshot(page)).toEqual(before)
  await editor.fill('候选完成')
  await editor.dispatchEvent('compositionend', { data: '候选完成' })
  await expect.poll(async () => (await snapshot(page)).notes).toEqual([[0, 0, '候选完成', true]])
  expect((await snapshot(page)).undo).toBe(before.undo + 1)
})

test('a rejected resize with text restores both values without requeueing a write', async ({ page }) => {
  await open(page)
  await expect(area(page)).toBeFocused()
  const before = await snapshot(page), size = await popup(page).boundingBox()
  await evaluateWorkbench(page, ({ studio }) => {
    const listener = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id === 'sheet.command.set-cell-note') { event.cancel = true; listener.dispose() }
    })
  })
  await area(page).evaluate(el => { el.style.width = '230px'; el.style.height = '111px' })
  await area(page).fill('edit with size')
  await expect(area(page)).toHaveValue('initial')
  await expect(popup(page)).toHaveCSS('width', `${size!.width}px`)
  await page.waitForTimeout(400)
  expect(await snapshot(page)).toEqual(before)
})
