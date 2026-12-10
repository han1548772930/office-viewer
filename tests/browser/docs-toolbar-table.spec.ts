import { evaluateWorkbench } from './helpers/workbench-runtime'
import { expect, test, type Page } from '@playwright/test'
import type { DocumentModel } from '../../packages/office-studio/src/domain/model'
import type { DocumentTable } from '../../packages/office-studio/src/features/document/model/document-model'

test.use({ permissions: ['clipboard-read', 'clipboard-write'] })

const ribbon = (page: Page) => page.getByTestId('workbench-ribbon')
const bridge = (page: Page) => page.getByLabel('文档文字输入')

async function state(page: Page): Promise<{ model: DocumentModel; text: string }> {
  return evaluateWorkbench(page, async ({ studio, officeAPI }) => {
    return JSON.parse(JSON.stringify({ model: studio.getDocumentModel(studio.activeDocumentId), text: officeAPI.getActiveDocument()?.getText() ?? '' }))
  })
}
async function table(page: Page): Promise<DocumentTable | undefined> {
  return (await state(page)).model.blocks.find((block) => block.type === 'table')?.metadata.table as DocumentTable | undefined
}
async function tableAction(page: Page, label: string): Promise<void> {
  await ribbon(page).getByRole('tab', { name: '表格', exact: true }).click()
  await ribbon(page).getByRole('button', { name: label.includes('插入') ? '插入' : '删除表格', exact: true }).click()
  await page.getByRole('menuitem', { name: label === '删除行' ? '删除所选行' : label === '删除列' ? '删除所选列' : label, exact: true }).click()
}
async function history(page: Page, label: '撤销' | '重做'): Promise<void> {
  await ribbon(page).getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon(page).getByRole('button', { name: label, exact: true }).click()
}
async function insertTable(page: Page): Promise<void> {
  await ribbon(page).getByRole('tab', { name: '插入', exact: true }).click()
  await ribbon(page).getByRole('button', { name: '表格', exact: true }).click()
  const picker = page.locator('[data-document-table-picker]:visible')
  await picker.getByRole('spinbutton', { name: '行数', exact: true }).fill('2')
  await picker.getByRole('spinbutton', { name: '列数', exact: true }).fill('2')
  await picker.getByRole('button', { name: /^插\s*入$/ }).click()
  await expect(picker).toBeHidden()
  await expect(ribbon(page).getByRole('tab', { name: '表格', exact: true })).toHaveAttribute('aria-selected', 'true')
}
test.beforeEach(async ({ page }) => {
  await page.goto('/')
  await page.getByRole('tab', { name: '文档', exact: true }).click()
  await expect(page.getByRole('region', { name: '文档画布编辑区', exact: true })).toBeVisible()
})

// Drafts for the final unified validation: 1.6.3 SDT insert is a menu with explicit type selection.
for (const variant of ['classic', 'grid'] as const) test(`${variant} content-control menu opens without inserting and its selected type has one undo entry`, async ({ page }) => {
  await page.setViewportSize({ width: 1800, height: 1000 })
  await evaluateWorkbench(page, ({ officeAPI }, variant) => officeAPI.setRibbonType(variant), variant)
  await bridge(page).focus()
  const before = await state(page)
  const historyBefore = await evaluateWorkbench(page, ({ studio }) => studio.editor.history.units[studio.activeDocumentId]?.undo.length ?? 0)
  await ribbon(page).getByRole('tab', { name: '插入', exact: true }).click()
  await ribbon(page).locator('[data-ribbon-item="doc-controls"]:visible').getByRole('button').click()
  await expect(page.getByRole('menuitem', { name: '复选框控件', exact: true })).toBeVisible()
  expect(await state(page)).toEqual(before)
  expect(await evaluateWorkbench(page, ({ studio }) => studio.editor.history.units[studio.activeDocumentId]?.undo.length ?? 0)).toBe(historyBefore)
  await page.getByRole('menuitem', { name: '复选框控件', exact: true }).click()
  await expect.poll(async () => (await state(page)).model.contentControls?.filter(control => control.type === 'checkbox').length ?? 0)
    .toBe((before.model.contentControls?.filter(control => control.type === 'checkbox').length ?? 0) + 1)
  const inserted = await state(page)
  expect(await evaluateWorkbench(page, ({ studio }) => studio.editor.history.units[studio.activeDocumentId]?.undo.length ?? 0)).toBe(historyBefore + 1)
  await history(page, '撤销'); expect((await state(page)).model).toEqual(before.model)
  await history(page, '重做'); expect((await state(page)).model).toEqual(inserted.model)
})

for (const variant of ['classic', 'grid'] as const) test(`${variant} table picker previews sizes without changing the inputs and records one insert`, async ({ page }) => {
  await evaluateWorkbench(page, ({ officeAPI }, variant) => officeAPI.setRibbonType(variant), variant)
  const before = await evaluateWorkbench(page, ({ studio }) => studio.editor.history.units[studio.activeDocumentId]?.undo.length ?? 0)
  await ribbon(page).getByRole('tab', { name: '插入', exact: true }).click()
  await ribbon(page).getByRole('button', { name: '表格', exact: true }).click()
  const picker = page.locator('[data-document-table-picker]:visible')
  const grid = picker.getByRole('group', { name: '插入表格', exact: true })
  await expect(grid.getByRole('button')).toHaveCount(140)
  const target = grid.getByRole('button', { name: '列数 7, 行数 4', exact: true })
  await target.hover()
  await expect(picker.locator('output')).toHaveText('7 × 4')
  await expect(picker.getByRole('spinbutton', { name: '行数', exact: true })).toHaveValue('3')
  await expect(picker.getByRole('spinbutton', { name: '列数', exact: true })).toHaveValue('5')
  await target.click(); await expect(picker).toBeHidden()
  await expect.poll(async () => (await table(page))?.rows.map(row => row.cells.length)).toEqual([7, 7, 7, 7])
  expect(await evaluateWorkbench(page, ({ studio }) => studio.editor.history.units[studio.activeDocumentId]?.undo.length ?? 0)).toBe(before + 1)
  await history(page, '撤销'); expect(await table(page)).toBeUndefined()
  await history(page, '重做'); expect((await table(page))?.rows.map(row => row.cells.length)).toEqual([7, 7, 7, 7])
})

test('locking the advanced insertion dialog keeps the direct table picker usable', async ({ page }) => {
  await evaluateWorkbench(page, ({ studio }) => studio.acquireCommandLock(['doc.operation.create-table'], { id: 'dialog-lock', message: '禁止打开扩展插入' }, { unitId: studio.activeDocumentId }))
  await ribbon(page).getByRole('tab', { name: '插入', exact: true }).click()
  await ribbon(page).getByRole('button', { name: '表格', exact: true }).click()
  const picker = page.locator('[data-document-table-picker]:visible')
  await expect(picker.getByRole('button', { name: '扩展插入选项', exact: true })).toBeDisabled()
  await picker.getByRole('button', { name: '列数 2, 行数 2', exact: true }).click()
  await expect.poll(async () => (await table(page))?.rows.map(row => row.cells.length)).toEqual([2, 2])
})

test('changing the preserved Canvas caret closes the old picker without writing a table', async ({ page }) => {
  await bridge(page).focus(); await bridge(page).pressSequentially('Source')
  const before = await state(page)
  await ribbon(page).getByRole('tab', { name: '插入', exact: true }).click()
  const button = ribbon(page).getByRole('button', { name: '表格', exact: true })
  await button.click()
  const picker = page.locator('[data-document-table-picker]:visible')
  await expect(picker).toBeVisible()
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const document = officeAPI.getActiveDocument()!, blockId = document.getModel().blocks[0]!.id
    document.setInputSelection({ anchor: { blockId, offset: 0 }, focus: { blockId, offset: 0 } })
  })
  await expect(picker).toBeHidden(); expect(await state(page)).toEqual(before)
  await button.click()
  await expect(page.locator('[data-document-table-picker]:visible').getByRole('spinbutton', { name: '行数', exact: true })).toHaveValue('3')
})

test('numeric picker composition cannot submit a table or close its active draft', async ({ page }) => {
  const before = await state(page)
  await ribbon(page).getByRole('tab', { name: '插入', exact: true }).click()
  await ribbon(page).getByRole('button', { name: '表格', exact: true }).click()
  const picker = page.locator('[data-document-table-picker]:visible'), rows = picker.getByRole('spinbutton', { name: '行数', exact: true })
  await rows.focus(); await rows.dispatchEvent('compositionstart', { data: '' }); await rows.press('Enter')
  await expect(picker).toBeVisible(); expect(await state(page)).toEqual(before)
  await expect(picker.getByRole('button', { name: /^插\s*入$/ })).toBeDisabled()
  await rows.dispatchEvent('compositionend', { data: '' })
  await picker.getByRole('button', { name: /^插\s*入$/ }).click()
  await expect.poll(async () => (await table(page))?.rows.map(row => row.cells.length)).toEqual([5, 5, 5])
})

test('a unit create-table lock acquired after opening disables confirmation without discarding the dialog', async ({ page }) => {
  const before = await state(page)
  await ribbon(page).getByRole('tab', { name: '插入', exact: true }).click()
  const button = ribbon(page).getByRole('button', { name: '表格', exact: true })
  await button.click()
  await page.locator('[data-document-table-picker]:visible').getByRole('button', { name: '扩展插入选项', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '插入表格', exact: true })
  const insert = dialog.getByRole('button', { name: /^插\s*入$/ })
  await expect(insert).toBeEnabled()
  await evaluateWorkbench(page, ({ studio }) => {
    studio.acquireCommandLock(['doc.command.create-table'], { id: 'table-lock', message: '禁止创建表格' }, { unitId: studio.activeDocumentId })
  })
  await expect(insert).toBeDisabled()
  await expect(dialog).toBeVisible()
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(button).toBeDisabled()
  expect(await state(page)).toEqual(before)
})

test('header session preserves the body caret while inserting a field and restores the previous tab', async ({ page }) => {
  await page.setViewportSize({ width: 1440, height: 900 })
  await bridge(page).focus(); await bridge(page).pressSequentially('Body')
  await ribbon(page).getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon(page).getByRole('button', { name: '页眉和页脚', exact: true }).click()
  const story = page.getByRole('textbox', { name: '编辑页眉', exact: true })
  await expect(story).toBeFocused()
  await story.fill('report')
  await story.evaluate((el: HTMLTextAreaElement) => el.setSelectionRange(2, 2))
  await ribbon(page).getByRole('button', { name: '页码', exact: true }).click()
  await page.getByRole('menuitem', { name: '当前页码' }).click()
  await expect.poll(async () => (await state(page)).model.sectionHeaderFooters?.first?.pageFields?.map(f => [f.field, f.offset])).toEqual([['PAGE', 2]])
  await expect(story).toBeFocused()
  await story.press('Escape')
  await expect(story).toHaveCount(0)
  await expect(ribbon(page).getByRole('tab', { name: '开始', exact: true })).toHaveAttribute('aria-selected', 'true')
  await expect(bridge(page)).toBeFocused()
  await bridge(page).pressSequentially('!')
  await expect.poll(async () => (await state(page)).text.trim()).toBe('Body!')
})

test('compact position control edits the active section without closing the story session', async ({ page }) => {
  await page.setViewportSize({ width: 1440, height: 900 })
  await ribbon(page).getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon(page).getByRole('button', { name: '页眉和页脚', exact: true }).click()
  await page.setViewportSize({ width: 820, height: 900 })
  await ribbon(page).getByRole('button', { name: '位置', exact: true }).click()
  const margin = page.getByRole('spinbutton', { name: '页眉距顶端' }).filter({ visible: true })
  await margin.fill('25.5')
  await expect.poll(async () => (await state(page)).model.sectionSetup?.marginHeader).toBe(25.5)
  await expect(page.getByRole('textbox', { name: '编辑页眉' })).toBeVisible()
})

test('a geometry command lock closes the compact position popup without exiting header editing', async ({ page }) => {
  await ribbon(page).getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon(page).getByRole('button', { name: '页眉和页脚', exact: true }).click()
  await page.setViewportSize({ width: 820, height: 900 })
  const position = ribbon(page).getByRole('button', { name: '位置', exact: true })
  await position.click()
  const margin = page.getByRole('spinbutton', { name: '页眉距顶端' }).filter({ visible: true })
  await expect(margin).toBeVisible()
  const before = await state(page)
  await evaluateWorkbench(page, ({ studio }) => {
    studio.acquireCommandLock(['doc.command.set-section-setup'], { id: 'fixture-position', message: '位置已锁定' }, { unitId: studio.activeDocumentId })
  })
  await expect(position).toBeDisabled(); await expect(margin).toBeHidden()
  await expect(page.getByRole('textbox', { name: '编辑页眉' })).toBeVisible()
  expect(await state(page)).toEqual(before)
})

test('table context edits real rows and columns, restores a valid caret, and records structural undo', async ({ page }) => {
  await insertTable(page)
  await tableAction(page, '在下方插入行')
  await expect.poll(async () => (await table(page))?.rows.length).toBe(3)
  await bridge(page).focus(); await bridge(page).pressSequentially('X')
  await expect.poll(async () => (await table(page))?.rows[1]?.cells[0]?.blocks[0]?.runs.map((run) => run.text).join('')).toBe('X')
  await tableAction(page, '在右侧插入列')
  await expect.poll(async () => (await table(page))?.rows[0]?.cells.length).toBe(3)
  await history(page, '撤销')
  await expect.poll(async () => (await table(page))?.rows[0]?.cells.length).toBe(2)
  await history(page, '重做')
  await expect.poll(async () => (await table(page))?.rows[0]?.cells.length).toBe(3)
  await tableAction(page, '删除列')
  await expect.poll(async () => (await table(page))?.rows[0]?.cells.length).toBe(2)
  await tableAction(page, '删除行')
  await expect.poll(async () => (await table(page))?.rows.length).toBe(2)
  await tableAction(page, '删除表格')
  await expect.poll(async () => (await table(page)) === undefined).toBe(true)
  await expect(ribbon(page).getByRole('tab', { name: '表格', exact: true })).toHaveCount(0)
  await bridge(page).focus(); await bridge(page).pressSequentially('Z')
  await expect.poll(async () => (await state(page)).text.trim()).toBe('Z')
  await history(page, '撤销')
  await history(page, '撤销')
  await expect.poll(async () => (await table(page))?.rows.length).toBe(2)
})

test('a locked cell control prevents deleting its table and the failed command creates no undo step', async ({ page }) => {
  await insertTable(page)
  await bridge(page).focus(); await bridge(page).pressSequentially('保护')
  await evaluateWorkbench(page, async ({ officeAPI }) => {
    const document = officeAPI.getActiveDocument()!
    const table = document.getModel().blocks.find((block) => block.type === 'table')!.metadata.table as DocumentTable
    document.addContentControl({ id: 'protected-cell', type: 'text', blockId: table.rows[0]!.cells[0]!.blocks[0]!.id, startOffset: 0, endOffset: 2, lock: 'sdtLocked' })
  })
  await ribbon(page).getByRole('tab', { name: '表格', exact: true }).click()
  await expect(ribbon(page).getByRole('button', { name: '删除表格', exact: true })).toBeDisabled()
  expect((await table(page))?.rows.length).toBe(2)
  expect((await state(page)).model.contentControls?.map((control) => control.id)).toContain('protected-cell')
  await history(page, '撤销')
  await expect.poll(async () => (await state(page)).model.contentControls?.length ?? 0).toBe(0)
  expect((await table(page))?.rows.length).toBe(2)
})

test('symbol and compound emoji pickers replace the preserved Canvas selection and undo as one action', async ({ page }) => {
  await bridge(page).focus(); await bridge(page).pressSequentially('replace')
  await bridge(page).press('Control+A')
  await ribbon(page).getByRole('tab', { name: '插入', exact: true }).click()
  await ribbon(page).getByRole('button', { name: '符号', exact: true }).click()
  const symbolPicker = page.getByRole('dialog', { name: '符号', exact: true })
  await symbolPicker.getByRole('textbox', { name: '搜索', exact: true }).fill('©')
  await symbolPicker.locator('[data-character-value="©"]').click()
  await expect.poll(async () => (await state(page)).text).toBe('©')
  await history(page, '撤销')
  await expect.poll(async () => (await state(page)).text).toBe('replace')
  await bridge(page).focus(); await bridge(page).press('Control+A')
  await ribbon(page).getByRole('tab', { name: '插入', exact: true }).click()
  await ribbon(page).getByRole('button', { name: '表情', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '表情', exact: true })
  await dialog.getByRole('textbox', { name: '自定义字符', exact: true }).fill('👨‍👩‍👧‍👦')
  await dialog.getByRole('button', { name: /^插\s*入$/ }).click()
  await expect.poll(async () => (await state(page)).text).toBe('👨‍👩‍👧‍👦')
  await bridge(page).focus(); await bridge(page).press('Backspace')
  await expect.poll(async () => (await state(page)).text).toBe('')
})

test('the content-control split menu starts the chosen real control type', async ({ page }) => {
  await ribbon(page).getByRole('tab', { name: '插入', exact: true }).click()
  await ribbon(page).getByRole('button', { name: '内容控件选项', exact: true }).click()
  await page.getByRole('menuitem', { name: '复选框控件', exact: true }).click()
  await expect.poll(async () => (await state(page)).model.contentControls?.[0]?.type).toBe('checkbox')
})

test('toolbar cut writes the real browser clipboard and removes content only as an undoable model command', async ({ page }) => {
  await bridge(page).focus(); await bridge(page).pressSequentially('Clipboard')
  await bridge(page).press('Control+A')
  await bridge(page).press('Control+B')
  await ribbon(page).getByRole('button', { name: '剪切', exact: true }).click()
  await expect.poll(async () => (await state(page)).text).toBe('')
  expect(await page.evaluate(() => navigator.clipboard.readText())).toBe('Clipboard')
  const html = await page.evaluate(async () => {
    const item = (await navigator.clipboard.read()).find(candidate => candidate.types.includes('text/html'))
    return item ? (await item.getType('text/html')).text() : ''
  })
  expect(await page.evaluate(value => [...new DOMParser().parseFromString(value, 'text/html').querySelectorAll('strong')].map(node => node.textContent).join(''), html)).toBe('Clipboard')
  await history(page, '撤销')
  await expect.poll(async () => (await state(page)).text).toBe('Clipboard')
  const restored = (await state(page)).model.blocks.flatMap(block => block.runs).filter(run => run.text.length > 0)
  expect(restored.map(run => run.text).join('')).toBe('Clipboard'); expect(restored.every(run => run.bold)).toBe(true)
  await history(page, '重做')
  await expect.poll(async () => (await state(page)).text).toBe('')
})

test('toolbar paste retains HTML runs and uses the same command as the native paste input event', async ({ page }) => {
  await bridge(page).focus(); await bridge(page).pressSequentially('old')
  await bridge(page).press('Control+A')
  await page.evaluate(async () => {
    await navigator.clipboard.write([new ClipboardItem({ 'text/plain': new Blob(['Source'], { type: 'text/plain' }), 'text/html': new Blob(['<p><strong>Source</strong></p>'], { type: 'text/html' }) })])
  })
  await pasteMode(page, '保留源格式')
  await expect.poll(async () => (await state(page)).text).toBe('Source')
  expect((await state(page)).model.blocks.flatMap((block) => block.runs).some((run) => run.text === 'Source' && run.bold)).toBe(true)
  await history(page, '撤销')
  await expect.poll(async () => (await state(page)).text).toBe('old')
  await bridge(page).focus()
  await bridge(page).press('Control+A')
  await bridge(page).evaluate((element) => {
    const data = new DataTransfer()
    data.setData('text/plain', 'Native')
    data.setData('text/html', '<p><i>Native</i></p>')
    element.dispatchEvent(new ClipboardEvent('paste', { bubbles: true, cancelable: true, clipboardData: data }))
  })
  await expect.poll(async () => (await state(page)).text).toBe('Native')
  expect((await state(page)).model.blocks.flatMap((block) => block.runs).some((run) => run.text === 'Native' && run.italic)).toBe(true)
})

test('Home paste without Clipboard API offers native paste without first changing the document', async ({ page }) => {
  await page.evaluate(() => Object.defineProperty(navigator, 'clipboard', { configurable: true, value: undefined }))
  const before = await state(page)
  const generation = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.getHistoryGeneration())
  const initialGeneration = await generation()
  await pasteMode(page, '保留源格式')
  await expect(page.getByText(/无法读取剪贴板。请按 (Ctrl|⌘)\+V 粘贴/).first()).toBeVisible()
  await expect(bridge(page)).toBeFocused()
  expect(await state(page)).toEqual(before)
  expect(await generation()).toBe(initialGeneration)
  await bridge(page).evaluate(element => {
    const transfer = new DataTransfer()
    transfer.setData('text/plain', 'Native fallback')
    element.dispatchEvent(new ClipboardEvent('paste', { bubbles: true, cancelable: true, clipboardData: transfer }))
  })
  await expect.poll(async () => (await state(page)).text).toContain('Native fallback')
})

test('plain-text paste ignores source HTML marks and preserves destination formatting', async ({ page }) => {
  await page.evaluate(async () => {
    await navigator.clipboard.write([new ClipboardItem({ 'text/plain': new Blob(['Plain'], { type: 'text/plain' }), 'text/html': new Blob(['<p><strong>Plain</strong></p>'], { type: 'text/html' }) })])
  })
  await pasteMode(page, '仅保留文本')
  await expect.poll(async () => (await state(page)).text).toBe('Plain')
  expect((await state(page)).model.blocks.flatMap((block) => block.runs).every((run) => !run.bold)).toBe(true)
})

async function pasteMode(page: Page, label: '保留源格式' | '匹配目标格式' | '仅保留文本') {
  await ribbon(page).getByRole('button', { name: '粘贴', exact: true }).click()
  await page.getByRole('menuitem', { name: label, exact: true }).click()
}

test('native Ctrl+Shift+V shares plain paste semantics and the following ordinary paste retains its source', async ({ page }) => {
  await bridge(page).focus()
  for (const [text, plain] of [['Plain', true], ['Rich', false]] as const) {
    await bridge(page).evaluate((element, { text, plain }) => {
      if (plain) element.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, ctrlKey: true, shiftKey: true, key: 'V' }))
      const data = new DataTransfer()
      data.setData('text/plain', text)
      data.setData('text/html', `<p><strong>${text}</strong></p>`)
      element.dispatchEvent(new ClipboardEvent('paste', { bubbles: true, cancelable: true, clipboardData: data }))
    }, { text, plain })
    await expect.poll(async () => (await state(page)).text).toBe(plain ? 'Plain' : 'PlainRich')
  }
  const runs = (await state(page)).model.blocks.flatMap(block => block.runs)
  expect(runs.find(run => run.text === 'Plain')?.bold).toBe(false)
  expect(runs.find(run => run.text === 'Rich')?.bold).toBe(true)
})

test('match destination keeps the source emphasis in the destination character formatting', async ({ page }) => {
  await bridge(page).focus()
  await bridge(page).pressSequentially('Base')
  const before = (await state(page)).model.blocks.flatMap(block => block.runs).find(run => run.text.length > 0)
  expect(before).toBeDefined()
  await page.evaluate(async () => navigator.clipboard.write([new ClipboardItem({
    'text/plain': new Blob(['Mixed'], { type: 'text/plain' }),
    'text/html': new Blob(['<p><strong style="font-family:Georgia;font-size:32pt">Mixed</strong></p>'], { type: 'text/html' }),
  })]))
  await pasteMode(page, '匹配目标格式')
  await expect.poll(async () => (await state(page)).text).toBe('BaseMixed')
  const pasted = (await state(page)).model.blocks.flatMap(block => block.runs).find(run => run.text === 'Mixed')
  expect(pasted).toMatchObject({ bold: true, fontFamily: before?.fontFamily, fontSize: before?.fontSize })
  await history(page, '撤销')
  await expect.poll(async () => (await state(page)).text).toBe('Base')
})

test('a pending clipboard read cannot overwrite newer Canvas input', async ({ page }) => {
  await page.evaluate(() => {
    Object.defineProperty(navigator, 'clipboard', { configurable: true, value: {
      readText: () => new Promise<string>((resolve) => { (window as Window & { resolveTestClipboard?: (value: string) => void }).resolveTestClipboard = resolve }),
    } })
  })
  await pasteMode(page, '仅保留文本')
  await expect.poll(() => page.evaluate(() => typeof (window as Window & { resolveTestClipboard?: unknown }).resolveTestClipboard)).toBe('function')
  await bridge(page).focus(); await bridge(page).pressSequentially('N')
  await page.evaluate(() => (window as Window & { resolveTestClipboard?: (value: string) => void }).resolveTestClipboard?.('stale'))
  await expect(page.locator('.document-notice')).toContainText('文档或选区已变化')
  expect((await state(page)).text).toBe('N')
})

