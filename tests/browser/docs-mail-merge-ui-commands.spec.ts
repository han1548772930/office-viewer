import { expect, test, type Page } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

// Real UI/Worker/native-file drafts, deferred to the unified validation queue.
declare global { interface Window { __docsMailMergeListener?: { dispose(): void }; __docsMailMergeLock?: { dispose(): void } } }
const panel = (page: Page) => page.getByRole('dialog', { name: '邮件合并', exact: true })
const input = (page: Page) => page.getByRole('textbox', { name: '文档文字输入', exact: true })
const urlInput = (page: Page) => panel(page).getByPlaceholder('https://example.com/recipients.csv')
const fieldInput = (page: Page) => panel(page).getByPlaceholder('字段名称')

async function seed(page: Page, variant: 'classic' | 'grid' = 'grid') {
  await evaluateWorkbench(page, ({ officeAPI }, variant) => {
    officeAPI.setRibbonType(variant)
    const document = officeAPI.createDocument({}), first = document.getModel().blocks[0]!
    const start = { blockId: first.id, offset: 0 }
    document.executeCommand({ id: 'doc.command.insert-text', text: 'Dear ' }, { anchor: start, focus: start })
    document.setMailMergeData({ version: 1, fields: ['Name', 'City'], records: [['Alice', 'North'], ['Bob', 'South']] })
    const point = { blockId: first.id, offset: 5 }
    document.setInputSelection({ anchor: point, focus: point })
  }, variant)
}
async function snapshot(page: Page) {
  return evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const document = officeAPI.getActiveDocument()!
    return JSON.parse(JSON.stringify({ model: document.getModel(), data: document.getMailMergeData(),
      undo: studio.editor.history.units[document.id]?.undo.length ?? 0 }))
  })
}
async function open(page: Page) {
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!
    .executeWorkbenchUiCommand('doc.operation.open-mail-merge'))).toBe(true)
  await expect(panel(page)).toBeVisible()
  await expect.poll(async () => (await panel(page).boundingBox())?.width).toBeCloseTo(720, 0)
}

test.beforeEach(async ({ page }) => {
  await page.setViewportSize({ width: 1800, height: 1000 })
  await page.goto('/')
  await page.getByRole('tab', { name: '文档', exact: true }).click()
  await expect(page.getByRole('region', { name: '文档画布编辑区', exact: true })).toBeVisible()
})

for (const variant of ['classic', 'grid'] as const) {
  test(`${variant} public mail merge operation reuses the live draft and closes without content history`, async ({ page }) => {
    await seed(page, variant)
    const before = await snapshot(page)
    await open(page)
    await urlInput(page).fill('https://mail-merge.test/recipients.csv')
    await fieldInput(page).fill('Uncommitted field')
    await panel(page).getByPlaceholder('可选；留空使用工作簿当前工作表').fill('Recipients')
    await open(page)
    await expect(panel(page)).toHaveCount(1)
    await expect(urlInput(page)).toHaveValue('https://mail-merge.test/recipients.csv')
    await expect(fieldInput(page)).toHaveValue('Uncommitted field')
    await expect(panel(page).getByPlaceholder('可选；留空使用工作簿当前工作表')).toHaveValue('Recipients')
    await panel(page).getByRole('button', { name: /^(Close|关闭)$/ }).click()
    await expect(panel(page)).toBeHidden(); await expect(input(page)).toBeFocused()
    expect(await snapshot(page)).toEqual(before)
    await open(page)
    await expect(urlInput(page)).toHaveValue(''); await expect(fieldInput(page)).toHaveValue('')
  })
}

test('mail merge opening and closing honor command cancellation without discarding the draft', async ({ page }) => {
  await seed(page)
  const before = await snapshot(page)
  await evaluateWorkbench(page, ({ studio }) => {
    window.__docsMailMergeListener = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id === 'doc.operation.open-mail-merge') event.cancel = true
    })
  })
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!
    .executeWorkbenchUiCommand('doc.operation.open-mail-merge'))).toBe(false)
  await expect(panel(page)).toBeHidden()
  await evaluateWorkbench(page, () => { window.__docsMailMergeListener?.dispose(); delete window.__docsMailMergeListener })
  await open(page); await fieldInput(page).fill('Retained field')
  await evaluateWorkbench(page, ({ studio }) => {
    window.__docsMailMergeListener = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id === 'doc.operation.open-mail-merge' && (event.params as { value?: boolean }).value === false) event.cancel = true
    })
  })
  await panel(page).getByRole('button', { name: /^(Close|关闭)$/ }).click()
  await expect(panel(page)).toBeVisible(); await expect(fieldInput(page)).toHaveValue('Retained field')
  expect(await snapshot(page)).toEqual(before)
})

test('canceling a close while a real CSV import is pending keeps its task and accepts the original result', async ({ page }) => {
  await seed(page); await open(page)
  let release!: () => void, requested = false
  const gate = new Promise<void>(resolve => { release = resolve })
  await page.route('https://mail-merge.test/recipients.csv', async route => {
    requested = true; await gate
    await route.fulfill({ status: 200, contentType: 'text/csv', body: 'Name,City\nDana,West\n',
      headers: { 'access-control-allow-origin': '*' } })
  })
  try {
    await urlInput(page).fill('https://mail-merge.test/recipients.csv')
    await panel(page).getByRole('button', { name: /^导\s*入$/ }).click()
    await expect.poll(() => requested).toBe(true)
    await evaluateWorkbench(page, ({ studio }) => {
      window.__docsMailMergeListener = studio.events.addEvent('BeforeCommandExecute', event => {
        if (event.id === 'doc.operation.open-mail-merge' && (event.params as { value?: boolean }).value === false) event.cancel = true
      })
    })
    await panel(page).getByRole('button', { name: /^(Close|关闭)$/ }).click()
    await expect(panel(page)).toBeVisible()
    await expect(panel(page).getByRole('button', { name: '导入数据文件', exact: true })).toBeDisabled()
    release()
    await expect(panel(page).getByRole('textbox', { name: 'Name', exact: true })).toHaveValue('Dana')
    await expect(panel(page).getByRole('textbox', { name: 'City', exact: true })).toHaveValue('West')
    expect((await snapshot(page)).data.records[0]).toEqual(['Alice', 'North'])
  } finally { release() }
})

test('the mail merge command lock disables its close button and Ribbon entry while preserving editable inputs', async ({ page }) => {
  await seed(page); await open(page)
  await evaluateWorkbench(page, ({ studio }) => {
    window.__docsMailMergeLock = studio.acquireCommandLock(['doc.operation.open-mail-merge'],
      { id: 'mail-merge-operation-lock', message: '邮件合并入口已锁定' }, { unitId: studio.activeDocumentId })
  })
  await expect(panel(page).getByRole('button', { name: /^(Close|关闭)$/ })).toBeDisabled()
  await expect(urlInput(page)).toBeEnabled()
  await evaluateWorkbench(page, () => { window.__docsMailMergeLock?.dispose(); delete window.__docsMailMergeLock })
  await expect(panel(page).getByRole('button', { name: /^(Close|关闭)$/ })).toBeEnabled()
  await panel(page).getByRole('button', { name: /^(Close|关闭)$/ }).click(); await expect(panel(page)).toBeHidden()
})

test('mail merge IME keeps the input live and prevents Escape, closing or saving until composition completes', async ({ page }) => {
  await seed(page); await open(page)
  const before = await snapshot(page), field = fieldInput(page)
  await field.focus()
  await field.evaluate(node => node.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '名' })))
  await expect(field).toBeEnabled(); await expect(panel(page).getByRole('button', { name: /^(Close|关闭)$/ })).toBeDisabled()
  await expect(panel(page).getByRole('button', { name: '保存数据源', exact: true })).toBeDisabled()
  await page.keyboard.press('Escape'); await expect(panel(page)).toBeVisible()
  await field.evaluate(node => node.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '名' })))
  await expect(panel(page).getByRole('button', { name: /^(Close|关闭)$/ })).toBeEnabled()
  await expect(field).toBeFocused()
  await page.keyboard.press('Escape'); await expect(panel(page)).toBeHidden(); await expect(input(page)).toBeFocused()
  expect(await snapshot(page)).toEqual(before)
})

test('saving mail merge data is one history edit and preserves recipients through production DOCX reopen', async ({ page }) => {
  await seed(page); await open(page)
  const before = await snapshot(page)
  await panel(page).getByRole('textbox', { name: 'Name', exact: true }).fill('Alice Updated')
  await panel(page).getByRole('button', { name: '保存数据源', exact: true }).click()
  const saved = await snapshot(page)
  expect(saved.data.records[0]).toEqual(['Alice Updated', 'North']); expect(saved.undo).toBe(before.undo + 1)
  await panel(page).getByRole('button', { name: /^(Close|关闭)$/ }).click(); await expect(panel(page)).toBeHidden()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.undo())).toBe(true)
  expect((await snapshot(page)).model).toEqual(before.model)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.redo())).toBe(true)
  expect((await snapshot(page)).model).toEqual(saved.model)
  const reopened = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const document = officeAPI.getActiveDocument()!, file = await officeAPI.exportDocByUnitIdAsync(document.id)
    if (!file) throw new Error('Expected a production DOCX file')
    const id = await officeAPI.importDocToUnitIdAsync(file), copy = id && officeAPI.getDocument(id)
    if (!copy) throw new Error('Expected production Worker DOCX reopen')
    return copy.getMailMergeData()
  })
  expect(reopened).toEqual(saved.data)
})

test('the real insert-field and preview buttons use the saved template and one content history transaction', async ({ page }) => {
  await seed(page); await open(page)
  const before = await snapshot(page)
  await panel(page).getByRole('button', { name: '插入到选区', exact: true }).click()
  const inserted = await snapshot(page); expect(inserted.undo).toBe(before.undo + 1)
  await panel(page).getByRole('button', { name: '预览当前收件人', exact: true }).click()
  const preview = page.getByRole('dialog', { name: '邮件合并预览', exact: true })
  await expect(preview).toBeVisible()
  const text = await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.previewMailMerge(0)
    .model.blocks.flatMap(block => block.runs.map(run => run.text)).join(''))
  expect(text).toBe('Dear Alice'); expect(await snapshot(page)).toEqual(inserted)
  await preview.getByRole('button', { name: /^(Close|关闭)$/ }).click(); await expect(preview).toBeHidden()
})

test('a stale mail merge template keeps its draft disabled and reopening after close reads the current source', async ({ page }) => {
  await seed(page); await open(page); await fieldInput(page).fill('Stale field')
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.appendParagraph('Concurrent template edit'))
  await expect(panel(page)).toBeVisible()
  await expect(panel(page).getByRole('button', { name: '保存数据源', exact: true })).toBeDisabled()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!
    .executeWorkbenchUiCommand('doc.operation.open-mail-merge'))).toBe(false)
  await expect(fieldInput(page)).toHaveValue('Stale field')
  await panel(page).getByRole('button', { name: /^(Close|关闭)$/ }).click(); await expect(panel(page)).toBeHidden()
  await open(page); await expect(fieldInput(page)).toHaveValue('')
  await expect(panel(page).getByRole('button', { name: '保存数据源', exact: true })).toBeEnabled()
})

for (const timing of ['before', 'during'] as const) {
  test(`mail merge closing preserves a title focused ${timing} the closing animation`, async ({ page }) => {
    await seed(page); await open(page)
    const title = page.getByRole('button', { name: '重命名当前文件', exact: true })
    if (timing === 'before') await title.focus()
    expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!
      .executeWorkbenchUiCommand('doc.operation.open-mail-merge', { value: false }))).toBe(true)
    if (timing === 'during') await title.focus()
    await expect(panel(page)).toBeHidden(); await expect(title).toBeFocused()
  })
}

test('late mail merge closing cannot focus a replacement document', async ({ page }) => {
  await seed(page); await open(page)
  const replacement = await evaluateWorkbench(page, ({ officeAPI }) => {
    const current = officeAPI.getActiveDocument()!
    if (!current.executeWorkbenchUiCommand('doc.operation.open-mail-merge', { value: false })) throw new Error('Expected close operation')
    return officeAPI.createDocument({ name: 'Replacement template' }).id
  })
  const title = page.getByRole('button', { name: '重命名当前文件', exact: true })
  await title.focus(); await expect(panel(page)).toBeHidden(); await expect(title).toBeFocused()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.id)).toBe(replacement)
})
