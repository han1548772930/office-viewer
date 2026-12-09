import { expect, test, type Locator, type Page } from '@playwright/test'
import { readFile } from 'node:fs/promises'
import { evaluateWorkbench } from './helpers/workbench-runtime'

async function dragRegion(page: Page, paper: Locator, from: [number, number], to: [number, number]): Promise<void> {
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const bounds = await paper.boundingBox()
  if (!bounds) throw new Error('Expected the active PDF page')
  await page.mouse.move(bounds.x + bounds.width * from[0], bounds.y + bounds.height * from[1])
  await page.mouse.down()
  await page.mouse.move(bounds.x + bounds.width * to[0], bounds.y + bounds.height * to[1], { steps: 6 })
  await page.mouse.up()
}

test('PDF Ribbon structures edit through the Canvas and preserve cell identities after native save and reopen', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.locator('.pdf-viewport')
  const paper = viewport.locator('[data-pdf-current-page="true"] .pdf-page-canvas')
  const panel = workbench.getByRole('complementary', { name: 'PDF 对象属性' })
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '段落', exact: true }).click()
  await expect(paper).toHaveAttribute('data-pdf-object-tool', 'paragraph')
  await dragRegion(page, paper, [.15, .08], [.65, .23])
  const paragraphText = panel.getByRole('textbox', { name: '段落文字' })
  await expect(paragraphText).toBeFocused()
  await paragraphText.fill('Page paragraph')
  await panel.getByRole('button', { name: '添加段落' }).click()
  await paragraphText.fill('Second paragraph')
  await panel.getByRole('button', { name: '应用属性' }).click()

  await workbench.getByRole('button', { name: '表格', exact: true }).click()
  await page.getByRole('button', { name: '2 行 2 列', exact: true }).click()
  await expect(paper).toHaveAttribute('data-pdf-object-tool', 'table')
  await dragRegion(page, paper, [.15, .3], [.75, .53])
  const cellText = panel.getByRole('textbox', { name: '单元格文字' })
  await expect(cellText).toBeFocused()
  await cellText.fill('Table heading')
  await cellText.press('Tab')
  await expect(panel.getByRole('spinbutton', { name: '表格列', exact: true })).toHaveValue('2')
  await cellText.fill('Recover me')
  await cellText.press('Shift+Tab')
  await expect(cellText).toHaveValue('Table heading')
  await panel.getByRole('button', { name: '表格结构', exact: true }).click()
  const mergeColumn = panel.getByRole('spinbutton', { name: '合并至列' })
  await mergeColumn.fill('2')
  await mergeColumn.press('Tab')
  await panel.getByRole('button', { name: '合并单元格' }).click()
  await panel.getByRole('button', { name: '应用属性' }).click()
  const table = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getTables()[0]!.getData().body)
  await expect.poll(table).toMatchObject({
    cells: [{ text: 'Table heading' }, { text: 'Recover me' }, { text: '' }, { text: '' }],
    merges: [{ top: 0, left: 0, bottom: 0, right: 1 }],
  })
  await viewport.press('ControlOrMeta+z')
  await expect.poll(table).toMatchObject({ cells: Array.from({ length: 4 }, () => ({ text: '' })), merges: [] })
  await viewport.press('ControlOrMeta+y')
  await expect.poll(async () => (await table()).merges.length).toBe(1)
  const identity = (await table()).cells.map(cell => cell.id)

  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const bounds = await paper.boundingBox()
  if (!bounds) throw new Error('Missing PDF table Canvas')
  await page.mouse.click(bounds.x + bounds.width * .62, bounds.y + bounds.height * .35)
  await expect(cellText).toHaveValue('Table heading')
  await expect(panel.getByRole('spinbutton', { name: '表格列', exact: true })).toHaveValue('1')

  await workbench.getByRole('button', { name: '列表', exact: true }).click()
  await expect(paper).toHaveAttribute('data-pdf-object-tool', 'list')
  await dragRegion(page, paper, [.68, .08], [.93, .23])
  await panel.getByRole('textbox', { name: '列表项文字' }).fill('List item')
  await panel.getByRole('button', { name: '应用属性' }).click()

  const downloading = page.waitForEvent('download')
  await viewport.press('ControlOrMeta+s')
  const path = await (await downloading).path()
  if (!path) throw new Error('Missing PDF download')
  const bytes = await readFile(path)
  const reopened = await evaluateWorkbench(page, async ({ officeAPI }, data) => {
    const pdf = await officeAPI.openPdf(new File([new Uint8Array(data)], 'Structures.pdf', { type: 'application/pdf' }), { makeCurrent: false })
    try {
      const first = pdf.getPageByIndex(0)!, table = first.getTables()[0]!
      const texts = (await first.getTextSpans()).map(span => span.text).join(' ')
      const before = table.getData().body
      table.split(0, 0)
      return { texts, before, list: first.getLists()[0]!.getData().body,
        recovered: { id: table.getCell(0, 1).getId(), text: table.getCell(0, 1).getText() } }
    } finally { officeAPI.closePdf(pdf.getId()) }
  }, Array.from(bytes))
  expect(reopened.texts).toContain('Page paragraph')
  expect(reopened.texts).toContain('Table heading')
  expect(reopened.texts).toContain('List item')
  expect(reopened.texts).not.toContain('Recover me')
  expect(reopened.before.cells.map(cell => cell.id)).toEqual(identity)
  expect(reopened.list).toMatchObject({ preset: 'unorderedDisc', items: [{ id: 'item-1', text: 'List item', level: 0 }] })
  expect(reopened.recovered).toEqual({ id: identity[1], text: 'Recover me' })
})

test('PDF paragraph Enter and table Tab retain drafts until one accepted history transaction', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.locator('.pdf-viewport')
  const paper = viewport.locator('[data-pdf-current-page="true"] .pdf-page-canvas')
  const panel = workbench.getByRole('complementary', { name: 'PDF 对象属性' })
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '段落', exact: true }).click()
  await dragRegion(page, paper, [.12, .08], [.65, .25])
  const paragraphText = panel.getByRole('textbox', { name: '段落文字' })
  await paragraphText.fill('BeforeAfter')
  await paragraphText.evaluate(element => (element as HTMLTextAreaElement).setSelectionRange(6, 6))
  await paragraphText.press('Enter')
  await expect(paragraphText).toHaveValue('After')
  await expect(paragraphText).toBeFocused()
  await paragraphText.press('Shift+Enter')
  await expect(paragraphText).toHaveValue('\nAfter')
  await paragraphText.evaluate(element => (element as HTMLTextAreaElement).setSelectionRange(0, 0))
  await paragraphText.dispatchEvent('compositionstart')
  await paragraphText.dispatchEvent('keydown', { key: 'Enter', code: 'Enter', isComposing: true })
  await paragraphText.dispatchEvent('compositionend')
  const paragraphs = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getParagraphs()[0]!.getBlocks())
  expect(await paragraphs()).toHaveLength(1)
  await panel.getByRole('button', { name: '应用属性', exact: true }).click()
  await expect.poll(async () => (await paragraphs()).map(block => block.text)).toEqual(['Before', '\nAfter'])
  await viewport.press('ControlOrMeta+z')
  await expect.poll(async () => (await paragraphs()).map(block => block.text)).toEqual([''])
  await viewport.press('ControlOrMeta+y')
  await expect.poll(async () => (await paragraphs()).length).toBe(2)

  await workbench.getByRole('button', { name: '表格', exact: true }).click()
  await page.getByRole('button', { name: '1 行 2 列', exact: true }).click()
  await dragRegion(page, paper, [.12, .35], [.65, .55])
  const cellText = panel.getByRole('textbox', { name: '单元格文字' })
  await cellText.fill('First')
  await cellText.press('Tab')
  await cellText.fill('Last')
  await cellText.press('Tab')
  await expect(panel.getByRole('spinbutton', { name: '表格行', exact: true })).toHaveValue('2')
  await expect(panel.getByRole('spinbutton', { name: '表格列', exact: true })).toHaveValue('1')
  await expect(cellText).toBeFocused()
  await cellText.fill('New row')
  const table = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getTables()[0]!.getData().body)
  expect((await table()).rowCount).toBe(1)
  await panel.getByRole('button', { name: '应用属性', exact: true }).click()
  await expect.poll(table).toMatchObject({ rowCount: 2, cells: [{ text: 'First' }, { text: 'Last' }, { text: 'New row' }, { text: '' }] })
  await viewport.press('ControlOrMeta+z')
  await expect.poll(table).toMatchObject({ rowCount: 1, cells: [{ text: '' }, { text: '' }] })
  await viewport.press('ControlOrMeta+y')
  await expect.poll(async () => (await table()).rowCount).toBe(2)

  await panel.getByRole('button', { name: '表格结构', exact: true }).click()
  await panel.getByRole('button', { name: '在上方插入行', exact: true }).click()
  await panel.getByRole('button', { name: '在左侧插入列', exact: true }).click()
  await panel.getByRole('button', { name: '应用属性', exact: true }).click()
  await expect.poll(table).toMatchObject({ rowCount: 3, columnCount: 3 })
  expect((await table()).cells.filter(cell => cell.text).map(cell => cell.text)).toEqual(['First', 'Last', 'New row'])
  const savedParagraphs = await paragraphs(), savedTable = await table()
  const reopened = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const file = await officeAPI.getActivePdf()!.exportPdf()
    const pdf = await officeAPI.openPdf(file, { makeCurrent: false })
    try {
      const first = pdf.getPageByIndex(0)!
      return { paragraphs: first.getParagraphs()[0]!.getBlocks(), table: first.getTables()[0]!.getData().body }
    } finally { officeAPI.closePdf(pdf.getId()) }
  })
  expect(reopened.paragraphs).toEqual(savedParagraphs)
  expect(reopened.table).toEqual(savedTable)
})

for (const axis of ['行', '列'] as const) {
  test(`PDF 删除最后一${axis}直接移除整表，撤销恢复保存内容并丢弃未提交草稿`, async ({ page }) => {
    await page.goto('/')
    await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
    const workbench = page.locator('.pdf-workbench')
    const viewport = workbench.locator('.pdf-viewport')
    const paper = viewport.locator('[data-pdf-current-page="true"] .pdf-page-canvas')
    const panel = workbench.getByRole('complementary', { name: 'PDF 对象属性' })
    await workbench.getByRole('tab', { name: '插入', exact: true }).click()
    await workbench.getByRole('button', { name: '表格', exact: true }).click()
    await page.getByRole('button', { name: '1 行 1 列', exact: true }).click()
    await dragRegion(page, paper, [.15, .2], [.65, .45])
    const cellText = panel.getByRole('textbox', { name: '单元格文字' })
    await cellText.fill('Saved content')
    await panel.getByRole('button', { name: '应用属性', exact: true }).click()
    await cellText.fill('Unsubmitted draft')
    await panel.getByRole('button', { name: '表格结构', exact: true }).click()
    await cellText.dispatchEvent('compositionstart')
    await expect(panel.getByRole('button', { name: `删除${axis}`, exact: true })).toBeDisabled()
    await cellText.dispatchEvent('compositionend')
    await panel.getByRole('button', { name: `删除${axis}`, exact: true }).click()
    const tables = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getTables().map(table => table.getData().body))
    await expect.poll(tables).toEqual([])
    await viewport.press('ControlOrMeta+z')
    await expect.poll(tables).toMatchObject([{ rowCount: 1, columnCount: 1, cells: [{ text: 'Saved content' }] }])
    await viewport.press('ControlOrMeta+y')
    await expect.poll(tables).toEqual([])
  })
}

test('PDF properties refresh a clean draft after composition and refuse to overwrite a changed dirty draft', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
  const workbench = page.locator('.pdf-workbench')
  const paper = workbench.locator('.pdf-viewport [data-pdf-current-page="true"] .pdf-page-canvas')
  const panel = workbench.getByRole('complementary', { name: 'PDF 对象属性' })
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '段落', exact: true }).click()
  await dragRegion(page, paper, [.12, .08], [.65, .25])
  const input = panel.getByRole('textbox', { name: '段落文字' })
  const apply = panel.getByRole('button', { name: '应用属性', exact: true })
  await input.fill('Initial')
  await apply.click()
  const blocks = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getParagraphs()[0]!.getBlocks())
  await expect.poll(async () => (await blocks())[0]!.text).toBe('Initial')
  await input.dispatchEvent('compositionstart')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const paragraph = officeAPI.getActivePdf()!.getPageByIndex(0)!.getParagraphs()[0]!
    paragraph.setBlockText(paragraph.getBlocks()[0]!.id, 'External change')
  })
  await expect(input).toHaveValue('Initial')
  await input.dispatchEvent('compositionend')
  await expect(input).toHaveValue('External change')
  for (const text of ['First accepted draft', 'Second accepted draft']) {
    const revision = await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())
    await input.fill(text)
    await apply.click()
    await expect.poll(async () => (await blocks())[0]!.text).toBe(text)
    expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(revision + 1)
  }
  await input.fill('Keep local draft')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const paragraph = officeAPI.getActivePdf()!.getPageByIndex(0)!.getParagraphs()[0]!
    paragraph.setBlockText(paragraph.getBlocks()[0]!.id, 'Keep external update')
  })
  const revision = await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())
  await expect(input).toHaveValue('Keep local draft')
  await apply.click()
  await expect(panel.getByText('当前对象已更改或无法编辑。', { exact: true })).toBeVisible()
  await expect(input).toHaveValue('Keep local draft')
  expect((await blocks())[0]!.text).toBe('Keep external update')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(revision)
})

test('PDF list property keyboard adjusts nesting at the start and lowers empty nested items without adding a record', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
  const workbench = page.locator('.pdf-workbench')
  const paper = workbench.locator('.pdf-viewport [data-pdf-current-page="true"] .pdf-page-canvas')
  const panel = workbench.getByRole('complementary', { name: 'PDF 对象属性' })
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '列表', exact: true }).click()
  await dragRegion(page, paper, [.12, .08], [.65, .35])
  const input = panel.getByRole('textbox', { name: '列表项文字' })
  const level = panel.getByRole('spinbutton', { name: '列表层级', exact: true })
  await input.fill('Parent')
  await input.press('End')
  await input.press('Enter')
  await input.press('Tab')
  await expect(level).toHaveValue('1')
  await expect(input).toBeFocused()
  await input.fill('Child')
  await input.press('Home')
  await input.press('Shift+Tab')
  await expect(level).toHaveValue('0')
  await input.press('Tab')
  await expect(level).toHaveValue('1')
  await input.fill('')
  await input.dispatchEvent('keydown', { key: 'Enter', keyCode: 229 })
  await expect(level).toHaveValue('1')
  await input.press('Enter')
  await expect(level).toHaveValue('0')
  await expect(input).toBeFocused()
  const items = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getLists()[0]!.getItems())
  expect(await items()).toHaveLength(1)
  await panel.getByRole('button', { name: '应用属性', exact: true }).click()
  await expect.poll(async () => (await items()).map(({ text, level }) => ({ text, level }))).toEqual([
    { text: 'Parent', level: 0 }, { text: '', level: 0 },
  ])
  await workbench.locator('.pdf-viewport').press('ControlOrMeta+z')
  await expect.poll(async () => (await items()).map(({ text, level }) => ({ text, level }))).toEqual([{ text: '', level: 0 }])
})

test('PDF structured Facades reject stale bodies after a before-command listener edits the same table', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
  const result = await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, first = pdf.getPageByIndex(0)!
    const table = first.insertTable({ rowCount: 1, columnCount: 2, cellTexts: ['Initial A', 'Initial B'] })
    const revision = pdf.getRevision()
    let entered = false, rejected = false
    const observer = officeAPI.addEvent(officeAPI.Event.BeforeCommandExecute, event => {
      if (entered || event.id !== 'pdf.command.update-content-object' || event.unitId !== pdf.getId()) return
      entered = true
      table.getCell(0, 1).setText('Accepted listener edit')
    })
    try {
      try { table.getCell(0, 0).setText('Rejected stale edit') } catch { rejected = true }
      return { entered, rejected, revisionDelta: pdf.getRevision() - revision,
        texts: table.getData().body.cells.map(cell => cell.text) }
    } finally { observer.dispose() }
  })
  expect(result).toEqual({ entered: true, rejected: true, revisionDelta: 1, texts: ['Initial A', 'Accepted listener edit'] })
})

test('PDF empty root list Enter becomes an ordinary paragraph, edits in one history entry, and survives native reopen', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.locator('.pdf-viewport')
  const paper = viewport.locator('[data-pdf-current-page="true"] .pdf-page-canvas')
  const panel = workbench.getByRole('complementary', { name: 'PDF 对象属性' })
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '列表', exact: true }).click()
  await dragRegion(page, paper, [.12, .08], [.75, .48])
  const original = await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return { revision: pdf.getRevision(), items: pdf.getPageByIndex(0)!.getLists()[0]!.getItems() }
  })
  const item = panel.getByRole('textbox', { name: '列表项文字' })
  await item.press('Enter')
  const ordinary = panel.getByRole('textbox', { name: '段落文字' })
  await expect(ordinary).toBeFocused()
  await expect(panel.getByRole('checkbox', { name: '普通段落', exact: true })).toBeChecked()
  await expect(panel.getByRole('spinbutton', { name: '列表层级', exact: true })).toHaveCount(0)
  await ordinary.fill('Plain text')
  await ordinary.press('End')
  await ordinary.press('Enter')
  await expect(ordinary).toHaveValue('')
  await ordinary.fill('Second paragraph')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(original.revision)
  await panel.getByRole('button', { name: '应用属性', exact: true }).click()
  const items = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getLists()[0]!.getItems())
  await expect.poll(items).toMatchObject([
    { id: original.items[0]!.id, text: 'Plain text', level: 0, paragraph: true },
    { text: 'Second paragraph', level: 0, paragraph: true },
  ])
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(original.revision + 1)
  const saved = await items()
  await viewport.press('ControlOrMeta+z')
  await expect.poll(items).toEqual(original.items)
  await viewport.press('ControlOrMeta+y')
  await expect.poll(items).toEqual(saved)
  const reopened = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const bytes = await officeAPI.getActivePdf()!.exportPdf()
    const pdf = await officeAPI.openPdf(bytes, { makeCurrent: false })
    try { return pdf.getPageByIndex(0)!.getLists()[0]!.getItems() }
    finally { officeAPI.closePdf(pdf.getId()) }
  })
  expect(reopened).toEqual(saved)
})
