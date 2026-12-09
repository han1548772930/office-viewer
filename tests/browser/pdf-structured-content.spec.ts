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

for (const direction of ['ltr', 'vertical'] as const) {
  test(`PDF table ${direction} input uses native theme colors and aligned text bounds before and after editing`, async ({ page }) => {
    await page.goto('/')
    await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
    const workbench = page.locator('.pdf-workbench')
    const data = await evaluateWorkbench(page, async ({ officeAPI, studio }, direction) => {
      const pdf = officeAPI.getActivePdf()!, first = pdf.getPageByIndex(0)!
      const table = first.insertTable({ left: 50, top: 60, width: 260, height: 180, rowCount: 1, columnCount: 1,
        cellTexts: ['A'], styleId: 'dark', options: { firstRow: true },
        defaultCellStyle: { verticalAlign: 'middle', padding: { top: 12, right: 18, bottom: 6, left: 4 } } })
      table.setDirection(direction)
      studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
      studio.executeCommandSync('pdf.ui.set-zoom', { unitId: pdf.getId(), zoom: 'fit-page' })
      return { object: table.getData(), record: (await pdf.getContentLayout(first.getId(), table.getId()))[0]! }
    }, direction)
    const paper = workbench.locator('[data-pdf-current-page="true"] .pdf-page-canvas')
    await expect(paper).toHaveAttribute('aria-busy', 'false')
    const pageBounds = (await paper.boundingBox())!, bounds = data.object.bounds
    await paper.dblclick({ position: {
      x: (bounds[0] + bounds[2]) / 2 * pageBounds.width,
      y: (bounds[1] + bounds[3]) / 2 * pageBounds.height,
    } })
    const input = paper.getByRole('textbox', { name: '编辑页内文字' })
    const editor = paper.locator('.pdf-inline-text')
    await expect(input).toBeFocused()
    await expect(input).toHaveCSS('color', 'rgb(255, 255, 255)')
    await expect(input).toHaveCSS('background-color', 'rgb(28, 51, 97)')
    await expect(input).toHaveCSS('padding-top', '0px')
    await expect(input).toHaveCSS('writing-mode', direction === 'vertical' ? 'vertical-rl' : 'horizontal-tb')
    const placed = async () => {
      const page = (await paper.boundingBox())!, box = (await input.boundingBox())!
      const left = bounds[0] * page.width, top = bounds[1] * page.height
      const width = (bounds[2] - bounds[0]) * page.width, height = (bounds[3] - bounds[1]) * page.height
      return [(box.x - page.x - left) / width, (box.y - page.y - top) / height,
        (box.x - page.x - left + box.width) / width, (box.y - page.y - top + box.height) / height]
    }
    const closeToNative = (actual: readonly number[], expected: readonly number[]) => actual.every((value, index) => Math.abs(value - expected[index]!) < .01)
    await expect.poll(async () => closeToNative(await placed(), data.record.textBounds!)).toBe(true)
    await input.fill('A\nB')
    await expect(editor).toHaveAttribute('aria-busy', 'false')
    const next = await evaluateWorkbench(page, async ({ officeAPI }, id) => {
      const pdf = officeAPI.getActivePdf()!, first = pdf.getPageByIndex(0)!
      const body = first.getTables().find(table => table.getId() === id)!.getData().body
      return (await pdf.getContentLayout(first.getId(), id, {
        body: { ...body, cells: body.cells.map(cell => ({ ...cell, text: 'A\nB' })) },
      }))[0]!
    }, data.object.id)
    await expect.poll(async () => closeToNative(await placed(), next.textBounds!)).toBe(true)
    await input.press('ControlOrMeta+Enter')
    await expect(input).toBeHidden()
    const reopened = await evaluateWorkbench(page, async ({ officeAPI }) => {
      const bytes = await officeAPI.getActivePdf()!.exportPdf()
      const pdf = await officeAPI.openPdf(bytes, { makeCurrent: false })
      try {
        const first = pdf.getPageByIndex(0)!, table = first.getTables()[0]!
        return { body: table.getData().body, layout: (await pdf.getContentLayout(first.getId(), table.getId()))[0]! }
      } finally { officeAPI.closePdf(pdf.getId()) }
    })
    expect(reopened.body.cells[0]).toMatchObject({ text: 'A\nB', style: { verticalAlign: 'middle', padding: { top: 12, right: 18, bottom: 6, left: 4 } } })
    expect(reopened.layout).toEqual(next)
  })
}

test('PDF paragraph boundary Backspace and Delete keep the UTF-16 join and publish one property transaction', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  const paper = viewport.locator('[data-pdf-current-page="true"] .pdf-page-canvas')
  const panel = workbench.getByRole('complementary', { name: 'PDF 对象属性' })
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '段落', exact: true }).click()
  await dragRegion(page, paper, [.12, .08], [.75, .4])
  const original = await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return { revision: pdf.getRevision(), body: pdf.getPageByIndex(0)!.getParagraphs()[0]!.getData().body }
  })
  const text = panel.getByRole('textbox', { name: '段落文字', exact: true })
  await text.fill('First😀Second')
  await text.evaluate(element => (element as HTMLTextAreaElement).setSelectionRange(7, 7))
  await text.press('Enter')
  await expect(text).toHaveValue('Second')
  await text.dispatchEvent('compositionstart')
  await text.dispatchEvent('keydown', { key: 'Backspace', code: 'Backspace', isComposing: true })
  await text.dispatchEvent('compositionend')
  await expect(text).toHaveValue('Second')
  await text.press('Home')
  await text.press('Backspace')
  await expect(text).toHaveValue('First😀Second')
  await expect.poll(() => text.evaluate(element => (element as HTMLTextAreaElement).selectionStart)).toBe(7)
  await text.press('Enter')
  await expect(text).toHaveValue('Second')
  await panel.getByRole('combobox', { name: '段落', exact: true }).click()
  await page.getByRole('option', { name: '段落 1 · First😀', exact: true }).click()
  await text.press('End')
  await text.press('Delete')
  await expect(text).toHaveValue('First😀Second')
  await expect.poll(() => text.evaluate(element => (element as HTMLTextAreaElement).selectionStart)).toBe(7)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(original.revision)
  await panel.getByRole('button', { name: '应用属性', exact: true }).click()
  const body = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getParagraphs()[0]!.getData().body)
  await expect.poll(body).toMatchObject({ blocks: [{ id: original.body.blocks[0]!.id, text: 'First😀Second' }] })
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(original.revision + 1)
  const saved = await body()
  await viewport.press('ControlOrMeta+z')
  await expect.poll(body).toEqual(original.body)
  await viewport.press('ControlOrMeta+y')
  await expect.poll(body).toEqual(saved)
  const reopened = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = await officeAPI.openPdf(await officeAPI.getActivePdf()!.exportPdf(), { makeCurrent: false })
    try { return pdf.getPageByIndex(0)!.getParagraphs()[0]!.getData().body }
    finally { officeAPI.closePdf(pdf.getId()) }
  })
  expect(reopened).toEqual(saved)
})

test('PDF list boundary Backspace lowers and exits nonempty items before joining their text', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  const paper = viewport.locator('[data-pdf-current-page="true"] .pdf-page-canvas')
  const panel = workbench.getByRole('complementary', { name: 'PDF 对象属性' })
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '列表', exact: true }).click()
  await dragRegion(page, paper, [.12, .08], [.75, .48])
  const original = await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return { revision: pdf.getRevision(), body: pdf.getPageByIndex(0)!.getLists()[0]!.getData().body }
  })
  const item = panel.getByRole('textbox', { name: '列表项文字', exact: true })
  await item.fill('Parent')
  await item.press('End')
  await item.press('Enter')
  await item.fill('Child')
  await item.press('Home')
  await item.press('Tab')
  await expect(panel.getByRole('spinbutton', { name: '列表层级', exact: true })).toHaveValue('1')
  await item.press('End')
  await item.press('Enter')
  await item.fill('Grandchild')
  await item.press('Home')
  await item.press('Tab')
  await expect(panel.getByRole('spinbutton', { name: '列表层级', exact: true })).toHaveValue('2')
  await panel.getByRole('combobox', { name: '列表项', exact: true }).click()
  await page.getByRole('option', { name: '列表项 2 · Child', exact: true }).click()
  await item.press('Home')
  await item.press('Backspace')
  await expect(panel.getByRole('spinbutton', { name: '列表层级', exact: true })).toHaveValue('0')
  await item.press('Backspace')
  await expect(panel.getByRole('checkbox', { name: '普通段落', exact: true })).toBeChecked()
  const paragraph = panel.getByRole('textbox', { name: '段落文字', exact: true })
  await expect(paragraph).toHaveValue('Child')
  await paragraph.press('Backspace')
  await expect(item).toHaveValue('ParentChild')
  await expect.poll(() => item.evaluate(element => (element as HTMLTextAreaElement).selectionStart)).toBe(6)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(original.revision)
  await panel.getByRole('button', { name: '应用属性', exact: true }).click()
  const body = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getLists()[0]!.getData().body)
  await expect.poll(body).toMatchObject({ items: [
    { id: original.body.items[0]!.id, text: 'ParentChild', level: 0 }, { text: 'Grandchild', level: 0 },
  ] })
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(original.revision + 1)
  const saved = await body()
  await viewport.press('ControlOrMeta+z')
  await expect.poll(body).toEqual(original.body)
  await viewport.press('ControlOrMeta+y')
  await expect.poll(body).toEqual(saved)
  const reopened = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = await officeAPI.openPdf(await officeAPI.getActivePdf()!.exportPdf(), { makeCurrent: false })
    try { return pdf.getPageByIndex(0)!.getLists()[0]!.getData().body }
    finally { officeAPI.closePdf(pdf.getId()) }
  })
  expect(reopened).toEqual(saved)
})

test('PDF property boundary deletion preserves mixed local runs through editing, history and native reopen', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
  const workbench = page.locator('.pdf-workbench')
  const paper = workbench.locator('[data-pdf-current-page="true"] .pdf-page-canvas')
  const panel = workbench.getByRole('complementary', { name: 'PDF 对象属性' })
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '段落', exact: true }).click()
  await dragRegion(page, paper, [.12, .08], [.75, .4])
  const original = await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, paragraph = pdf.getPageByIndex(0)!.getParagraphs()[0]!
    const id = paragraph.getBlocks()[0]!.id
    paragraph.setBlockText(id, 'Bold').setBlockTextStyle(id, { bold: true })
    paragraph.appendBlock({ id: 'plain', text: 'Plain', textStyle: { bold: false } })
    return { revision: pdf.getRevision(), body: paragraph.getData().body }
  })
  await panel.getByRole('combobox', { name: '段落', exact: true }).click()
  await page.getByRole('option', { name: '段落 2 · Plain', exact: true }).click()
  const text = panel.getByRole('textbox', { name: '段落文字', exact: true })
  await text.fill('Uncommitted plain')
  await text.press('Home')
  await text.press('Backspace')
  await expect(text).toHaveValue('BoldUncommitted plain')
  await expect.poll(() => text.evaluate(element => (element as HTMLTextAreaElement).selectionStart)).toBe(4)
  await text.press('End')
  await text.press('!')
  await panel.getByRole('button', { name: '段落格式', exact: true }).click()
  await text.evaluate(element => {
    const input = element as HTMLTextAreaElement
    input.setSelectionRange(4, 15)
    input.dispatchEvent(new Event('select', { bubbles: true }))
  })
  await panel.getByRole('checkbox', { name: '下划线', exact: true }).check()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return { revision: pdf.getRevision(), body: pdf.getPageByIndex(0)!.getParagraphs()[0]!.getData().body }
  })).toEqual(original)
  await panel.getByRole('button', { name: '应用属性', exact: true }).click()
  const saved = await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return { revision: pdf.getRevision(), blocks: pdf.getPageByIndex(0)!.getParagraphs()[0]!.getBlocks() }
  })
  expect(saved.revision).toBe(original.revision + 1)
  expect(saved.blocks).toMatchObject([{ text: 'BoldUncommitted plain!', textRuns: [
    { start: 0, end: 4, textStyle: { bold: true } },
    { start: 4, end: 15, textStyle: { bold: false, underline: true } },
    { start: 15, end: 22, textStyle: { bold: false } },
  ] }])
  const body = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getParagraphs()[0]!.getData().body)
  const savedBody = await body()
  await workbench.locator('.pdf-viewport').press('ControlOrMeta+z')
  await expect.poll(body).toEqual(original.body)
  await workbench.locator('.pdf-viewport').press('ControlOrMeta+y')
  await expect.poll(body).toEqual(savedBody)
  const reopened = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = await officeAPI.openPdf(await officeAPI.getActivePdf()!.exportPdf(), { makeCurrent: false })
    try {
      const first = pdf.getPageByIndex(0)!, paragraph = first.getParagraphs()[0]!
      return { body: paragraph.getData().body, layout: await pdf.getContentLayout(first.getId(), paragraph.getId()) }
    } finally { officeAPI.closePdf(pdf.getId()) }
  })
  expect(reopened.body).toEqual(savedBody)
  expect(reopened.layout[0]?.textRuns).toEqual(expect.arrayContaining([
    expect.objectContaining({ start: 0, end: 4, text: 'Bold', bold: true }),
    expect.objectContaining({ start: 4, end: 15, text: 'Uncommitted', bold: false, underline: true }),
  ]))
})

test('PDF cell font properties apply in one history entry, inherit explicit false values, and survive native reopen', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.locator('.pdf-viewport')
  const paper = viewport.locator('[data-pdf-current-page="true"] .pdf-page-canvas')
  const panel = workbench.getByRole('complementary', { name: 'PDF 对象属性' })
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '表格', exact: true }).click()
  await page.getByRole('button', { name: '1 行 2 列', exact: true }).click()
  await dragRegion(page, paper, [.12, .12], [.85, .45])
  const original = await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, first = pdf.getPageByIndex(0)!, table = first.getTables()[0]!
    first.updateContentObject(table.getId(), { bold: true, italic: true })
    return { revision: pdf.getRevision(), body: table.getData().body }
  })
  const column = panel.getByRole('spinbutton', { name: '表格列', exact: true })
  await column.fill('2')
  await column.press('Tab')
  await panel.getByRole('button', { name: '单元格格式', exact: true }).click()
  await expect(panel.getByRole('checkbox', { name: '单元格粗体', exact: true })).toBeChecked()
  await expect(panel.getByRole('checkbox', { name: '单元格斜体', exact: true })).toBeChecked()
  await panel.getByRole('textbox', { name: '单元格字体', exact: true }).fill('Courier')
  await panel.getByRole('spinbutton', { name: '单元格字号', exact: true }).fill('24')
  await panel.getByRole('checkbox', { name: '单元格粗体', exact: true }).uncheck()
  await panel.getByRole('checkbox', { name: '单元格斜体', exact: true }).uncheck()
  await panel.getByRole('checkbox', { name: '单元格下划线', exact: true }).check()
  await panel.getByRole('checkbox', { name: '单元格删除线', exact: true }).check()
  const text = panel.getByRole('textbox', { name: '单元格文字', exact: true })
  await text.fill('Styled cell')
  await text.dispatchEvent('compositionstart')
  await expect(panel.getByRole('button', { name: '恢复对象字体', exact: true })).toBeDisabled()
  await text.dispatchEvent('compositionend')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(original.revision)
  await panel.getByRole('button', { name: '应用属性', exact: true }).click()
  const body = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getTables()[0]!.getData().body)
  const typography = { fontFamily: 'Courier', fontSize: 24, bold: false, italic: false, underline: true, strikeout: true }
  await expect.poll(body).toMatchObject({ cells: [{ text: '' }, { text: 'Styled cell', style: typography }] })
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(original.revision + 1)
  const saved = await body()
  expect(saved.cells[0]?.style).not.toHaveProperty('fontFamily', 'Courier')
  await viewport.press('ControlOrMeta+z')
  await expect.poll(body).toEqual(original.body)
  await viewport.press('ControlOrMeta+y')
  await expect.poll(body).toEqual(saved)
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const box = (await paper.boundingBox())!
  await paper.dblclick({ position: { x: .67 * box.width, y: .28 * box.height } })
  const inline = paper.getByRole('textbox', { name: '编辑页内文字' })
  await expect(inline).toHaveValue('Styled cell')
  await expect(inline).toHaveCSS('font-family', 'Courier')
  await expect(inline).toHaveCSS('font-weight', '400')
  await expect(inline).toHaveCSS('font-style', 'normal')
  await expect(inline).toHaveCSS('text-decoration-line', 'underline line-through')
  await inline.press('Escape')
  const reopened = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const bytes = await officeAPI.getActivePdf()!.exportPdf()
    const pdf = await officeAPI.openPdf(bytes, { makeCurrent: false })
    try { return pdf.getPageByIndex(0)!.getTables()[0]!.getData().body }
    finally { officeAPI.closePdf(pdf.getId()) }
  })
  expect(reopened).toEqual(saved)
})

for (const direction of ['ltr', 'vertical'] as const) {
  test(`PDF ${direction} table themes restore inherited colors and keep hidden cell formatting through native reopen`, async ({ page }) => {
    await page.goto('/')
    await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
    const workbench = page.locator('.pdf-workbench')
    const viewport = workbench.locator('.pdf-viewport')
    const paper = viewport.locator('[data-pdf-current-page="true"] .pdf-page-canvas')
    const panel = workbench.getByRole('complementary', { name: 'PDF 对象属性' })
    await workbench.getByRole('tab', { name: '插入', exact: true }).click()
    await workbench.getByRole('button', { name: '表格', exact: true }).click()
    await page.getByRole('button', { name: '2 行 2 列', exact: true }).click()
    await dragRegion(page, paper, [.12, .12], [.85, .55])
    const original = await evaluateWorkbench(page, ({ officeAPI }, direction) => {
      const pdf = officeAPI.getActivePdf()!, first = pdf.getPageByIndex(0)!, table = first.getTables()[0]!
      table.getCell(0, 0).setText('Heading')
      table.getCell(0, 1).setText('Hidden').setStyle({ fontFamily: 'Courier', fontSize: 24, bold: false,
        fill: '#123456', borders: { right: { color: '#abcdef', width: 2 } } })
      table.getCell(1, 1).setText('Local').setStyle({ fill: '#fedcba', fontColor: '#369', underline: true })
      table.merge({ top: 0, left: 0, bottom: 0, right: 1 }).setDirection(direction)
      first.updateContentObject(table.getId(), { textColor: [.2, .4, .6] })
      return { body: table.getData().body, revision: pdf.getRevision() }
    }, direction)
    const body = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getTables()[0]!.getData().body)
    const layout = () => evaluateWorkbench(page, async ({ officeAPI }) => {
      const pdf = officeAPI.getActivePdf()!, first = pdf.getPageByIndex(0)!, table = first.getTables()[0]!
      return pdf.getContentLayout(first.getId(), table.getId())
    })
    await panel.getByRole('button', { name: '表格样式', exact: true }).click()
    await expect(panel.getByRole('button', { name: '恢复默认主题', exact: true })).toBeDisabled()
    await panel.getByRole('checkbox', { name: '首行', exact: true }).check()
    await panel.getByRole('checkbox', { name: '交替行', exact: true }).check()
    let accepted = original.revision
    for (const [styleId, label, color] of [
      ['light', '浅色', [.04, .12, .24]], ['medium', '中等', [1, 1, 1]],
      ['plain', '无强调', [.2, .4, .6]], ['dark', '深色', [1, 1, 1]],
    ] as const) {
      await panel.getByRole('combobox', { name: '表格主题', exact: true }).click()
      await page.getByRole('option', { name: label, exact: true }).click()
      expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(accepted)
      await panel.getByRole('button', { name: '应用属性', exact: true }).click()
      accepted++
      await expect.poll(body).toMatchObject({ theme: { styleId, options: { firstRow: true, bandRow: true } } })
      expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(accepted)
      expect((await body()).cells).toEqual(original.body.cells)
      const records = await layout()
      expect(records).toHaveLength(3)
      expect(records[0]?.textColor).toEqual(color)
      expect(records[2]?.textColor).toEqual([.2, .4, .6])
      expect(records[2]?.fill).toEqual([254 / 255, 220 / 255, 186 / 255])
    }
    const themed = await body()
    const text = panel.getByRole('textbox', { name: '单元格文字', exact: true })
    await text.dispatchEvent('compositionstart')
    await expect(panel.getByRole('button', { name: '恢复默认主题', exact: true })).toBeDisabled()
    await expect(panel.getByRole('combobox', { name: '表格主题', exact: true })).toBeDisabled()
    await text.dispatchEvent('compositionend')
    await panel.getByRole('button', { name: '恢复默认主题', exact: true }).click()
    expect(await body()).toEqual(themed)
    await expect(panel.getByRole('checkbox', { name: '首行', exact: true })).not.toBeChecked()
    await expect(panel.getByRole('checkbox', { name: '交替行', exact: true })).not.toBeChecked()
    await panel.getByRole('button', { name: '应用属性', exact: true }).click()
    await expect.poll(body).toEqual(original.body)
    expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(accepted + 1)
    await viewport.press('ControlOrMeta+z')
    await expect.poll(body).toEqual(themed)
    await viewport.press('ControlOrMeta+y')
    await expect.poll(body).toEqual(original.body)
    const restored = await layout()
    expect(restored[0]?.textColor).toEqual([.2, .4, .6])
    expect(restored[0]?.fill).toEqual([1, 1, 1])
    const reopened = await evaluateWorkbench(page, async ({ officeAPI }) => {
      const bytes = await officeAPI.getActivePdf()!.exportPdf()
      const pdf = await officeAPI.openPdf(bytes, { makeCurrent: false })
      try {
        const first = pdf.getPageByIndex(0)!, table = first.getTables()[0]!
        const before = table.getData().body, layout = await pdf.getContentLayout(first.getId(), table.getId())
        table.split(0, 0)
        return { before, layout, hidden: table.getData().body.cells[1] }
      } finally { officeAPI.closePdf(pdf.getId()) }
    })
    expect(reopened.before).toEqual(original.body)
    expect(reopened.layout).toEqual(restored)
    expect(reopened.hidden).toEqual(original.body.cells[1])
  })
}
