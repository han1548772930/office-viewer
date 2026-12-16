import { readFile } from 'node:fs/promises'
import { expect, test, type Locator, type Page } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

async function selectRange(input: Locator, start: number, end: number): Promise<void> {
  await input.focus()
  await input.evaluate((element, range) => {
    const field = element as HTMLTextAreaElement
    field.setSelectionRange(range.start, range.end)
    field.dispatchEvent(new Event('select', { bubbles: true }))
  }, { start, end })
}

async function setup(page: Page, variant: 'classic' | 'grid') {
  await page.setViewportSize({ width: 1800, height: 1000 })
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
  const identity = await evaluateWorkbench(page, ({ officeAPI, studio }, variant) => {
    officeAPI.setRibbonType(variant)
    const pdf = officeAPI.getActivePdf()!, first = pdf.getPageByIndex(0)!
    const paragraph = first.insertParagraph({ left: 60, top: 70, width: 300, height: 160, text: 'Alpha Beta' })
    const record = paragraph.getBlocks()[0]!.id
    paragraph.setBlockTextRuns(record, [{ start: 0, end: 5, textStyle: { fontFamily: 'Courier', bold: true, underline: true } },
      { start: 5, end: 10, textStyle: { italic: true } }])
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    return { id: paragraph.getId(), record, revision: pdf.getRevision() }
  }, variant)
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  const paper = viewport.locator('[data-pdf-current-page="true"] .pdf-page-canvas')
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const point = await evaluateWorkbench(page, ({ officeAPI }, id) => {
    const object = officeAPI.getActivePdf()!.getPageByIndex(0)!.getContentObjects().find(object => object.id === id)!
    return { x: (object.bounds[0] + object.bounds[2]) / 2, y: (object.bounds[1] + object.bounds[3]) / 2 }
  }, identity.id)
  const box = (await paper.boundingBox())!
  await paper.dblclick({ position: { x: point.x * box.width, y: point.y * box.height } })
  const input = paper.getByRole('textbox', { name: '编辑页内文字' })
  await expect(input).toBeFocused()
  return { workbench, viewport, paper, input, identity }
}

for (const variant of ['classic', 'grid'] as const) {
  test(`PDF ${variant} ribbon keeps mixed text selection, pending input style and one history entry`, async ({ page }) => {
    const { workbench, viewport, input, identity } = await setup(page, variant)
    const font = workbench.getByRole('combobox', { name: '字体名称', exact: true })
    const size = workbench.getByRole('combobox', { name: '字号', exact: true })
    await selectRange(input, 0, 10)
    await expect(font).toHaveValue('')
    await selectRange(input, 0, 5)
    await expect(font).toHaveValue('Courier')
    await expect(workbench.getByRole('button', { name: '粗体', exact: true })).toHaveAttribute('aria-pressed', 'true')
    await size.fill('24')
    await size.press('Enter')
    await expect(input).toBeVisible()
    await expect.poll(() => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(identity.revision)
    await workbench.getByRole('button', { name: '水平对齐', exact: true }).click()
    await page.getByRole('menuitem', { name: '居中', exact: true }).click()
    await expect(input).toBeVisible()

    await selectRange(input, 10, 10)
    await workbench.getByRole('button', { name: '粗体', exact: true }).click()
    await input.press('End')
    await input.press('X')
    await input.press('ControlOrMeta+Enter')
    await expect(input).toBeHidden()
    const blocks = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getParagraphs()[0]!.getBlocks())
    const expected = [{ id: identity.record, text: 'Alpha BetaX', style: { align: 'center' }, textRuns: [
      { start: 0, end: 5, textStyle: { fontFamily: 'Courier', bold: true, underline: true, fontSize: 24 } },
      { start: 5, end: 10, textStyle: { italic: true } },
      { start: 10, end: 11, textStyle: { italic: true, bold: true } },
    ] }]
    await expect.poll(blocks).toMatchObject(expected)
    await viewport.press('ControlOrMeta+z')
    await expect.poll(blocks).toMatchObject([{ text: 'Alpha Beta', textRuns: [{ end: 5 }, { start: 5, end: 10 }] }])
    expect((await blocks())[0]?.style?.align).toBeUndefined()
    await viewport.press('ControlOrMeta+y')
    await expect.poll(blocks).toMatchObject(expected)
    const downloading = page.waitForEvent('download')
    await viewport.press('ControlOrMeta+s')
    const path = await (await downloading).path()
    if (!path) throw new Error('Missing native PDF download')
    const reopened = await evaluateWorkbench(page, async ({ officeAPI }, bytes) => {
      const pdf = await officeAPI.openPdf(new File([new Uint8Array(bytes)], 'text-format.pdf', { type: 'application/pdf' }), { makeCurrent: false })
      try { return pdf.getPageByIndex(0)!.getParagraphs()[0]!.getBlocks() }
      finally { officeAPI.closePdf(pdf.getId()) }
    }, Array.from(await readFile(path)))
    expect(reopened).toMatchObject(expected)
  })
}

test('PDF canvas double-click honors cancellation before reopening text input', async ({ page }) => {
  const { input, viewport, paper, identity } = await setup(page, 'grid')
  await input.press('Escape')
  const point = await evaluateWorkbench(page, ({ officeAPI, studio }, id) => {
    const pdf = officeAPI.getActivePdf()!, object = pdf.getPageByIndex(0)!.getContentObjects().find(item => item.id === id)!
    const cancel = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id === 'pdf.ui.edit-text-box' && event.unitId === pdf.getId()) event.cancel = true
    })
    Object.assign(window, { releaseTextOpen: () => cancel.dispose() })
    return { x: (object.bounds[0] + object.bounds[2]) / 2, y: (object.bounds[1] + object.bounds[3]) / 2 }
  }, identity.id)
  const box = (await paper.boundingBox())!
  await paper.dblclick({ position: { x: box.width * point.x, y: box.height * point.y } })
  await expect(input).toBeHidden()
  await page.evaluate(() => (window as Window & { releaseTextOpen(): void }).releaseTextOpen())
  await viewport.press('Enter')
  await expect(input).toBeVisible()
})

test('PDF format actions reject cancelled, locked, IME and reentrant selections without publishing the draft', async ({ page }) => {
  const { workbench, input, identity } = await setup(page, 'grid')
  await selectRange(input, 0, 5)
  for (const extra of [{ key: 'b', metaKey: true }, { key: 'Enter', altKey: true }, { key: 'Enter', shiftKey: true }]) {
    await input.dispatchEvent('keydown', { ctrlKey: true, bubbles: true, cancelable: true, ...extra })
    await expect(input).toBeVisible()
    await expect(workbench.getByRole('button', { name: '粗体', exact: true })).toHaveAttribute('aria-pressed', 'true')
  }
  await evaluateWorkbench(page, ({ studio }) => {
    const veto = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'pdf.ui.text-bold') event.cancel = true })
    Object.assign(window, { releaseFormatVeto: () => veto.dispose() })
  })
  await workbench.getByRole('button', { name: '粗体', exact: true }).click()
  await expect(workbench.getByRole('button', { name: '粗体', exact: true })).toHaveAttribute('aria-pressed', 'true')
  await page.evaluate(() => (window as Window & { releaseFormatVeto: () => void }).releaseFormatVeto())
  await input.dispatchEvent('compositionstart')
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) => studio.executeCommandSync('pdf.ui.text-bold', { unitId: officeAPI.getActivePdf()!.getId() }))).toBe(false)
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const params = { unitId: officeAPI.getActivePdf()!.getId(), selectionStart: 0, selectionEnd: 0, value: 'forward' }
    return ['pdf.ui.split-text-record', 'pdf.ui.navigate-text-record', 'pdf.ui.delete-text-record-boundary'].map(id => studio.executeCommandSync(id, params))
  })).toEqual([false, false, false])
  await input.dispatchEvent('compositionend')
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const lock = studio.acquireCommandLock(['pdf.command.update-content-object'], { id: 'format-lock', message: 'Locked' }, { unitId: officeAPI.getActivePdf()!.getId() })
    Object.assign(window, { releaseFormatLock: () => lock.dispose() })
  })
  await expect(workbench.getByRole('button', { name: '粗体', exact: true })).toBeDisabled()
  await expect(input).toBeVisible()
  await page.evaluate(() => (window as Window & { releaseFormatLock: () => void }).releaseFormatLock())
  const reentrant = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const listener = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id !== 'pdf.ui.text-bold') return
      const input = document.querySelector<HTMLTextAreaElement>('.pdf-inline-text textarea')!
      input.setSelectionRange(5, 10)
      input.dispatchEvent(new Event('select', { bubbles: true }))
    })
    try { return studio.executeCommandSync('pdf.ui.text-bold', { unitId: officeAPI.getActivePdf()!.getId() }) }
    catch (error) {
      if (error instanceof DOMException && error.name === 'AbortError') return error.name
      throw error
    } finally { listener.dispose() }
  })
  expect(reentrant).toBe('AbortError')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(identity.revision)
  await expect(input).toHaveValue('Alpha Beta')
})

test('PDF inline keyboard formatting and clear formatting affect only the retained selection', async ({ page }) => {
  const { workbench, input, viewport } = await setup(page, 'grid')
  await selectRange(input, 0, 5)
  await input.press('ControlOrMeta+b')
  await expect(workbench.getByRole('button', { name: '粗体', exact: true })).toHaveAttribute('aria-pressed', 'false')
  await input.press('ControlOrMeta+i')
  await expect(workbench.getByRole('button', { name: '斜体', exact: true })).toHaveAttribute('aria-pressed', 'true')
  await workbench.getByRole('tab', { name: '开始', exact: true }).click()
  await workbench.getByRole('button', { name: '清除格式', exact: true }).click()
  await expect(input).toBeVisible()
  await workbench.getByRole('tab', { name: '文字', exact: true }).click()
  await expect(workbench.getByRole('combobox', { name: '字体名称', exact: true })).toHaveValue('Helvetica')
  await input.press('ControlOrMeta+Enter')
  const record = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getParagraphs()[0]!.getBlocks()[0])
  await expect.poll(record).toMatchObject({ text: 'Alpha Beta', textRuns: [
    { start: 0, end: 5, textStyle: { fontFamily: 'Helvetica', fontSize: 12, bold: false, italic: false, underline: false, strikeout: false } },
    { start: 5, end: 10, textStyle: { italic: true } },
  ] })
  await viewport.press('ControlOrMeta+z')
  await expect.poll(record).toMatchObject({ textRuns: [{ start: 0, end: 5, textStyle: { fontFamily: 'Courier', bold: true, underline: true } },
    { start: 5, end: 10, textStyle: { italic: true } }] })
})

test('PDF inline formatting observes live nested shortcut disable leases without disabling ribbon commands', async ({ page }) => {
  const { workbench, input } = await setup(page, 'grid')
  await selectRange(input, 0, 5)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const shortcuts = officeAPI.getShortcut(), first = shortcuts.disableShortcut(), second = shortcuts.disableShortcut()
    Object.assign(window, { releasePdfShortcutFirst: () => first.dispose(), releasePdfShortcutSecond: () => second.dispose() })
  })
  const bold = workbench.getByRole('button', { name: '粗体', exact: true })
  await input.press('ControlOrMeta+b')
  await expect(bold).toHaveAttribute('aria-pressed', 'true')
  await page.evaluate(() => (window as Window & { releasePdfShortcutFirst(): void }).releasePdfShortcutFirst())
  await input.press('ControlOrMeta+b')
  await expect(bold).toHaveAttribute('aria-pressed', 'true')
  await bold.click()
  await expect(bold).toHaveAttribute('aria-pressed', 'false')
  await page.evaluate(() => (window as Window & { releasePdfShortcutSecond(): void }).releasePdfShortcutSecond())
  await input.press('ControlOrMeta+b')
  await expect(bold).toHaveAttribute('aria-pressed', 'true')
})

for (const variant of ['classic', 'grid'] as const) {
  test(`PDF ${variant} table painter copies native theme appearance to one cell and clear restores inheritance`, async ({ page }) => {
    await page.setViewportSize({ width: 1800, height: 1000 })
    await page.goto('/')
    await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
    const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
    const paper = workbench.locator('[data-pdf-current-page="true"] .pdf-page-canvas')
    await expect(paper.locator('[data-render-backend]').first()).toBeVisible()
    const initial = await evaluateWorkbench(page, ({ officeAPI, studio }, variant) => {
      officeAPI.setRibbonType(variant)
      const pdf = officeAPI.getActivePdf()!, first = pdf.getPageByIndex(0)!
      const table = first.insertTable({ left: 60, top: 70, width: 360, height: 180, rowCount: 2, columnCount: 2,
        cellTexts: ['Source', 'Target', 'Keep A', 'Keep B'], styleId: 'dark', options: { firstCol: true, firstRow: false, bandRow: false },
        defaultCellStyle: { fontSize: 18, padding: { top: 5, right: 10, bottom: 5, left: 10 } } })
      table.getCell(0, 0).setStyle({ fontFamily: 'Courier', bold: true, underline: true })
      table.getCell(0, 1).setStyle({ fontFamily: 'Helvetica', italic: true, strikeout: true, fill: '#f00' })
      studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
      studio.executeCommandSync('pdf.ui.set-zoom', { unitId: pdf.getId(), zoom: 'fit-page' })
      return { id: table.getId(), object: table.getData(), revision: pdf.getRevision() }
    }, variant)
    await expect(paper).toHaveAttribute('data-pdf-object-tool', 'select-object')
    const clickCell = async (row: number, column: number, edit = false) => {
      await expect(paper).toHaveAttribute('aria-busy', 'false')
      const bounds = initial.object.bounds, box = (await paper.boundingBox())!
      const position = { x: (bounds[0] + (bounds[2] - bounds[0]) * (column + .5) / 2) * box.width,
        y: (bounds[1] + (bounds[3] - bounds[1]) * (row + .5) / 2) * box.height }
      if (edit) await paper.dblclick({ position })
      else await paper.click({ position })
    }
    const body = () => evaluateWorkbench(page, ({ officeAPI }, id) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getTables()
      .find(table => table.getId() === id)!.getData().body, initial.id)
    await clickCell(0, 0)
    await expect(paper).toHaveAttribute('data-pdf-selected-object', initial.id)
    await workbench.getByRole('tab', { name: '开始', exact: true }).click()
    await workbench.getByRole('button', { name: '格式刷', exact: true }).click()
    await expect(viewport).toHaveAttribute('aria-busy', 'false')
    await expect(workbench.getByRole('button', { name: '格式刷', exact: true })).toHaveAttribute('aria-pressed', 'true')
    await expect(paper).toHaveAttribute('aria-busy', 'false')
    await clickCell(0, 1)
    await expect.poll(async () => (await body()).cells[1]?.style).toMatchObject({ fontFamily: 'Courier', bold: true, underline: true,
      italic: false, strikeout: false, fontColor: [1, 1, 1], fill: [.11, .2, .38] })
    const painted = await body()
    expect(painted.cells.map(cell => cell.text)).toEqual(['Source', 'Target', 'Keep A', 'Keep B'])
    expect(painted.cells.slice(2)).toEqual(initial.object.body.cells.slice(2))
    expect(painted.theme).toEqual(initial.object.body.theme)
    expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(initial.revision + 1)
    await viewport.press('ControlOrMeta+z')
    await expect.poll(body).toEqual(initial.object.body)
    await viewport.press('ControlOrMeta+y')
    await expect.poll(body).toEqual(painted)
    await clickCell(0, 1, true)
    const input = paper.getByRole('textbox', { name: '编辑页内文字' })
    await input.fill('Edited target')
    await workbench.getByRole('tab', { name: '开始', exact: true }).click()
    await workbench.getByRole('button', { name: '清除格式', exact: true }).click()
    await expect(input).toBeVisible()
    expect(await body()).toEqual(painted)
    await input.press('ControlOrMeta+Enter')
    await expect.poll(async () => (await body()).cells[1]).toEqual({ ...painted.cells[1], text: 'Edited target', style: undefined })
    const cleared = await body()
    const reopened = await evaluateWorkbench(page, async ({ officeAPI }) => {
      const bytes = await officeAPI.getActivePdf()!.exportPdf(), pdf = await officeAPI.openPdf(bytes, { makeCurrent: false })
      try { return pdf.getPageByIndex(0)!.getTables()[0]!.getData().body }
      finally { officeAPI.closePdf(pdf.getId()) }
    })
    expect(reopened).toEqual(cleared)
    await viewport.press('ControlOrMeta+z')
    await expect.poll(body).toEqual(painted)
  })
}

test('PDF format painter copies the selected run into a structured target and preserves its contents through undo', async ({ page }) => {
  const { workbench, viewport, paper, input, identity } = await setup(page, 'grid')
  await input.press('Escape')
  const target = await evaluateWorkbench(page, ({ officeAPI }) => {
    const paragraph = officeAPI.getActivePdf()!.getPageByIndex(0)!.insertParagraph({ left: 60, top: 300, width: 300, height: 100, text: 'Target remains' })
    paragraph.setBlockTextStyle(paragraph.getBlocks()[0]!.id, { fontFamily: 'Times-Roman', italic: true, strikeout: true })
    return paragraph.getId()
  })
  const clickObject = async (id: string, twice: boolean) => {
    await expect(paper).toHaveAttribute('aria-busy', 'false')
    const bounds = await evaluateWorkbench(page, ({ officeAPI }, id) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getContentObjects().find(object => object.id === id)!.bounds, id)
    const box = (await paper.boundingBox())!, position = { x: (bounds[0] + bounds[2]) / 2 * box.width, y: (bounds[1] + bounds[3]) / 2 * box.height }
    if (twice) await paper.dblclick({ position })
    else await paper.click({ position })
  }
  await clickObject(identity.id, true)
  await selectRange(input, 0, 5)
  await workbench.getByRole('tab', { name: '开始', exact: true }).click()
  await workbench.getByRole('button', { name: '格式刷', exact: true }).click()
  await expect(input).toBeHidden()
  await clickObject(target, false)
  const record = () => evaluateWorkbench(page, ({ officeAPI }, id) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getParagraphs()
    .find(paragraph => paragraph.getId() === id)!.getBlocks()[0], target)
  await expect.poll(record).toMatchObject({ text: 'Target remains', textStyle: { fontFamily: 'Courier', bold: true, italic: false, underline: true, strikeout: false } })
  await viewport.press('ControlOrMeta+z')
  await expect.poll(record).toMatchObject({ text: 'Target remains', textStyle: { fontFamily: 'Times-Roman', italic: true, strikeout: true } })
  await viewport.press('ControlOrMeta+y')
  await expect.poll(record).toMatchObject({ text: 'Target remains', textStyle: { fontFamily: 'Courier', bold: true } })
})
