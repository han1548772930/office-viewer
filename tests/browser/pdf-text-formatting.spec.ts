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

test('PDF format actions reject cancelled, locked, IME and reentrant selections without publishing the draft', async ({ page }) => {
  const { workbench, input, identity } = await setup(page, 'grid')
  await selectRange(input, 0, 5)
  await evaluateWorkbench(page, ({ studio }) => {
    const veto = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'pdf.ui.text-bold') event.cancel = true })
    Object.assign(window, { releaseFormatVeto: () => veto.dispose() })
  })
  await workbench.getByRole('button', { name: '粗体', exact: true }).click()
  await expect(workbench.getByRole('button', { name: '粗体', exact: true })).toHaveAttribute('aria-pressed', 'true')
  await page.evaluate(() => (window as Window & { releaseFormatVeto: () => void }).releaseFormatVeto())
  await input.dispatchEvent('compositionstart')
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) => studio.executeCommandSync('pdf.ui.text-bold', { unitId: officeAPI.getActivePdf()!.getId() }))).toBe(false)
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
    finally { listener.dispose() }
  })
  expect(reentrant).toBe(false)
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
  await workbench.getByRole('button', { name: '清除格式', exact: true }).click()
  await expect(input).toBeVisible()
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
