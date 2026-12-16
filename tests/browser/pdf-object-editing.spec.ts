import { expect, test, type Locator, type Page } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'
import type { PdfObjectControls } from '../../packages/office-studio/src/components/pdf/pdf-object-controls.ts'
import type { FPdf, PdfRenderOptions } from '../../packages/office-studio/src/api/pdf-facade.ts'

declare global {
  interface Window {
    pdfTransformHandoff?: {
      beginRelease(): void; release(): void; restore(): void
      read(): { waiting: boolean; previewDraws: number; releasedDraws: string[]; nativeWrites: number; retainedSameCanvas: boolean; previewSize: number[]
        tilePositions: number[][]; mergedPosition?: number[]; backdropCount: number }
    }
  }
}

async function open(page: Page) {
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台' }).getByRole('tab', { name: 'PDF', exact: true }).click()
  const workbench = page.locator('.pdf-workbench')
  const canvas = workbench.locator('[data-pdf-current-page=true] .pdf-page-canvas')
  await expect(canvas.locator('[data-render-backend]').first()).toBeVisible()
  return { workbench, canvas, viewport: workbench.locator('.pdf-viewport') }
}

const objects = (page: Page) => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getContentObjects())

async function selectPaintedObject(canvas: Locator, id: string, x: number, y: number) {
  await expect(canvas).toHaveAttribute('data-pdf-object-tool', 'select-object')
  await expect(canvas).toHaveAttribute('aria-busy', 'false')
  const paper = (await canvas.boundingBox())!
  await canvas.click({ position: { x: paper.width * x, y: paper.height * y } })
  await expect(canvas).toHaveAttribute('data-pdf-selected-object', id)
}

async function chooseHorizontalText(page: Page) {
  const workbench = page.locator('.pdf-workbench')
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  const button = workbench.getByRole('button', { name: '插入文本框', exact: true })
  await button.click()
  await page.getByRole('menuitem', { name: '横排文本框', exact: true }).click()
  await expect(button).toHaveAttribute('aria-pressed', 'true')
}

test('object property drafts survive unrelated edits and thumbnail keyboard navigation commits once before focusing the target', async ({ page }) => {
  const { workbench, canvas, viewport } = await open(page)
  const ids = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    const text = target.addContentObject({ kind: 'text', bounds: [.2, .2, .6, .35], text: 'Saved text' })!
    const other = target.addContentObject({ kind: 'rectangle', bounds: [.7, .65, .9, .8] })!
    pdf.insertPage(1)
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    return { text, other }
  })
  await selectPaintedObject(canvas, ids.text, .4, .27)
  await evaluateWorkbench(page, ({ studio, officeAPI }) => studio.executeCommandSync('pdf.ui.object-properties', { unitId: officeAPI.getActivePdf()!.getId() }))
  const panel = workbench.getByRole('complementary', { name: 'PDF 对象属性' })
  const text = panel.getByRole('textbox', { name: '对象文字' })
  await text.fill('Keep this draft')
  const refused = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, unitId = pdf.getId(), ids = pdf.getPages().map(page => page.id)
    const revision = pdf.getRevision()
    const result = [
      studio.executeCommandSync('pdf.ui.move-earlier', { unitId, pageId: ids[0] }),
      studio.executeCommandSync('pdf.ui.move-page', { unitId, pageId: ids[0], index: 0 }),
      studio.executeCommandSync('pdf.ui.reorder-pages', { unitId, pageIds: [ids[1]] }),
      studio.executeCommandSync('pdf.ui.remove', { unitId, pageIds: ids }),
      studio.executeCommandSync('pdf.ui.navigate-table-cell', { unitId, value: 'forward' }),
      ...['pdf.ui.crop-page', 'pdf.ui.page-size', 'pdf.ui.append-before', 'pdf.ui.extract-pages',
        'pdf.ui.split-pdf', 'pdf.ui.download-formats'].map(action => studio.executeCommandSync(action, { unitId, pageId: 'retired-page' })),
      studio.executeCommandSync('pdf.ui.replace-image', { unitId }),
      studio.executeCommandSync('pdf.ui.insert-content-list', { unitId, value: 'invalid' }),
    ]
    let invalidSizeRejected = false
    try { studio.executeCommandSync('pdf.ui.insert-table', { unitId, rows: 1000, columns: 1000 }) }
    catch (reason) { invalidSizeRejected = reason instanceof RangeError }
    return { result, invalidSizeRejected, commits: pdf.getRevision() - revision }
  })
  expect(refused).toEqual({ result: Array(13).fill(false), invalidSizeRejected: true, commits: 0 })
  await expect(text).toHaveValue('Keep this draft')
  const before = await evaluateWorkbench(page, ({ officeAPI }, id) => {
    const pdf = officeAPI.getActivePdf()!
    pdf.getPageByIndex(0)!.updateContentObject(id, { angle: 17 })
    return pdf.getRevision()
  }, ids.other)
  await expect(text).toHaveValue('Keep this draft')
  await expect(panel.getByRole('button', { name: '应用属性', exact: true })).toBeEnabled()
  const thumbnails = workbench.getByRole('complementary', { name: '页面缩略图' })
  const first = thumbnails.getByRole('button', { name: '第 1 页', exact: true })
  await first.focus()
  await first.press('ArrowDown')
  await expect(thumbnails.getByRole('button', { name: '第 2 页', exact: true })).toBeFocused()
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 2 页，共 2 页')
  expect((await objects(page)).find(object => object.id === ids.text)?.text).toBe('Keep this draft')
  expect((await objects(page)).find(object => object.id === ids.other)?.angle).toBe(17)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(before + 1)
  await viewport.press('ControlOrMeta+z')
  expect((await objects(page)).find(object => object.id === ids.text)?.text).toBe('Saved text')
  expect((await objects(page)).find(object => object.id === ids.other)?.angle).toBe(17)
})

test('object property conflicts keep the local input until an explicit reload without changing history', async ({ page }) => {
  const { workbench, canvas, viewport } = await open(page)
  const id = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    const id = target.addContentObject({ kind: 'text', bounds: [.2, .2, .6, .35], text: 'Before' })!
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    return id
  })
  await selectPaintedObject(canvas, id, .4, .27)
  await evaluateWorkbench(page, ({ studio, officeAPI }) => studio.executeCommandSync('pdf.ui.object-properties', { unitId: officeAPI.getActivePdf()!.getId() }))
  const panel = workbench.getByRole('complementary', { name: 'PDF 对象属性' }), text = panel.getByRole('textbox', { name: '对象文字' })
  await text.fill('Local draft')
  const revision = await evaluateWorkbench(page, ({ officeAPI }, id) => {
    const pdf = officeAPI.getActivePdf()!
    pdf.getPageByIndex(0)!.updateContentObject(id, { text: 'Changed through API' })
    return pdf.getRevision()
  }, id)
  await expect(text).toHaveValue('Local draft')
  await expect(panel.getByRole('alert')).toContainText('当前输入已保留')
  await expect(panel.getByRole('button', { name: '应用属性', exact: true })).toBeDisabled()
  await panel.getByRole('button', { name: '重新载入属性', exact: true }).click()
  await expect(text).toHaveValue('Changed through API')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(revision)
  await text.fill('Resolved draft')
  await panel.getByRole('button', { name: '应用属性', exact: true }).click()
  expect((await objects(page)).find(object => object.id === id)?.text).toBe('Resolved draft')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(revision + 1)
  await viewport.press('ControlOrMeta+z')
  expect((await objects(page)).find(object => object.id === id)?.text).toBe('Changed through API')
})

for (const rotation of [0, 90] as const) test(`ribbon text drag on a ${rotation}-degree page places once at release and survives native history and reopening`, async ({ page }) => {
  const { workbench, canvas, viewport } = await open(page)
  const before = await evaluateWorkbench(page, ({ officeAPI }, rotation) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    if (rotation) target.rotate(rotation)
    return { revision: pdf.getRevision(), geometry: target.getGeometry() }
  }, rotation)
  await expect(canvas).toHaveAttribute('aria-busy', 'false')
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  const button = workbench.getByRole('button', { name: '插入文本框', exact: true })
  const r = (await button.boundingBox())!, paper = (await canvas.boundingBox())!
  const down = async () => { await button.hover(); await page.mouse.down() }
  await down()
  await page.mouse.move(r.x + r.width + 8, r.y + r.height / 2)
  await page.mouse.up()
  expect(await objects(page)).toHaveLength(0)
  await expect(button).toHaveAttribute('aria-pressed', 'false')
  await down()
  await page.mouse.move(paper.x + paper.width * .2, paper.y + paper.height * .25, { steps: 8 })
  expect(await objects(page)).toHaveLength(0)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(before.revision)
  await page.mouse.move(paper.x + paper.width * .4, paper.y + paper.height * .3)
  await page.mouse.up()
  const editor = canvas.getByRole('textbox', { name: '编辑页内文字' })
  await expect(editor).toBeFocused()
  await expect(canvas).toHaveAttribute('data-pdf-object-tool', 'select-object')
  await expect(workbench.getByRole('tab', { name: '文字', exact: true })).toHaveAttribute('aria-selected', 'true')
  const boxes = await objects(page)
  expect(boxes).toHaveLength(1)
  const box = boxes[0]!, { width, height } = before.geometry
  expect(box.bounds[rotation ? 2 : 0]).toBeCloseTo(.4, 2)
  expect(box.bounds[1]).toBeCloseTo(.3, 2)
  expect(box.bounds[2] - box.bounds[0]).toBeCloseTo(rotation ? 33 / height : 132 / width, 4)
  expect(box.bounds[3] - box.bounds[1]).toBeCloseTo(rotation ? 132 / width : 33 / height, 4)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(before.revision + 1)
  await editor.press('Escape')
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await expect(button).toHaveAttribute('aria-pressed', 'false')
  await viewport.press('ControlOrMeta+z')
  expect(await objects(page)).toHaveLength(0)
  await viewport.press('ControlOrMeta+y')
  expect(await objects(page)).toEqual(boxes)
  const reopened = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, copy = await officeAPI.openPdf(await pdf.exportPdf(), { makeCurrent: false })
    try { return { geometry: copy.getPageByIndex(0)!.getGeometry(), objects: copy.getPageByIndex(0)!.getContentObjects() } }
    finally { officeAPI.closePdf(copy.getId()) }
  })
  expect(reopened.geometry.rotation).toBe(rotation)
  expect(reopened.objects).toHaveLength(1)
  expect(reopened.objects[0]!.id).toBe(box.id)
  reopened.objects[0]!.bounds.forEach((value, index) => expect(value).toBeCloseTo(box.bounds[index]!, 5))
})

for (const reason of ['blur', 'Escape', 'pagehide', 'revision', 'permission', 'command-lock', 'page-switch'] as const)
test(`ribbon text drag cancelled by ${reason} preserves the current model and cannot place a stale box`, async ({ page }) => {
  const { workbench, canvas } = await open(page)
  const before = await evaluateWorkbench(page, ({ officeAPI }, reason) => {
    const pdf = officeAPI.getActivePdf()!
    if (reason === 'page-switch') pdf.insertPage(1)
    return pdf.getRevision()
  }, reason)
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  const button = workbench.getByRole('button', { name: '插入文本框', exact: true }), paper = (await canvas.boundingBox())!
  await button.hover(); await page.mouse.down()
  await page.mouse.move(paper.x + paper.width * .3, paper.y + paper.height * .3, { steps: 8 })
  expect(await objects(page)).toHaveLength(0)
  if (reason === 'Escape') await page.keyboard.press('Escape')
  else if (reason === 'blur') await page.evaluate(() => window.dispatchEvent(new Event('blur')))
  // A non-persisted pagehide disposes the entire workbench. A cached page
  // must drop the active drag while preserving its document and history.
  else if (reason === 'pagehide') await page.evaluate(() => window.dispatchEvent(new PageTransitionEvent('pagehide', { persisted: true })))
  else await evaluateWorkbench(page, ({ officeAPI, studio }, reason) => {
    const pdf = officeAPI.getActivePdf()!
    if (reason === 'revision') pdf.getPageByIndex(0)!.addContentObject({ kind: 'rectangle', bounds: [.65, .6, .85, .8] })
    else if (reason === 'page-switch') {
      if (!studio.executeCommandSync('pdf.ui.go-to-page', { unitId: pdf.getId(), pageId: pdf.getPageByIndex(1)!.id })) throw new Error('Page navigation was refused')
    } else {
      const lease = reason === 'permission' ? officeAPI.registerPdfPermissionProvider(pdf.getId(), ({ action }) => action !== 'edit')
        : studio.acquireCommandLock(['pdf.command.add-content-object'], { id: 'palette-drop', message: '锁定插入' }, { unitId: pdf.getId() })
      Object.assign(window, { releasePdfPaletteLease: () => lease.dispose() })
    }
  }, reason)
  await page.mouse.up()
  const after = await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return { revision: pdf.getRevision(), kinds: pdf.getPages().flatMap(target => pdf.getPageById(target.id)!.getContentObjects().map(object => object.kind)) }
  })
  expect(after).toEqual({ revision: before + (reason === 'revision' ? 1 : 0), kinds: reason === 'revision' ? ['rectangle'] : [] })
  await expect(button).toHaveAttribute('aria-pressed', 'false')
  await page.evaluate(() => (window as Window & { releasePdfPaletteLease?: () => void }).releasePdfPaletteLease?.())
})

test('Enter places the pending horizontal text box at the last hovered page point', async ({ page }) => {
  const { canvas, viewport } = await open(page)
  await chooseHorizontalText(page)
  await viewport.focus()
  const frame = (await canvas.boundingBox())!
  await page.mouse.move(frame.x + frame.width * .15, frame.y + frame.height * .3)
  await page.keyboard.press('Enter')
  await expect(canvas.getByRole('textbox', { name: '编辑页内文字' })).toBeFocused()
  const [box] = await objects(page)
  expect(box!.bounds[0]).toBeCloseTo(.15, 2)
  expect(box!.bounds[1]).toBeCloseTo(.3, 2)
})

test('switching an armed text tool to vertical places one vertical box and begins inline input', async ({ page }) => {
  const { canvas } = await open(page)
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const unitId = officeAPI.getActivePdf()!.getId()
    return ['horizontal-tb', 'unsupported', 'vertical-rl'].map(value =>
      studio.executeCommandSync('pdf.ui.insert-text-box', { unitId, value }))
  })).toEqual([true, false, true])
  await canvas.click({ position: { x: 40, y: 60 } })
  const editor = canvas.getByRole('textbox', { name: '编辑页内文字' })
  await expect(editor).toBeFocused()
  await expect(editor).toHaveCSS('writing-mode', 'vertical-rl')
  await editor.fill('竖排'); await editor.press('ControlOrMeta+Enter')
  await expect.poll(async () => (await objects(page)).map(o => [o.direction, o.text])).toEqual([['vertical', '竖排']])
})

test('single click places one editable text box and immediately gives it keyboard focus', async ({ page }) => {
  const { canvas } = await open(page)
  await chooseHorizontalText(page)
  const size = (await canvas.boundingBox())!
  await canvas.click({ position: { x: .2 * size.width, y: .25 * size.height } })
  const editor = canvas.getByRole('textbox', { name: '编辑页内文字' })
  await expect(editor).toBeFocused()
  await expect(editor).toHaveCSS('background-color', 'rgba(0, 0, 0, 0)')
  await editor.fill('页内输入 ABC')
  await expect(editor).toHaveCSS('overflow-y', 'hidden')
  await editor.press('ControlOrMeta+Enter')
  await expect.poll(async () => (await objects(page)).map(o => o.text)).toEqual(['页内输入 ABC'])
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, [box] = pdf.getPageByIndex(0)!.getTextBoxes()
    studio.executeCommandSync('pdf.ui.edit-text-box', { unitId: pdf.getId(), value: box!.getId() })
  })
  await expect(editor).toBeFocused()
  await expect(editor).toHaveCSS('background-color', 'rgba(0, 0, 0, 0)')
  await editor.fill('未提交')
  await editor.press('Escape')
  await expect.poll(async () => (await objects(page)).map(o => o.text)).toEqual(['页内输入 ABC'])
})

test('pointer insertion opens the Canvas text input and its edit uses the native history', async ({ page }) => {
  const { canvas, viewport } = await open(page)
  await chooseHorizontalText(page)
  const { x, y, width, height } = (await canvas.boundingBox())!
  await page.mouse.move(x + .2 * width, y + .2 * height)
  await page.mouse.down()
  await page.mouse.move(x + .67 * width, y + .31 * height, { steps: 8 })
  await page.mouse.up()
  const editor = canvas.getByRole('textbox', { name: '编辑页内文字' })
  await expect(editor).toBeFocused()
  await editor.fill('原生 PDF 页内输入')
  await editor.press('ControlOrMeta+Enter')
  await expect(editor).toBeHidden()
  await expect.poll(async () => (await objects(page))[0]?.text).toBe('原生 PDF 页内输入')
  await viewport.press('ControlOrMeta+z')
  await expect.poll(async () => (await objects(page))[0]?.text).toBe('')
  await viewport.press('ControlOrMeta+y')
  await canvas.dblclick({ position: { x: .35 * width, y: .24 * height } })
  await expect(editor).toHaveValue('原生 PDF 页内输入')
  await editor.press('Escape')
  await expect(viewport).toBeFocused()
})

test('PDF selection nudges route keyboard and Facade through a cancellable command and native history', async ({ page }) => {
  const { canvas, viewport } = await open(page)
  const before = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    const id = target.addContentObject({ kind: 'rectangle', bounds: [.2, .2, .6, .6] })!
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    const cancel = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.unitId === pdf.getId() && event.id === 'pdf.ui.nudge-object') event.cancel = true
    })
    Object.assign(window, { releasePdfNudge: () => cancel.dispose() })
    return { id, revision: pdf.getRevision(), width: target.getGeometry().width }
  })
  await selectPaintedObject(canvas, before.id, .4, .4)
  await viewport.press('Shift+ArrowRight')
  expect((await objects(page))[0]?.bounds).toEqual([.2, .2, .6, .6])
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.nudgeSelectedObject('down'))).toBe(false)
  await page.evaluate(() => (window as Window & { releasePdfNudge(): void }).releasePdfNudge())
  await viewport.press('Shift+ArrowRight')
  expect((await objects(page))[0]!.bounds[0]).toBeCloseTo(.2 + 10 / before.width)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(before.revision + 1)
  await viewport.press('ControlOrMeta+z')
  expect((await objects(page))[0]?.bounds).toEqual([.2, .2, .6, .6])
})

test('PDF object context uses the hit layer; feature search uses the selected object without changing selection', async ({ page }) => {
  const { canvas, viewport } = await open(page)
  const id = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, first = pdf.getPageByIndex(0)!
    const id = first.addContentObject({ kind: 'text', bounds: [.1, .1, .4, .24], text: 'first' })!
    first.addContentObject({ kind: 'rectangle', bounds: [.5, .5, .7, .7] })
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    studio.acquireCommandLock(['pdf.command.remove-content-object'], { id: 'keep', message: '锁定删除' }, { unitId: pdf.getId() })
    return id
  })
  await expect(canvas).toHaveAttribute('aria-busy', 'false')
  const size = (await canvas.boundingBox())!
  await canvas.click({ position: { x: size.width * .2, y: size.height * .17 } })
  await canvas.click({ button: 'right', position: { x: size.width * .6, y: size.height * .6 } })
  await expect(page.getByRole('menuitem', { name: '置于顶层', exact: true })).toBeDisabled()
  await expect(page.getByRole('menuitem', { name: '置于底层', exact: true })).toBeEnabled()
  await expect(page.getByRole('menuitem', { name: '删除对象', exact: true })).toBeDisabled()
  await expect(canvas).toHaveAttribute('data-pdf-selected-object', id)
  await page.keyboard.press('Escape')
  await viewport.press('ControlOrMeta+Shift+p')
  const dialog = page.getByRole('dialog', { name: '搜索功能', exact: true })
  await dialog.getByRole('combobox').fill('编辑文字')
  await dialog.getByText('编辑文字', { exact: true }).click()
  await expect(canvas.getByRole('textbox', { name: '编辑页内文字' })).toHaveValue('first')
})

test('clipboard uses selected PDF objects, and cut and paste retain author content and appearance', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write'])
  const { workbench, canvas, viewport } = await open(page)
  const id = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    pdf.insertPage(1)
    const id = target.addContentObject({ kind: 'text', bounds: [.2, .2, .52, .32], text: '剪贴板保真',
      bold: true, fontSize: 18, textColor: [.15, .25, .75] })!
    studio.executeCommandSync('pdf.ui.hand', { unitId: pdf.getId() })
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    return id
  })
  await selectPaintedObject(canvas, id, .3, .25)
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, params = { unitId: pdf.getId(), pageId: pdf.getPageByIndex(1)!.id }
    return ['pdf.ui.copy', 'pdf.ui.cut', 'pdf.ui.paste', 'pdf.ui.copy-text', 'pdf.ui.hand', 'pdf.ui.select-text', 'pdf.ui.select-object', 'pdf.ui.select-all-text'].map(id => studio.executeCommandSync(id, params))
  })).toEqual(Array(8).fill(false))
  await expect(canvas).toHaveAttribute('data-pdf-selected-object', id)
  await workbench.getByRole('button', { name: '剪切', exact: true }).click()
  await expect.poll(async () => (await objects(page)).length).toBe(0)
  await workbench.getByRole('button', { name: '粘贴', exact: true }).click()
  await expect.poll(async () => (await objects(page)).length).toBe(1)
  expect((await objects(page))[0]).toMatchObject({ text: '剪贴板保真', bold: true, fontSize: 18, textColor: [.15, .25, .75] })
  expect((await objects(page))[0]?.id).not.toBe(id)
  await viewport.press('ControlOrMeta+z')
  await expect.poll(async () => (await objects(page)).length).toBe(0)
  await viewport.press('ControlOrMeta+z')
  await expect.poll(async () => (await objects(page))[0]?.id).toBe(id)
})

test('PDF session copy works without browser clipboard and hand mode rejects all six insertion tools and blank pages', async ({ page }) => {
  await page.addInitScript(() => Object.defineProperty(navigator, 'clipboard', { value: undefined, configurable: true }))
  const { workbench, canvas, viewport } = await open(page)
  const { id, width, height } = await evaluateWorkbench(page, ({ officeAPI }) => {
    const target = officeAPI.getActivePdf()!.getPageByIndex(0)!, { width, height } = target.getGeometry()
    return { id: target.addContentObject({ kind: 'rectangle', bounds: [.1, .2, .4, .45] })!, width, height }
  })
  await selectPaintedObject(canvas, id, .1, .3)
  await workbench.getByRole('button', { name: '复制', exact: true }).click()
  await workbench.getByRole('button', { name: '粘贴', exact: true }).click()
  await expect.poll(async () => (await objects(page)).length).toBe(2)
  await viewport.press('ControlOrMeta+v')
  await expect.poll(async () => (await objects(page)).length).toBe(3)
  const pasted = await objects(page)
  for (const index of [1, 2]) {
    expect((pasted[index]!.bounds[0] - .1) * width).toBeCloseTo(index * 7.5)
    expect((pasted[index]!.bounds[1] - .2) * height).toBeCloseTo(index * 7.5)
  }
  await viewport.press('ControlOrMeta+z')
  await expect.poll(async () => (await objects(page)).length).toBe(2)
  await viewport.press('ControlOrMeta+y')
  await expect.poll(async () => (await objects(page)).length).toBe(3)
  expect(await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    const unitId = officeAPI.getActivePdf()!.getId()
    return ['hand', 'insert-after', 'insert-text-box', 'insert-image', 'insert-paragraph', 'insert-divider', 'insert-table',
      'insert-content-list', 'select-object', 'insert-after'].map(key => studio.executeCommandSync('pdf.ui.' + key, { unitId }))
  })).toEqual([true, false, false, false, false, false, false, false, true, true])
})

test('marquee cuts and pastes both objects in one undo step without a system clipboard', async ({ page }) => {
  await page.addInitScript(() => { Object.defineProperty(navigator, 'clipboard', { configurable: true, value: undefined }) })
  const { canvas, viewport } = await open(page)
  const ids = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    const a = target.addContentObject({ kind: 'rectangle', bounds: [.18, .12, .29, .20] })!
    const b = target.addContentObject({ kind: 'ellipse', bounds: [.40, .13, .50, .22] })!
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    return [a, b]
  })
  await expect(canvas).toHaveAttribute('aria-busy', 'false')
  const box = (await canvas.boundingBox())!
  await page.mouse.move(box.x + box.width * .1, box.y + box.height * .08)
  await page.mouse.down()
  await page.mouse.move(box.x + box.width * .55, box.y + box.height * .25, { steps: 5 })
  await page.mouse.up()
  await expect(canvas).toHaveAttribute('data-pdf-selection-count', '2')
  await viewport.press('ControlOrMeta+x')
  await expect.poll(async () => (await objects(page)).length).toBe(0)
  await viewport.press('ControlOrMeta+v')
  await expect(canvas).toHaveAttribute('data-pdf-selection-count', '2')
  const pasted = await objects(page)
  expect(pasted.map(item => item.kind)).toEqual(['rectangle', 'ellipse'])
  expect(pasted.every(item => !ids.includes(item.id))).toBe(true)
  await viewport.press('ControlOrMeta+z')
  await expect.poll(async () => (await objects(page)).length).toBe(0)
  await viewport.press('ControlOrMeta+z')
  await expect.poll(async () => (await objects(page)).map(item => item.id)).toEqual(ids)
})

test('changing screen density repaints the selected text grips without resizing the CSS page', async ({ page, browserName }) => {
  test.skip(browserName !== 'chromium', 'Screen emulation requires Chromium')
  const { canvas } = await open(page)
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!
    pdf.getPageByIndex(0)!.addContentObject({ kind: 'text', text: 'DPR', bounds: [.2, .2, .4, .3] })
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
  })
  await expect(canvas).toHaveAttribute('aria-busy', 'false')
  const paper = (await canvas.boundingBox())!
  await canvas.click({ position: { x: paper.width * .3, y: paper.height * .25 } })
  const grips = canvas.locator('canvas.pdf-transform-controls')
  const metrics = () => grips.evaluate((el: HTMLCanvasElement) => [el.width, el.getBoundingClientRect().width])
  const [, cssWidth] = await metrics()
  const initial = await page.evaluate(() => window.devicePixelRatio)
  const expected = (ratio: number) => [Math.ceil(cssWidth! * ratio), cssWidth]
  await expect.poll(metrics).toEqual(expected(initial))
  const session = await page.context().newCDPSession(page)
  const size = page.viewportSize()!
  try {
    // Edge's CDP override alone changes devicePixelRatio silently. A one-pixel
    // viewport change emits a real resize while leaving the fitted page intact.
    const ratios = initial === 2 ? [1.25, 2] : [2, 1.25]
    for (const [index, dpr] of ratios.entries()) {
      await session.send('Emulation.setDeviceMetricsOverride', {
        ...size, width: size.width + 1 - index, deviceScaleFactor: dpr, mobile: false,
      })
      await expect.poll(() => page.evaluate(ratio => ({
        dpr: window.devicePixelRatio, matches: window.matchMedia(`(resolution: ${ratio}dppx)`).matches,
      }), dpr)).toEqual({ dpr, matches: true })
      await expect.poll(metrics).toEqual(expected(dpr))
      expect((await canvas.boundingBox())!.width).toBe(paper.width)
    }
  } finally {
    await session.send('Emulation.clearDeviceMetricsOverride')
    await session.detach()
  }
})

test('eight-way grips and native rotation preview commit once and survive undo, redo and native reopen', async ({ page }) => {
  const { canvas, viewport } = await open(page)
  const before = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, first = pdf.getPageByIndex(0)!
    const id = first.addContentObject({ kind: 'rectangle', bounds: [.25, .2, .65, .4], angle: 20,
      fill: [.3, .7, .4], stroke: [.1, .2, .3], text: 'Native transform' })!
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    return { id, revision: pdf.getRevision(), object: first.getContentObjects().find(object => object.id === id)! }
  })
  await expect(canvas).toHaveAttribute('aria-busy', 'false')
  const paper = (await canvas.boundingBox())!
  await canvas.click({ position: { x: .45 * paper.width, y: .3 * paper.height } })
  await expect(canvas).toHaveAttribute('data-pdf-selected-object', before.id)
  const layout = async () => JSON.parse((await canvas.getAttribute('data-pdf-object-controls'))!) as PdfObjectControls
  const controls = await layout()
  expect(controls.resize).toHaveLength(8)
  const right = controls.resize.find(control => control.handle === 'right')!
  await page.mouse.move(paper.x + right.x, paper.y + right.y)
  await expect(canvas).toHaveCSS('cursor', 'ew-resize')
  await page.mouse.down()
  const radians = 20 * Math.PI / 180
  await page.mouse.move(paper.x + right.x + 30 * Math.cos(radians), paper.y + right.y + 30 * Math.sin(radians), { steps: 8 })
  await expect.poll(async () => JSON.parse((await canvas.getAttribute('data-pdf-object-preview')) ?? 'null')?.objectId).toBe(before.id)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(before.revision)
  expect((await objects(page))[0]).toEqual(before.object)
  await page.mouse.up()
  await expect.poll(async () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(before.revision + 1)
  const resized = (await objects(page))[0]!
  expect(resized.bounds[2] - resized.bounds[0]).toBeGreaterThan(.4)
  expect(resized.bounds[3] - resized.bounds[1]).toBeCloseTo(.2)
  expect(resized.angle).toBe(20)
  await viewport.press('ControlOrMeta+z')
  await expect.poll(async () => (await objects(page))[0]).toEqual(before.object)
  await viewport.press('ControlOrMeta+y')
  await expect.poll(async () => (await objects(page))[0]).toEqual(resized)

  await expect(canvas).toHaveAttribute('aria-busy', 'false')
  const rotation = (await layout()).rotation!
  const cx = (resized.bounds[0] + resized.bounds[2]) / 2 * paper.width
  const cy = (resized.bounds[1] + resized.bounds[3]) / 2 * paper.height
  const vx = rotation.center.x - cx, vy = rotation.center.y - cy
  const delta = 26.5 * Math.PI / 180
  const revision = await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())
  await page.mouse.move(paper.x + rotation.center.x, paper.y + rotation.center.y)
  await expect(canvas).toHaveCSS('cursor', 'grab')
  await page.mouse.down()
  await page.mouse.move(paper.x + cx + vx * Math.cos(delta) - vy * Math.sin(delta),
    paper.y + cy + vx * Math.sin(delta) + vy * Math.cos(delta), { steps: 10 })
  await expect.poll(async () => JSON.parse((await canvas.getAttribute('data-pdf-object-preview')) ?? 'null')?.angle).toBeCloseTo(46.5, 1)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(revision)
  await page.mouse.up()
  await expect.poll(async () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(revision + 1)
  const rotated = (await objects(page))[0]!
  expect(rotated.angle).toBeCloseTo(46.5, 1)
  expect(rotated.bounds).toEqual(resized.bounds)
  await viewport.press('ControlOrMeta+z')
  await expect.poll(async () => (await objects(page))[0]).toEqual(resized)
  await viewport.press('ControlOrMeta+y')
  await expect.poll(async () => (await objects(page))[0]).toEqual(rotated)
  const reopened = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    const copy = await officeAPI.openPdf(await pdf.exportPdf(), { makeCurrent: false })
    try { return copy.getPageByIndex(0)!.getContentObjects()[0]! }
    finally { officeAPI.closePdf(copy.getId()) }
  })
  expect(reopened.id).toBe(before.id)
  expect(reopened.angle).toBeCloseTo(rotated.angle, 5)
  reopened.bounds.forEach((value, index) => expect(value).toBeCloseTo(rotated.bounds[index]!, 5))
  expect(reopened.text).toBe('Native transform')
})

test('public native render previews preserve content, history and saved geometry and enforce edit permission', async ({ page }) => {
  await page.goto('/')
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.createPdf({ width: 320, height: 480 }), target = pdf.getPageByIndex(0)!
    const objectId = target.addContentObject({ kind: 'rectangle', bounds: [.2, .2, .6, .4], text: 'Keep source', angle: 12 })!
    const before = target.getContentObjects()[0]!, revision = pdf.getRevision()
    try {
      const raster = await target.render({ dpi: 36, contentObjectPreview: { objectId, bounds: [.3, .4, .8, .7], angle: 43.75 } })
      const unchanged = JSON.stringify(target.getContentObjects()[0]) === JSON.stringify(before) && pdf.getRevision() === revision
      const guard = officeAPI.registerPdfPermissionProvider(pdf.getId(), ({ action }) => action !== 'edit')
      const denied = await target.render({ dpi: 18, contentObjectPreview: { objectId, bounds: [.3, .4, .8, .7], angle: 43.75 } }).then(() => false, () => true)
      const readAllowed = await target.render({ dpi: 18 }).then(image => image.pixels.length > 0)
      guard.dispose()
      const copy = await officeAPI.openPdf(await pdf.exportPdf(), { makeCurrent: false })
      let saved
      try { saved = copy.getPageByIndex(0)!.getContentObjects()[0]! }
      finally { officeAPI.closePdf(copy.getId()) }
      const undone = pdf.undo()
      return { unchanged, denied, readAllowed, rasterBytes: raster.pixels.length, expectedBytes: raster.width * raster.height * 4,
        saved, before, undone, count: target.getContentObjects().length }
    } finally { officeAPI.closePdf(pdf.getId()) }
  })
  expect(result).toMatchObject({ unchanged: true, denied: true, readAllowed: true, undone: true, count: 0 })
  expect(result.rasterBytes).toBeGreaterThan(0)
  expect(result.rasterBytes).toBe(result.expectedBytes)
  expect(result.saved.bounds).toEqual(result.before.bounds)
  expect(result.saved.angle).toBe(12)
  expect(result.saved.text).toBe('Keep source')
})

for (const kind of ['rectangle', 'ellipse', 'line', 'text'] as const)
test(`pointerup transfers the visible native preview Canvas until the committed page frame arrives (${kind})`, async ({ page }) => {
  await page.addInitScript(() => { Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined }) })
  const { canvas, viewport } = await open(page)
  await expect(canvas.locator('[data-render-backend]').first()).toHaveAttribute('data-render-backend', 'canvas2d')
  if (kind === 'text') {
    await chooseHorizontalText(page)
    const paper = (await canvas.boundingBox())!
    await canvas.click({ position: { x: paper.width * .25, y: paper.height * .2 } })
    const editor = canvas.getByRole('textbox', { name: '编辑页内文字' })
    await expect(editor).toBeFocused()
    await editor.fill('新文字 ABC')
    await editor.press('ControlOrMeta+Enter')
    await expect(editor).toBeHidden()
    await expect.poll(async () => (await objects(page)).map(o => o.text)).toEqual(['新文字 ABC'])
  } else {
    await evaluateWorkbench(page, ({ officeAPI, studio }, kind) => {
      const pdf = officeAPI.getActivePdf()!
      pdf.getPageByIndex(0)!.addContentObject({ kind, bounds: [.25, .2, .65, .4],
        ...(kind === 'line' ? { stroke: [.1, .6, .3] as const } : { fill: [.1, .6, .3] as const }) })
      studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    }, kind)
  }
  const before = await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    return { revision: pdf.getRevision(), object: target.getContentObjects()[0]! }
  })
  expect(before.object.kind).toBe(kind)
  await expect(canvas).toHaveAttribute('aria-busy', 'false')
  const paper = (await canvas.boundingBox())!
  const [left, top, right, bottom] = before.object.bounds
  const x = paper.x + paper.width * (left + right) / 2, y = paper.y + paper.height * (top + bottom) / 2
  if (kind !== 'text') await page.mouse.click(x, y)
  await expect(canvas).toHaveAttribute('data-pdf-selected-object', before.object.id)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!, pageId = target.getId()
    const unitId = pdf.getId(), revision = pdf.getRevision(), geometry = target.getGeometry()
    const visible = document.querySelector<HTMLCanvasElement>('[data-pdf-current-page=true] .pdf-raster canvas[data-render-backend]')!
    const dpi = Math.max(1, Math.min(216, Math.floor(visible.width * 72 / (geometry.rotation % 180 ? geometry.height : geometry.width))))
    const prototype = Object.getPrototypeOf(pdf) as FPdf, renderPage = prototype.renderPage
    const putImageData = CanvasRenderingContext2D.prototype.putImageData, drawImage = CanvasRenderingContext2D.prototype.drawImage
    const buffers = new WeakMap<ArrayBufferLike, 'preview' | 'committed'>(), canvases = new WeakMap<HTMLCanvasElement, string>()
    let previewCanvas: HTMLCanvasElement | undefined, waiting = false, released = false, holding = true
    let previewDraws = 0, nativeWrites = 0, retainedSameCanvas = false
    let tile: HTMLCanvasElement | undefined, mergedPosition: number[] | undefined, backdropCount = 0
    const tilePositions: number[][] = []
    const releasedDraws: string[] = []
    let resolve: () => void = () => {}
    const gate = new Promise<void>(done => { resolve = done })
    prototype.renderPage = async function (this: FPdf, id: string, options: PdfRenderOptions = {}) {
      if (this.getId() !== unitId || id !== pageId || options.dpi !== dpi) return renderPage.call(this, id, options)
      const preview = options.contentObjectPreview !== undefined, committed = !preview && this.getRevision() > revision
      if (preview && options.dragBackdrop) backdropCount++
      if (committed && holding) { waiting = true; await gate; options.signal?.throwIfAborted() }
      const raster = await renderPage.call(this, id, options)
      if (preview || committed) buffers.set(raster.pixels.buffer, preview ? 'preview' : 'committed')
      return raster
    }
    CanvasRenderingContext2D.prototype.putImageData = function (this: CanvasRenderingContext2D, image, ...args: number[]) {
      const kind = buffers.get(image.data.buffer)
      if (kind) {
        canvases.set(this.canvas, kind)
        if (kind === 'preview') previewCanvas = this.canvas
        else { nativeWrites++; retainedSameCanvas = this.canvas === previewCanvas }
      }
      Reflect.apply(putImageData, this, [image, ...args])
    }
    CanvasRenderingContext2D.prototype.drawImage = function (this: CanvasRenderingContext2D, source, ...args: number[]) {
      if (source instanceof HTMLCanvasElement && (this.canvas === visible || this.canvas === previewCanvas)) {
        const kind = canvases.get(source) ?? 'base'
        // Only the page-sized backing can replace the visible page. During a
        // move the same smaller tile is first projected and then merged into it.
        if (this.canvas === visible && (released || !previewCanvas || source.width >= previewCanvas.width || source.height >= previewCanvas.height)) {
          if (kind === 'preview') previewDraws++
          if (released) releasedDraws.push(kind)
        } else if (previewCanvas && source.width < previewCanvas.width && source.height < previewCanvas.height) {
          const matrix = this.getTransform()
          const position = [matrix.e / matrix.a, matrix.f / matrix.d]
          if (this.canvas === visible) {
            tile ??= source
            if (source === tile) tilePositions.push(position)
          } else if (source === tile) mergedPosition = position
        }
      }
      Reflect.apply(drawImage, this, [source, ...args])
    }
    window.pdfTransformHandoff = {
      beginRelease: () => { released = true },
      release: () => { holding = false; resolve() },
      read: () => ({ waiting, previewDraws, releasedDraws: [...releasedDraws], nativeWrites, retainedSameCanvas,
        previewSize: previewCanvas ? [previewCanvas.width, previewCanvas.height] : [], tilePositions, mergedPosition, backdropCount }),
      restore: () => {
        holding = false; resolve(); prototype.renderPage = renderPage
        CanvasRenderingContext2D.prototype.putImageData = putImageData; CanvasRenderingContext2D.prototype.drawImage = drawImage
        delete window.pdfTransformHandoff
      },
    }
  })
  try {
    await page.mouse.move(x, y)
    await page.mouse.down()
    await page.mouse.move(x + paper.width * .05, y + paper.height * .025)
    await expect.poll(() => page.evaluate(() => window.pdfTransformHandoff!.read().tilePositions.length)).toBeGreaterThan(0)
    await page.mouse.move(x + paper.width * .1, y + paper.height * .05, { steps: 8 })
    await expect.poll(async () => JSON.parse((await canvas.getAttribute('data-pdf-object-preview')) ?? 'null')?.bounds[0]).toBeCloseTo(left + .1)
    await expect.poll(() => page.evaluate(() => window.pdfTransformHandoff!.read().previewDraws)).toBeGreaterThan(0)
    expect((await objects(page))[0]).toEqual(before.object)
    await page.evaluate(() => window.pdfTransformHandoff!.beginRelease())
    await page.mouse.up()
    await expect.poll(() => page.evaluate(() => window.pdfTransformHandoff!.read().waiting)).toBe(true)
    await expect(canvas).toHaveAttribute('aria-busy', 'true')
    await expect(canvas).not.toHaveAttribute('data-pdf-object-preview', /./)
    await expect.poll(() => page.evaluate(() => window.pdfTransformHandoff!.read().releasedDraws.length)).toBeGreaterThan(0)
    const held = await page.evaluate(() => window.pdfTransformHandoff!.read())
    expect(held.backdropCount).toBe(1)
    const first = held.tilePositions[0]!, last = held.tilePositions.at(-1)!
    // The tile offset is rounded once per position in native page units.
    expect(Math.abs(last[0]! - first[0]! - .05 * held.previewSize[0]!)).toBeLessThanOrEqual(1)
    expect(Math.abs(last[1]! - first[1]! - .025 * held.previewSize[1]!)).toBeLessThanOrEqual(1)
    expect(held.mergedPosition?.[0]).toBeCloseTo(last[0]!, 3)
    expect(held.mergedPosition?.[1]).toBeCloseTo(last[1]!, 3)
    expect(held.releasedDraws.every(kind => kind === 'preview')).toBe(true)
    expect(held.previewSize.every(side => side > 1)).toBe(true)
    expect(held.nativeWrites).toBe(0)
    expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(before.revision + 1)
    await page.evaluate(() => window.pdfTransformHandoff!.release())
    await expect(canvas).toHaveAttribute('aria-busy', 'false')
    await expect.poll(() => page.evaluate(() => window.pdfTransformHandoff!.read().nativeWrites)).toBe(1)
    expect(await page.evaluate(() => window.pdfTransformHandoff!.read().retainedSameCanvas)).toBe(true)
    const moved = (await objects(page))[0]!
    expect(moved).toEqual({ ...before.object, bounds: moved.bounds })
    moved.bounds.forEach((value, i) => expect(value).toBeCloseTo(before.object.bounds[i]! + (i % 2 ? .05 : .1), 2))
    await viewport.press('ControlOrMeta+z')
    await expect.poll(async () => (await objects(page))[0]).toEqual(before.object)
    await viewport.press('ControlOrMeta+y')
    await expect.poll(async () => (await objects(page))[0]).toEqual(moved)
  } finally { await page.evaluate(() => window.pdfTransformHandoff?.restore()) }
})

test('canvas add text inserts a default text box immediately and respects a command lock', async ({ page }) => {
  const { canvas } = await open(page)
  const initial = (await objects(page)).length
  await canvas.click({ button: 'right', position: { x: 40, y: 40 } })
  await page.getByRole('menuitem', { name: '添加文字', exact: true }).click()
  await expect.poll(async () => (await objects(page)).length).toBe(initial + 1)
  expect((await objects(page)).at(-1)).toMatchObject({ kind: 'text', text: '' })
  await page.keyboard.press('Escape')
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    studio.acquireCommandLock(['pdf.command.insert.text-box'], { id: 'lock', message: 'Locked' }, { unitId: officeAPI.getActivePdf()!.getId() })
  })
  await canvas.click({ button: 'right', position: { x: 40, y: 40 } })
  await expect(page.getByRole('menuitem', { name: '添加文字', exact: true })).toBeDisabled()
})
