import { expect, test, type Locator, type Page } from '@playwright/test'
import { readFile } from 'node:fs/promises'
import { evaluateWorkbench } from './helpers/workbench-runtime'
import type { PdfContentObject } from '../../packages/office-studio/src/features/pdf/pdf-content-object-model.ts'

// These PDFs have native Tj/TJ/Do content and no
// OfficeViewerObjects. Parsing, rendering and writing use the production Worker.
declare global {
  interface Window { pdfNativeImportPermission?: { dispose(): void } }
}

async function importFixture(page: Page, signatureMarker = false) {
  test.setTimeout(120_000)
  const errors: string[] = []
  page.on('pageerror', error => errors.push(error.message))
  const name = signatureMarker ? 'native-import-signature-marker.pdf' : 'native-import.pdf'
  const buffer = await readFile(new URL(`../fixtures/pdf-native-import-editing/${name}`, import.meta.url))
  expect(buffer.includes(Buffer.from('OfficeViewerObjects'))).toBe(false)
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台', exact: true }).getByRole('tab', { name: '文档', exact: true }).click()
  const bridge = page.locator('#document-workspace .document-workbench').getByRole('textbox', { name: '文档文字输入', exact: true })
  const picker = page.waitForEvent('filechooser')
  await bridge.press('Control+o')
  await (await picker).setFiles({ name, mimeType: 'application/pdf', buffer })
  const workbench = page.locator('#pdf-workspace .pdf-workbench')
  await expect(page).toHaveURL(/#pdf$/)
  await expect(workbench).toBeVisible()
  await expect(page.locator('.file-context-name')).toHaveText(name)
  await expect(page.locator('.file-context-status')).toHaveText('无未保存更改')
  return { workbench, viewport: workbench.locator('.pdf-viewport'), errors }
}

async function currentPaper(page: Page, workbench: Locator, pageIndex: number) {
  await workbench.getByRole('complementary', { name: '页面缩略图', exact: true })
    .getByRole('button', { name: `第 ${pageIndex + 1} 页`, exact: true }).click()
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    studio.executeCommandSync('pdf.ui.set-zoom', { unitId: officeAPI.getActivePdf()!.getId(), zoom: 'fit-page' })
  })
  const paper = workbench.locator('[data-pdf-current-page="true"] .pdf-page-canvas')
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  await expect(paper.locator('[data-render-backend]').first()).toBeVisible()
  return paper
}

const model = (page: Page, pageIndex: number) => evaluateWorkbench(page, ({ officeAPI }, index) => {
  const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(index)!
  return { revision: pdf.getRevision(), canUndo: pdf.canUndo(), canRedo: pdf.canRedo(),
    pages: pdf.getPages(), objects: target.getContentObjects() }
}, pageIndex)

async function objectPosition(paper: Locator, object: PdfContentObject) {
  const box = await paper.boundingBox()
  if (!box) throw new Error('The imported PDF paper is not visible')
  return { x: (object.bounds[0] + object.bounds[2]) / 2 * box.width,
    y: (object.bounds[1] + object.bounds[3]) / 2 * box.height }
}

async function editNativeText(paper: Locator, object: PdfContentObject, value: string) {
  await paper.dblclick({ position: await objectPosition(paper, object) })
  const input = paper.getByRole('textbox', { name: '编辑页内文字', exact: true })
  await expect(input).toBeFocused()
  await expect(input).toHaveValue(object.text)
  await input.fill(value)
  await input.press('ControlOrMeta+Enter')
  await expect(input).toBeHidden()
}

const reopen = (page: Page) => evaluateWorkbench(page, async ({ officeAPI }) => {
  const original = officeAPI.getActivePdf()!
  const restored = await officeAPI.openPdf(await original.exportPdf(), { makeCurrent: false })
  try {
    return await Promise.all(restored.getPages().map(async (_, index) => {
      const target = restored.getPageByIndex(index)!
      return { geometry: target.getGeometry(), objects: target.getContentObjects(),
        text: (await target.getTextSpans()).map(span => span.text).join(' ') }
    }))
  } finally { officeAPI.closePdf(restored.getId()) }
})

const occurrences = (value: string, query: string) => value.split(query).length - 1

test('unembedded Helvetica paints letter strokes in page and Form text in the Worker', async ({ page }) => {
  await importFixture(page)
  const counts = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    const counts: number[] = []
    // First word of each show in PDF points. Solid fallback rectangles repeat
    // the same scanline through the entire letter height.
    const samples = [[42, 458, 18], [42, 412, 16], [46, 238, 12], [46, 158, 12]] as const
    for (const index of [0, 1]) {
      const { pixels, width, height } = await pdf.getPageByIndex(index)!.render({ dpi: 144 })
      const scale = (index === 0 ? width : height) / 360
      for (const [left, baseline, size] of samples) {
        const patterns = new Set<string>()
        for (let y = Math.floor(baseline * scale); y < (baseline + size) * scale; y++) {
          let row = ''
          for (let x = Math.floor(left * scale); x < (left + size * 3) * scale; x++) {
            const offset = index === 0 ? (height - 1 - y) * width + x : x * width + y
            row += pixels[offset * 4]! < 128 ? '1' : '0'
          }
          if (row.includes('1')) patterns.add(row)
        }
        counts.push(patterns.size)
      }
    }
    return counts
  })
  expect(Math.min(...counts), JSON.stringify(counts)).toBeGreaterThan(4)
})

test('the image inspector and Facade edit imported image opacity through one durable action', async ({ page }) => {
  const { workbench } = await importFixture(page)
  const paper = await currentPaper(page, workbench, 0)
  const before = await model(page, 0)
  const original = before.objects.find(object => object.kind === 'image' && object.image)!
  await paper.click({ position: await objectPosition(paper, original) })
  const opened = await evaluateWorkbench(page, ({ officeAPI, studio }) =>
    studio.executeCommandSync('pdf.ui.object-properties', { unitId: officeAPI.getActivePdf()!.getId() }))
  expect(opened).toBe(true)
  const opacity = workbench.getByRole('spinbutton', { name: '图片不透明度' })
  await expect(opacity).toHaveValue('100')
  await opacity.fill('50')
  await workbench.getByRole('button', { name: '应用属性', exact: true }).click()
  const inspect = () => evaluateWorkbench(page, ({ officeAPI }, id) => {
    const pdf = officeAPI.getActivePdf()!, image = pdf.getPageByIndex(0)!.getImages().find(entry => entry.getId() === id)!
    return { opacity: image.getOpacity(), asset: image.getAssetId(), revision: pdf.getRevision() }
  }, original.id)
  await expect.poll(inspect).toEqual({ opacity: .5, asset: original.image!.assetId, revision: before.revision + 1 })
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.undo())
  await expect.poll(async () => (await inspect()).opacity).toBe(1)
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.redo())
  await expect.poll(async () => (await inspect()).opacity).toBe(.5)
  const saved = await reopen(page)
  expect(saved[0]!.objects.find(object => object.id === original.id)?.image?.opacity).toBe(.5)
})

test('ordinal replacement updates the editable native target with one undo and retains the other showing operation', async ({ page }) => {
  const { errors } = await importFixture(page)
  const before = await model(page, 0)
  const original = before.objects.find(object => object.text === 'Native TJ page 1')!
  const count = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return pdf.replaceText('Native', '修订', { occurrence: 1, matchCase: true, pageIds: [pdf.getPages()[0]!.id] })
  })
  expect(count).toBe(1)
  const edited = await model(page, 0)
  expect(edited.revision).toBe(before.revision + 1)
  expect(edited.objects.find(object => object.id === original.id)?.text).toBe('修订 TJ page 1')
  expect(edited.objects.filter(object => object.id !== original.id)).toEqual(before.objects.filter(object => object.id !== original.id))
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.undo())
  expect((await model(page, 0)).objects).toEqual(before.objects)
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.redo())
  const saved = await reopen(page)
  expect(saved[0]!.objects.some(object => object.text === '修订 TJ page 1')).toBe(true)
  expect(saved[0]!.objects.some(object => object.text === 'Native Tj page 1')).toBe(true)
  expect(saved[1]!.objects.some(object => object.text === 'Native TJ page 2')).toBe(true)
  expect(errors).toEqual([])
})

test('a legacy raw PDF replacement restores its current editable text and survives an object edit and native reopen', async ({ page }) => {
  const { errors } = await importFixture(page)
  const output = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const original = officeAPI.getActivePdf()!, snapshot = original.save()
    const legacy = await officeAPI.restorePdf({ ...snapshot, id: 'pdf-legacy-replacement', pages: snapshot.pages.map((page, index) => index ? page
      : { ...page, textEdits: [{ query: 'Native Tj', replacement: 'Prior raw', matchCase: true, wholeWord: false, expectedCount: 1 }] }) }, { makeCurrent: false })
    try {
      const first = legacy.getPageByIndex(0)!
      const id = original.getPageByIndex(0)!.getContentObjects().find(object => object.text === 'Native Tj page 1')!.id
      const text = () => first.getContentObjects().find(object => object.id === id)?.text
      const prior = text()
      const changed = first.updateContentObject(id, { text: 'Author text page 1' })
      const edited = text(), prefix = legacy.save().pages[0]!.textEditsBeforeObjects
      const undo = legacy.undo(), undone = text()
      const redo = legacy.redo()
      const saved = await officeAPI.openPdf(await legacy.exportPdf(), { makeCurrent: false })
      try {
        const texts = saved.getPageByIndex(0)!.getContentObjects().filter(object => object.kind === 'text').map(object => object.text)
        return { prior, changed, edited, undo, undone, redo, prefix, texts }
      } finally { officeAPI.closePdf(saved.getId()) }
    } finally { officeAPI.closePdf(legacy.getId()) }
  })
  expect(output).toMatchObject({ prior: 'Prior raw page 1', changed: true, edited: 'Author text page 1', undo: true,
    undone: 'Prior raw page 1', redo: true, prefix: 1 })
  expect(output.texts).toContain('Author text page 1')
  expect(output.texts).toContain('Native TJ page 1')
  expect(output.texts).not.toContain('Prior raw page 1')
  expect(output.texts).not.toContain('Native Tj page 1')
  expect(errors).toEqual([])
})

for (const pageIndex of [0, 1]) {
  for (const operator of ['Tj', 'TJ']) {
    test(`ordinary PDF ${operator} text is editable by default, with one history and native reopen: page ${pageIndex + 1}`, async ({ page }) => {
      const { workbench, viewport, errors } = await importFixture(page)
      const paper = await currentPaper(page, workbench, pageIndex)
      const before = await model(page, pageIndex)
      const original = `Native ${operator} page ${pageIndex + 1}`, replacement = `Edited ${operator} page ${pageIndex + 1}`
      const targets = before.objects.filter(object => object.kind === 'text' && object.text === original)
      expect(targets).toHaveLength(1)
      expect(before.objects.filter(object => object.kind === 'image')).toHaveLength(3)
      expect(before.objects.filter(object => object.text === 'Shared form text')).toHaveLength(2)
      expect(before.pages.map(({ width, height, rotation }) => [width, height, rotation])).toEqual([[360, 540, 0], [360, 540, 90]])
      expect([before.revision, before.canUndo, before.canRedo]).toEqual([0, false, false])
      // No select-object command is issued: an editable imported unit must
      // already enter the same object-selection mode as a newly created PDF.
      await paper.click({ position: await objectPosition(paper, targets[0]!) })
      await expect(paper).toHaveAttribute('data-pdf-selected-object', targets[0]!.id)
      expect(await model(page, pageIndex)).toEqual(before)
      await editNativeText(paper, targets[0]!, replacement)
      const edited = await model(page, pageIndex)
      expect(edited.revision).toBe(before.revision + 1)
      expect(edited.objects.filter(object => object.text === replacement)).toHaveLength(1)
      expect(edited.objects.filter(object => object.text === original)).toHaveLength(0)
      expect(edited.objects.filter(object => object.id !== targets[0]!.id)).toEqual(before.objects.filter(object => object.id !== targets[0]!.id))
      await expect(page.locator('.file-context-status')).toHaveText('未保存更改')
      await viewport.press('ControlOrMeta+z')
      const undone = await model(page, pageIndex)
      expect(undone.objects).toEqual(before.objects)
      expect(undone.canUndo).toBe(false)
      expect(undone.canRedo).toBe(true)
      await viewport.press('ControlOrMeta+y')
      expect((await model(page, pageIndex)).objects).toEqual(edited.objects)
      const saved = await reopen(page)
      expect(saved[pageIndex]!.objects.filter(object => object.text === replacement)).toHaveLength(1)
      expect(occurrences(saved[pageIndex]!.text, replacement)).toBe(1)
      expect(occurrences(saved[pageIndex]!.text, original)).toBe(0)
      expect(saved[pageIndex]!.objects.filter(object => object.kind === 'image')).toHaveLength(3)
      const other = pageIndex === 0 ? 1 : 0
      expect(occurrences(saved[other]!.text, `Native ${operator} page ${other + 1}`)).toBe(1)
      expect(errors).toEqual([])
    })
  }

  test(`selecting and cancelling ordinary native PDF text preserves model, history and dirty state: page ${pageIndex + 1}`, async ({ page }) => {
    const { workbench, errors } = await importFixture(page)
    const paper = await currentPaper(page, workbench, pageIndex), before = await model(page, pageIndex)
    const target = before.objects.find(object => object.kind === 'text' && object.text === `Native Tj page ${pageIndex + 1}`)
    expect(target).toBeDefined()
    await paper.click({ position: await objectPosition(paper, target!) })
    await expect(paper).toHaveAttribute('data-pdf-selected-object', target!.id)
    expect(await model(page, pageIndex)).toEqual(before)
    await paper.dblclick({ position: await objectPosition(paper, target!) })
    const input = paper.getByRole('textbox', { name: '编辑页内文字', exact: true })
    await expect(input).toBeFocused()
    await input.fill('Cancelled native text')
    await input.press('Escape')
    await expect(input).toBeHidden()
    expect(await model(page, pageIndex)).toEqual(before)
    await expect(page.locator('.file-context-status')).toHaveText('无未保存更改')
    const saved = await reopen(page)
    expect(occurrences(saved[pageIndex]!.text, target!.text)).toBe(1)
    expect(occurrences(saved[pageIndex]!.text, 'Cancelled native text')).toBe(0)
    expect(errors).toEqual([])
  })

  test(`editing one repeated Form invocation leaves its sibling and images intact: page ${pageIndex + 1}`, async ({ page }) => {
    const { workbench, viewport, errors } = await importFixture(page)
    const paper = await currentPaper(page, workbench, pageIndex), before = await model(page, pageIndex)
    const forms = before.objects.filter(object => object.kind === 'text' && object.text === 'Shared form text')
      .sort((a, b) => a.bounds[1] - b.bounds[1] || a.bounds[0] - b.bounds[0])
    expect(forms).toHaveLength(2)
    expect(forms[0]!.id).not.toBe(forms[1]!.id)
    expect(forms[0]!.bounds).not.toEqual(forms[1]!.bounds)
    await editNativeText(paper, forms[0]!, 'Edited form instance')
    const edited = await model(page, pageIndex)
    expect(edited.revision).toBe(before.revision + 1)
    expect(edited.objects.find(object => object.id === forms[1]!.id)).toEqual(forms[1])
    expect(edited.objects.filter(object => object.kind === 'image')).toEqual(before.objects.filter(object => object.kind === 'image'))
    await viewport.press('ControlOrMeta+z')
    expect((await model(page, pageIndex)).objects).toEqual(before.objects)
    expect((await model(page, pageIndex)).canUndo).toBe(false)
    await viewport.press('ControlOrMeta+y')
    expect((await model(page, pageIndex)).objects).toEqual(edited.objects)
    const saved = await reopen(page)
    expect(saved[pageIndex]!.objects.filter(object => object.text === 'Shared form text')).toHaveLength(1)
    expect(saved[pageIndex]!.objects.filter(object => object.text === 'Edited form instance')).toHaveLength(1)
    expect(occurrences(saved[pageIndex]!.text, 'Shared form text')).toBe(1)
    expect(occurrences(saved[pageIndex]!.text, 'Edited form instance')).toBe(1)
    expect(saved[pageIndex]!.objects.filter(object => object.kind === 'image')).toHaveLength(3)
    expect(saved[pageIndex === 0 ? 1 : 0]!.objects.filter(object => object.text === 'Shared form text')).toHaveLength(2)
    expect(errors).toEqual([])
  })
}

test('an ordinary native PDF image can be selected and dragged with one reversible edit and native reopen', async ({ page }) => {
  const { workbench, viewport, errors } = await importFixture(page)
  const paper = await currentPaper(page, workbench, 0), before = await model(page, 0)
  const images = before.objects.filter(object => object.kind === 'image')
    .sort((a, b) => (b.bounds[2] - b.bounds[0]) - (a.bounds[2] - a.bounds[0]))
  expect(images).toHaveLength(3)
  const target = images[0]!, position = await objectPosition(paper, target), box = (await paper.boundingBox())!
  await paper.click({ position })
  await expect(paper).toHaveAttribute('data-pdf-selected-object', target.id)
  expect(await model(page, 0)).toEqual(before)
  await page.mouse.move(box.x + position.x, box.y + position.y)
  await page.mouse.down()
  await page.mouse.move(box.x + position.x + 24, box.y + position.y + 16, { steps: 8 })
  await page.mouse.up()
  const edited = await model(page, 0), moved = edited.objects.find(object => object.id === target.id)!
  expect(edited.revision).toBe(before.revision + 1)
  expect(moved.bounds[0]).toBeCloseTo(target.bounds[0] + 24 / box.width, 3)
  expect(moved.bounds[1]).toBeCloseTo(target.bounds[1] + 16 / box.height, 3)
  expect(moved.image).toEqual(target.image)
  expect(edited.objects.filter(object => object.id !== target.id)).toEqual(before.objects.filter(object => object.id !== target.id))
  await viewport.press('ControlOrMeta+z')
  expect((await model(page, 0)).objects).toEqual(before.objects)
  expect((await model(page, 0)).canUndo).toBe(false)
  await viewport.press('ControlOrMeta+y')
  const saved = await reopen(page), savedImages = saved[0]!.objects.filter(object => object.kind === 'image')
  expect(savedImages).toHaveLength(3)
  expect(savedImages.filter(object => object.bounds.every((value, index) => Math.abs(value - moved.bounds[index]!) < 1e-5))).toHaveLength(1)
  expect(savedImages.filter(object => object.bounds.every((value, index) => Math.abs(value - target.bounds[index]!) < 1e-5))).toHaveLength(0)
  expect(errors).toEqual([])
})

test('permission denial keeps imported native text unchanged through Canvas and Facade entry points', async ({ page }) => {
  const { workbench, errors } = await importFixture(page)
  const paper = await currentPaper(page, workbench, 0), before = await model(page, 0)
  const target = before.objects.find(object => object.text === 'Native Tj page 1')
  expect(target).toBeDefined()
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    window.pdfNativeImportPermission = officeAPI.registerPdfPermissionProvider(pdf.getId(), ({ action }) => action !== 'edit')
  })
  try {
    await paper.dblclick({ position: await objectPosition(paper, target!) })
    await expect(paper.getByRole('textbox', { name: '编辑页内文字', exact: true })).toBeHidden()
    const result = await evaluateWorkbench(page, ({ officeAPI }, id) => {
      const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
      let error = ''
      try { target.updateContentObject(id, { text: 'Forbidden edit' }) }
      catch (reason) { error = reason instanceof Error ? reason.message : String(reason) }
      return { allowed: pdf.can('edit'), error }
    }, target!.id)
    expect(result.allowed).toBe(false)
    expect(result.error).toMatch(/permission/i)
    expect(await model(page, 0)).toEqual(before)
    await expect(page.locator('.file-context-status')).toHaveText('无未保存更改')
  } finally {
    await evaluateWorkbench(page, () => { window.pdfNativeImportPermission?.dispose(); delete window.pdfNativeImportPermission })
  }
  expect(errors).toEqual([])
})

test('a native PDF signature marker preserves the existing edit rejection and original model', async ({ page }) => {
  const { workbench, errors } = await importFixture(page, true)
  const paper = await currentPaper(page, workbench, 0), before = await model(page, 0)
  const target = before.objects.find(object => object.text === 'Native Tj page 1')
  expect(target).toBeDefined()
  await paper.dblclick({ position: await objectPosition(paper, target!) })
  await expect(paper.getByRole('textbox', { name: '编辑页内文字', exact: true })).toBeHidden()
  const result = await evaluateWorkbench(page, ({ officeAPI }, id) => {
    const pdf = officeAPI.getActivePdf()!
    let error = ''
    try { pdf.getPageByIndex(0)!.updateContentObject(id, { text: 'Signature-invalidating edit' }) }
    catch (reason) { error = reason instanceof Error ? reason.message : String(reason) }
    return { markerDetected: pdf.getInformation().source?.signed, allowed: pdf.can('edit'), error }
  }, target!.id)
  expect(result.markerDetected).toBe(true)
  expect(result.allowed).toBe(false)
  expect(result.error).toMatch(/digital signature/i)
  expect(await model(page, 0)).toEqual(before)
  await expect(page.locator('.file-context-status')).toHaveText('无未保存更改')
  expect(errors).toEqual([])
})
