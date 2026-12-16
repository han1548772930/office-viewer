import { inflateSync } from 'node:zlib'
import { readFile } from 'node:fs/promises'
import { expect, test, type Download, type Locator, type Page } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

test.use({ permissions: ['clipboard-read', 'clipboard-write'] })

const activePaperSelector = '[data-pdf-current-page="true"] .pdf-page-canvas'

async function openPdfToolTab(workbench: Locator, name: '文件' | '表单' | '脱敏'): Promise<void> {
  const tab = workbench.getByRole('tab', { name, exact: true })
  if (await tab.isVisible()) { await tab.click(); return }
  const tools = { 文件: ['视图', '文件工具'], 表单: ['插入', '表单工具'], 脱敏: ['批注', '脱敏工具'] } as const
  const [parent, trigger] = tools[name]
  await workbench.getByRole('tab', { name: parent, exact: true }).click()
  await workbench.getByRole('button', { name: trigger, exact: true }).click()
  await expect(tab).toHaveAttribute('aria-selected', 'true')
}

async function zoomPdf(page: Page, workbench: Locator, value: string): Promise<void> {
  const active = await workbench.locator('[role="tab"][aria-selected="true"]').textContent()
  await workbench.getByRole('tab', { name: '视图', exact: true }).click()
  await workbench.getByRole('combobox', { name: '缩放', exact: true }).click()
  await page.getByRole('option', { name: value, exact: true }).click()
  if (active && active !== '视图') await workbench.getByRole('tab', { name: active, exact: true }).click()
}


function encodedPdf(objects: readonly string[], infoObject?: number): Buffer {
  let pdf = '%PDF-1.7\n'
  const xref = ['0000000000 65535 f \n']
  for (const [index, value] of objects.entries()) {
    xref.push(`${String(pdf.length).padStart(10, '0')} 00000 n \n`)
    pdf += `${index + 1} 0 obj\n${value}\nendobj\n`
  }
  const start = pdf.length
  pdf += `xref\n0 ${xref.length}\n${xref.join('')}trailer\n<< /Size ${xref.length} /Root 1 0 R${infoObject ? ` /Info ${infoObject} 0 R` : ''} >>\nstartxref\n${start}\n%%EOF\n`
  return Buffer.from(pdf, 'latin1')
}

function nativePdfFixture(quadLink = false): Buffer {
  const stream = (text: string) => {
    const content = `BT /F1 18 Tf 36 240 Td (${text}) Tj ET`
    return `<< /Length ${content.length} >>\nstream\n${content}\nendstream`
  }
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R /Outlines 9 0 R >>',
    '<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 /Resources << /Font << /F1 5 0 R >> >> /MediaBox [0 0 240 320] >>',
    '<< /Type /Page /Parent 2 0 R /Contents 6 0 R /Annots [13 0 R 14 0 R] >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 360 300] /Contents 7 0 R >>',
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>',
    stream('Alpha alpha'),
    stream('alphabet Alpha'),
    '<< /Title (Workbench fixture) /Author (Office Studio) >>',
    '<< /Type /Outlines /First 10 0 R /Last 10 0 R /Count 3 >>',
    '<< /Title (Chapters) /Parent 9 0 R /First 11 0 R /Last 12 0 R /Count 2 >>',
    '<< /Title (First chapter) /Parent 10 0 R /Next 12 0 R /Dest [3 0 R /Fit] >>',
    '<< /Title (Second chapter) /Parent 10 0 R /Prev 11 0 R /Dest [4 0 R /Fit] >>',
    `<< /Type /Annot /Subtype /Link /Rect [36 218 118 246] ${quadLink ? '/QuadPoints [36 246 118 246 36 236 118 236 36 218 118 218 118 224 36 224]' : ''} /Border [0 0 0] /Dest [4 0 R /Fit] >>`,
    '<< /Type /Annot /Subtype /Link /Rect [145 218 195 246] /Border [0 0 0] /A << /S /URI /URI (https://office.test/) >> >>',
  ]
  return encodedPdf(objects, 8)
}

function preciseDestinationFixture(): Buffer {
  return encodedPdf([
    '<< /Type /Catalog /Pages 2 0 R /Outlines 7 0 R /Names << /Dests << /Names [(position) [4 0 R /XYZ 150 600 2]] >> >> >>',
    '<< /Type /Pages /Kids [3 0 R 4 0 R 5 0 R] /Count 3 /MediaBox [0 0 600 800] /Resources << >> >>',
    '<< /Type /Page /Parent 2 0 R /Contents 6 0 R /Annots [9 0 R] >>',
    '<< /Type /Page /Parent 2 0 R /Contents 6 0 R >>',
    '<< /Type /Page /Parent 2 0 R /Contents 6 0 R >>',
    '<< /Length 0 >>\nstream\n\nendstream',
    '<< /Type /Outlines /First 8 0 R /Last 8 0 R /Count 1 >>',
    '<< /Title (Precise target) /Parent 7 0 R /Dest (position) >>',
    '<< /Type /Annot /Subtype /Link /Rect [30 700 150 760] /Border [0 0 1] /Dest (position) >>',
  ])
}

function formPdfFixture(nameAppearance = ''): Buffer {
  const appearance = (content: string) => `<< /Type /XObject /Subtype /Form /BBox [0 0 24 24] /Resources << >> /Length ${content.length} >>\nstream\n${content}\nendstream`
  const body = (text: string) => {
    const content = `BT /F1 12 Tf 24 248 Td (${text}) Tj ET`
    return `<< /Length ${content.length} >>\nstream\n${content}\nendstream`
  }
  return encodedPdf([
    '<< /Type /Catalog /Pages 2 0 R /AcroForm 8 0 R >>', // 1
    '<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 /Resources << /Font << /F1 5 0 R >> >> /MediaBox [0 0 240 320] >>', // 2
    '<< /Type /Page /Parent 2 0 R /Contents 6 0 R /Annots [9 0 R 10 0 R 12 0 R] >>', // 3
    '<< /Type /Page /Parent 2 0 R /Contents 7 0 R /Annots [13 0 R 14 0 R 15 0 R] >>', // 4
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>', // 5
    body('Personal details'), body('Location and read-only values'), // 6, 7
    '<< /Fields [9 0 R 10 0 R 11 0 R 14 0 R 15 0 R] /DR << /Font << /F1 5 0 R >> >> /DA (/F1 10 Tf 0 g) /NeedAppearances true >>', // 8
    `<< /Type /Annot /Subtype /Widget /FT /Tx /T (Name) /TU (Name) /V (Initial) /DV (Default) /MaxLen 20 /Rect [24 190 210 216] /P 3 0 R /DA (/F1 10 Tf 0 g) ${nameAppearance} >>`, // 9
    '<< /Type /Annot /Subtype /Widget /FT /Btn /T (Agree) /TU (Agree) /V /Off /DV /Off /AS /Off /Rect [24 150 48 174] /P 3 0 R /AP << /N << /Off 16 0 R /Yes 17 0 R >> >> >>', // 10
    '<< /FT /Btn /Ff 32768 /T (Option) /TU (Option) /V /A /DV /A /Kids [12 0 R 13 0 R] >>', // 11
    '<< /Type /Annot /Subtype /Widget /Parent 11 0 R /Rect [60 150 84 174] /P 3 0 R /AS /A /AP << /N << /Off 16 0 R /A 17 0 R >> >> >>', // 12
    '<< /Type /Annot /Subtype /Widget /Parent 11 0 R /Rect [24 190 48 214] /P 4 0 R /AS /Off /AP << /N << /Off 16 0 R /B 17 0 R >> >> >>', // 13
    '<< /Type /Annot /Subtype /Widget /FT /Ch /Ff 131072 /T (City) /TU (City) /V (a) /DV (a) /Opt [[(a) (Alpha city)] [(b) (Beta city)] [() (Unspecified city)]] /Rect [56 190 210 216] /P 4 0 R /DA (/F1 10 Tf 0 g) >>', // 14
    '<< /Type /Annot /Subtype /Widget /FT /Tx /Ff 1 /T (Locked) /TU (Locked) /V (Read only) /Rect [24 140 210 170] /P 4 0 R /DA (/F1 10 Tf 0 g) >>', // 15
    appearance('0 G 1 w 1 1 22 22 re S'), appearance('0 G 1 w 1 1 22 22 re S 4 4 m 20 20 l 20 4 m 4 20 l S'), // 16, 17
    '<< /Title (AcroForm sample) /Author (PDF Author) >>', // 18
  ], 18)
}

function singlePagePdfFixture(text: string, includeImage = false): Buffer {
  const content = `BT /F1 14 Tf 24 240 Td (${text}) Tj ET${includeImage ? '\nq 28 0 0 28 184 24 cm /Sample Do Q' : ''}`
  return encodedPdf([
    '<< /Type /Catalog /Pages 2 0 R >>',
    `<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 240 320] /Resources << /Font << /F1 4 0 R >> ${includeImage ? '/XObject << /Sample 6 0 R >> ' : ''}>> >>`,
    '<< /Type /Page /Parent 2 0 R /Contents 5 0 R >>',
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>',
    `<< /Length ${content.length} >>\nstream\n${content}\nendstream`,
    ...(includeImage ? ['<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /ASCIIHexDecode /Length 7 >>\nstream\nFF0000>\nendstream'] : []),
  ])
}

async function openSource(page: Page, source = nativePdfFixture()): Promise<void> {
  await page.goto('/')
  await page.locator('.file-picker-host input[type=file]').setInputFiles({
    name: 'workbench.pdf', mimeType: 'application/pdf', buffer: source,
  })
  await expect(page.locator('.pdf-workbench .pdf-viewport [data-pdf-current-page="true"] canvas[data-render-backend]')).toBeVisible()
  await expect(page.locator('.pdf-workbench .pdf-viewport [data-pdf-current-page="true"] .pdf-page-canvas')).toHaveAttribute('aria-busy', 'false')
}

async function openBlankPdf(page: Page, width: number, height: number): Promise<void> {
  await openSource(page, encodedPdf([
    '<< /Type /Catalog /Pages 2 0 R >>',
    `<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 ${width} ${height}] /Resources << >> >>`,
    '<< /Type /Page /Parent 2 0 R >>',
  ]))
}

async function openObjectInspector(page: Page): Promise<Locator> {
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) =>
    studio.executeCommandSync('pdf.ui.object-properties', { unitId: officeAPI.getActivePdf()!.getId(), value: 'open' }))).toBe(true)
  const panel = page.getByRole('complementary', { name: 'PDF 对象属性' })
  await expect(panel).toBeVisible()
  return panel
}

async function selectPageText(page: Page): Promise<void> {
  await page.locator('.pdf-workbench').getByRole('combobox', { name: '选择模式' }).click()
  await page.getByRole('option', { name: '选择文字', exact: true }).click()
}

async function saveAndReopenPdf(page: Page, viewport: Locator, artifactPath?: string): Promise<void> {
  const previousId = await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()?.getId())
  const downloading = page.waitForEvent('download')
  await viewport.press('ControlOrMeta+s')
  const download = await downloading
  if (artifactPath) await download.saveAs(artifactPath)
  const path = await download.path()
  if (!path) throw new Error('The native PDF download has no local file.')
  await page.locator('.file-picker-host input[type=file]').setInputFiles({
    name: download.suggestedFilename(), mimeType: 'application/pdf', buffer: await readFile(path),
  })
  await expect.poll(async () => {
    const currentId = await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()?.getId())
    return !!currentId && currentId !== previousId
  }).toBe(true)
  await expect(viewport.locator(activePaperSelector)).toHaveAttribute('aria-busy', 'false')
}

test('PDF thumbnail copy retains the source page and preserves one undo history through native saving', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  const thumbnails = workbench.getByRole('complementary', { name: '页面缩略图' })
  const before = await evaluateWorkbench(page, ({ officeAPI }) => ({ ids: officeAPI.getActivePdf()!.getPages().map(page => page.id), revision: officeAPI.getActivePdf()!.getRevision() }))
  await thumbnails.getByRole('button', { name: '第 1 页', exact: true }).click({ button: 'right' })
  const copy = page.getByRole('menuitem', { name: '复制页面', exact: true })
  await expect(copy).toBeEnabled()
  const tiles = page.locator('.pdf-quick-tile:visible')
  await expect(tiles).toHaveCount(3)
  await expect.poll(() => tiles.evaluateAll(items => {
    const frames = items.map(item => item.getBoundingClientRect())
    return frames.length === 3 && frames.every((frame, index) =>
      frame.top === frames[0]!.top && frame.height >= 48 && (!index || frame.left > frames[index - 1]!.left))
  })).toBe(true)
  await copy.click()
  await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 3 页')
  const copied = await evaluateWorkbench(page, ({ officeAPI }) => ({ ids: officeAPI.getActivePdf()!.getPages().map(page => page.id), revision: officeAPI.getActivePdf()!.getRevision() }))
  expect(copied.ids[0]).toBe(before.ids[0])
  expect(copied.ids[2]).toBe(before.ids[1])
  expect(copied.ids[1]).not.toBe(before.ids[0])
  expect(copied.revision).toBe(before.revision + 1)
  await viewport.press('ControlOrMeta+z')
  await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 2 页')
  await viewport.press('ControlOrMeta+y')
  await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 3 页')
  await saveAndReopenPdf(page, viewport)
  await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 3 页')
  const text = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return await Promise.all(pdf.getPages().map(page => pdf.getPageText(page.id)))
  })
  expect(text[0]!.map(span => span.text)).toEqual(text[1]!.map(span => span.text))
  expect(text[2]!.some(span => span.text.includes('alphabet Alpha'))).toBe(true)
})

test('PDF organizer accepts single-page copy and keeps its grid open', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  await workbench.getByRole('button', { name: '组织页面', exact: true }).click()
  const organizer = page.getByRole('dialog', { name: '组织页面', exact: true })
  await organizer.getByRole('button', { name: '第 2 页', exact: true }).click({ modifiers: ['ControlOrMeta'] })
  await expect(organizer.getByRole('button', { name: '复制页面', exact: true })).toBeDisabled()
  await organizer.getByRole('button', { name: '第 1 页', exact: true }).click()
  await expect(organizer.getByRole('button', { name: '复制页面', exact: true })).toBeEnabled()
  await organizer.getByRole('button', { name: '复制页面', exact: true }).click()
  await expect(organizer.getByRole('status')).toHaveText('共 3 页')
  await expect(organizer).toBeVisible()
  await expect(workbench.locator('.pdf-viewport')).toHaveAccessibleName('PDF 第 1 页，共 3 页')
  await page.keyboard.press('Escape')
  await expect(organizer).toBeHidden()
})

test('native PDF page copies own independent widgets while the original cross-page radio group remains intact', async ({ page }) => {
  await openSource(page, formPdfFixture())
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, original = pdf.getPageByIndex(0)!, originalId = original.getId()
    const copy = await original.copyAsync()
    if (!copy) throw new Error('The native copy was not accepted')
    const copiedFields = pdf.getFormFields(copy.pageId)
    const name = copiedFields.find(field => field.name.endsWith('.Name'))!
    const changed = pdf.setFormFieldValue(name.fieldId, { kind: 'text', text: 'Independent name' })
    const originalName = pdf.getFormFields(originalId).find(field => field.name === 'Name')!.value
    const originalOption = pdf.getFormFields().filter(field => field.name === 'Option').map(field => field.pageId)
    const copiedOption = copiedFields.filter(field => field.name.endsWith('.Option')).map(field => field.pageId)
    const reopened = await officeAPI.openPdf(await pdf.exportPdf(), { makeCurrent: false })
    return { changed, originalName, copied: reopened.getPageByIndex(1)!.getFormFields().find(field => field.name.endsWith('.Name'))!.value,
      originalOptionCount: originalOption.length, copiedOptionCount: copiedOption.length,
      copyOnly: copiedOption.every(id => id === copy.pageId), copiedCount: copiedFields.length }
  })
  expect(result).toEqual({ changed: true, originalName: { kind: 'text', text: 'Initial' }, copied: { kind: 'text', text: 'Independent name' },
    originalOptionCount: 2, copiedOptionCount: 1, copyOnly: true, copiedCount: 3 })
})

test('PDF thumbnail navigation, page edit, undo and native download use the same page model', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  const thumbnails = workbench.getByLabel('页面缩略图')
  await thumbnails.getByRole('button', { name: '第 2 页', exact: true }).click()
  await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 2 页')
  await thumbnails.getByRole('button', { name: '第 2 页', exact: true }).click({ button: 'right' })
  await page.getByRole('menuitem', { name: '向前移动', exact: true }).click()
  await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 2 页')
  await viewport.press('ControlOrMeta+z')
  await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 2 页')
  await viewport.press('ControlOrMeta+y')
  await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 2 页')
  await zoomPdf(page, workbench, '100%')
  await expect(viewport.locator(activePaperSelector)).toHaveCSS('width', '480px')

  await saveAndReopenPdf(page, viewport)
  await expect.poll(() => viewport.evaluate(element => {
    const scale = Math.min((element.clientWidth - 48) / 360, (element.clientHeight - 48) / 320)
    const paper = element.querySelector('[data-pdf-current-page="true"] .pdf-page-canvas')!
    return Math.abs(paper.getBoundingClientRect().width - 360 * scale) < 2
  })).toBe(true)
  await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 2 页')
  await openPdfToolTab(workbench, '文件')
  await workbench.getByRole('button', { name: '文档信息', exact: true }).click()
  const information = page.getByRole('dialog', { name: '文档信息' })
  await expect(information.getByText('Workbench fixture', { exact: true })).toBeVisible()
  await expect(information.getByText('360 × 300 pt', { exact: true })).toBeVisible()
  await page.keyboard.press('Escape')
  await expect(information).toBeHidden()
  await expect(viewport).toBeFocused()
})

test('PDF thumbnail page edits and drag reorder follow the shared command lock', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const thumbnails = workbench.getByRole('complementary', { name: '页面缩略图' })
  const second = thumbnails.getByRole('button', { name: '第 2 页', exact: true })
  const items = thumbnails.getByRole('listitem')
  await expect(items.nth(1)).toHaveAttribute('draggable', 'true')
  const before = await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    const browser = window as Window & { pdfThumbnailLock?: { dispose(): void } }
    browser.pdfThumbnailLock = officeAPI.acquireCommandLock(['pdf.command.change-pages'],
      { id: 'thumbnail-mutation-test', message: '页面编辑正在锁定' }, { unitId: pdf.getId() })
    return { revision: pdf.getRevision(), pages: pdf.getPages().map(page => page.id) }
  })
  await expect(items.nth(1)).toHaveAttribute('draggable', 'false')
  await second.click({ button: 'right' })
  await expect(page.getByRole('menuitem', { name: '向前移动', exact: true })).toBeDisabled()
  await expect(page.getByRole('menuitem', { name: '向右旋转', exact: true })).toBeDisabled()
  await expect(page.getByRole('menuitem', { name: '提取页面', exact: true })).toBeEnabled()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return { revision: pdf.getRevision(), pages: pdf.getPages().map(page => page.id) }
  })).toEqual(before)

  await page.evaluate(() => {
    const browser = window as Window & { pdfThumbnailLock?: { dispose(): void } }
    browser.pdfThumbnailLock?.dispose()
    delete browser.pdfThumbnailLock
  })
  await expect(items.nth(1)).toHaveAttribute('draggable', 'true')
  await page.getByRole('menuitem', { name: '向前移动', exact: true }).click()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return { revision: pdf.getRevision(), pages: pdf.getPages().map(page => page.id) }
  })).toEqual({ revision: before.revision + 1, pages: before.pages.slice().reverse() })
})

test('PDF case-sensitive whole-word search follows hits to each native page and clears the active highlight', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await viewport.press('ControlOrMeta+f')
  const toolbar = workbench.getByRole('search', { name: 'PDF 查找' })
  const query = toolbar.getByRole('textbox', { name: '在 PDF 中查找' })
  await expect(query).toBeFocused()
  await toolbar.getByRole('checkbox', { name: '区分大小写' }).check()
  await toolbar.getByRole('checkbox', { name: '全词匹配' }).check()
  await query.fill('Alpha')
  await expect(toolbar.getByText('1 / 2', { exact: true })).toBeVisible()
  await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 2 页')
  await expect(viewport.locator('[data-pdf-find-highlights]')).toHaveCount(1)

  await toolbar.getByRole('button', { name: '下一个结果' }).click()
  await expect(toolbar.getByText('2 / 2', { exact: true })).toBeVisible()
  await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 2 页')
  await expect(viewport.locator('[data-pdf-find-highlights]')).toHaveCount(1)
  await query.press('Escape')
  await expect(toolbar).toBeHidden()
  await expect(viewport.locator('[data-pdf-find-highlights]')).toHaveCount(0)
  await expect(viewport).toBeFocused()
})

test('PDF search and copy geometry use the edited crop through history and native reopening', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  const pageText = () => evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    const spans = await pdf.getPageText(pdf.getPages()[0]!.id)
    return spans.map(span => span.text)
  })
  expect((await pageText()).join(' ')).toContain('Alpha')
  await workbench.getByRole('button', { name: '裁剪页面', exact: true }).click()
  const crop = page.getByRole('dialog', { name: '裁剪页面' })
  await crop.getByRole('spinbutton', { name: '左边裁剪' }).fill('60')
  await crop.getByRole('button', { name: '应用设置' }).click()
  await expect(crop).toBeHidden()
  await expect.poll(pageText).toEqual([])
  await viewport.press('ControlOrMeta+f')
  const find = workbench.getByRole('search', { name: 'PDF 查找' })
  const query = find.getByRole('textbox', { name: '在 PDF 中查找' })
  await find.getByRole('checkbox', { name: '区分大小写' }).check()
  await find.getByRole('checkbox', { name: '全词匹配' }).check()
  await query.fill('Alpha')
  await expect(find.getByText('1 / 1', { exact: true })).toBeVisible()
  await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 2 页')
  await query.press('Escape')
  await viewport.press('ControlOrMeta+z')
  await expect.poll(async () => (await pageText()).join(' ')).toContain('Alpha')
  await viewport.press('ControlOrMeta+y')
  await expect.poll(pageText).toEqual([])
  await saveAndReopenPdf(page, viewport)
  await expect.poll(pageText).toEqual([])
})

test('PDF outline navigates by the source page identity after reordering and removal', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await workbench.getByRole('tab', { name: '视图', exact: true }).click()
  await workbench.getByRole('button', { name: '目录导航', exact: true }).click()
  const outline = workbench.getByLabel('PDF 目录', { exact: true })
  const second = outline.getByText('Second chapter', { exact: true })
  await expect(outline.getByText('Chapters', { exact: true })).toBeVisible()
  await second.click()
  await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 2 页')

  expect(await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return studio.executeCommandSync('pdf.ui.move-earlier', { unitId: pdf.getId(), pageId: pdf.getPages()[1]!.id })
  })).toBe(true)
  await outline.getByText('First chapter', { exact: true }).click()
  await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 2 页')
  await second.click()
  await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 2 页')
  await workbench.getByRole('tab', { name: '开始', exact: true }).click()
  await workbench.getByRole('button', { name: '删除页面', exact: true }).click()
  await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 1 页')
  await second.click()
  await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 1 页')
})

test('PDF current-page bookmark can be edited directly from the outline and saved natively', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await workbench.getByRole('tab', { name: '视图', exact: true }).click()
  await workbench.getByRole('button', { name: '目录导航', exact: true }).click()
  const outline = workbench.getByRole('complementary', { name: 'PDF 目录' })
  await outline.getByRole('button', { name: '编辑书签', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '编辑书签', exact: true })
  const title = dialog.getByRole('textbox', { name: '书签标题', exact: true })
  await expect(title).toHaveValue('First chapter')
  await title.fill('First chapter updated')
  await dialog.getByRole('button', { name: '应用书签设置', exact: true }).click()
  await expect(dialog).toBeHidden()
  await expect(outline.getByText('First chapter updated', { exact: true })).toBeVisible()
  await expect(viewport).toBeFocused()
  await saveAndReopenPdf(page, viewport)
  await workbench.getByRole('tab', { name: '视图', exact: true }).click()
  await workbench.getByRole('button', { name: '目录导航', exact: true }).click()
  await outline.getByText('First chapter updated', { exact: true }).click()
  await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 2 页')
})

test('PDF bookmark command locking retains the Ant draft for a later native save and reopen', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  await workbench.getByRole('tab', { name: '视图', exact: true }).click()
  await workbench.getByRole('button', { name: '目录导航', exact: true }).click()
  const outline = workbench.getByRole('complementary', { name: 'PDF 目录' })
  await outline.getByRole('button', { name: '编辑书签', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '编辑书签', exact: true }), title = dialog.getByRole('textbox', { name: '书签标题', exact: true })
  await title.fill('Retained native bookmark')
  const before = await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    const lock = studio.acquireCommandLock(['pdf.command.edit-outline'], { id: 'outline-draft', message: '暂时锁定书签' }, { unitId: pdf.getId() })
    Object.assign(window, { releaseOutlineDraftLock: () => lock.dispose() })
    return pdf.getRevision()
  })
  await expect(dialog).toBeVisible(); await expect(title).toHaveValue('Retained native bookmark')
  await expect(title).toBeDisabled(); await expect(dialog.getByRole('button', { name: '应用书签设置', exact: true })).toBeDisabled()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(before)
  await page.evaluate(() => (window as Window & { releaseOutlineDraftLock: () => void }).releaseOutlineDraftLock())
  await expect(title).toBeEnabled(); await expect(title).toHaveValue('Retained native bookmark')
  await dialog.getByRole('button', { name: '应用书签设置', exact: true }).click()
  await expect(dialog).toBeHidden(); await expect(outline.getByText('Retained native bookmark', { exact: true })).toBeVisible()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(before + 1)
  await saveAndReopenPdf(page, viewport)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getOutline().some(entry => entry.title === 'Retained native bookmark'))).toBe(true)
})

test('PDF mobile page menu isolates a single-page action from selection and preserves zoom on navigation', async ({ page }) => {
  await page.goto('/')
  await evaluateWorkbench(page, ({ studio }) => {
    Object.defineProperty(studio, 'pdfMobilePagePanel', { configurable: true, value: true })
  })
  await page.locator('.file-picker-host input[type=file]').setInputFiles({ name: 'touch.pdf', mimeType: 'application/pdf', buffer: nativePdfFixture() })
  const root = page.locator('.pdf-workbench'), viewport = root.getByRole('region', { name: /^PDF 第/ })
  await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 2 页')
  await zoomPdf(page, root, '100%')
  await root.getByRole('button', { name: '页面导航', exact: true }).click()
  const rail = page.getByRole('complementary', { name: '页面缩略图' })
  const second = rail.getByRole('button', { name: '第 2 页', exact: true })
  await expect(rail.locator('[draggable="true"],.pdf-region-pan,.pdf-region-resize')).toHaveCount(0)
  await rail.getByRole('button', { name: '选择页面' }).click()
  await second.click()
  await expect(rail.getByRole('button', { name: '更多(2)' })).toBeEnabled()
  await expect(rail.getByRole('button', { name: '第 1 页', exact: true })).toHaveAttribute('aria-current', 'page')
  await rail.getByRole('button', { name: '第 1 页，更多' }).click()
  await page.getByRole('menuitem', { name: '向右旋转' }).click()
  await expect.poll(() => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPages().map(p => p.rotation))).toEqual([90, 0])
  await expect(page.getByRole('menuitem', { name: '向右旋转' })).toBeHidden()
  await rail.getByRole('button', { name: '更多(2)' }).click()
  await page.getByRole('menuitem', { name: '向左旋转' }).click()
  await expect.poll(() => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPages().map(p => p.rotation))).toEqual([0, 270])
  await rail.getByRole('button', { name: '完成' }).click()
  await second.click()
  await expect(rail).toHaveCount(0)
  await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 2 页')
  await expect(viewport.locator(activePaperSelector)).toHaveCSS('width', '400px')
})

test('PDF sidebar and organizer select the thumbnail transport while the viewport stays on the default Worker', async ({ page }) => {
  await page.goto('/')
  await evaluateWorkbench(page, ({ studio }) => {
    const makeWorker = studio.createAuxiliaryWorker.bind(studio)
    const log: string[] = []
    Object.assign(window, { pdfRasterRoutes: log })
    Object.defineProperty(studio, 'pdfThumbnailWorkerURL', { configurable: true, value: new URL('/test-thumbnail.js', location.href).href })
    studio.createAuxiliaryWorker = (request, unitId) => {
      if (typeof request !== 'string' && request.kind === 'pdfNative' && request.url.pathname === '/test-thumbnail.js') {
        log.push('thumbnail')
        return makeWorker('pdfNative', request.unitId)
      }
      if (request === 'pdfNative') log.push('native')
      return makeWorker(request, unitId)
    }
  })
  const routes = () => page.evaluate(() => (window as Window & { pdfRasterRoutes: string[] }).pdfRasterRoutes)
  await page.locator('.file-picker-host input[type=file]').setInputFiles({ name: 'routes.pdf', mimeType: 'application/pdf', buffer: nativePdfFixture() })
  const root = page.locator('.pdf-workbench')
  const side = root.getByRole('complementary', { name: '页面缩略图' })
  await expect(side.locator('.pdf-page-canvas').first()).toHaveAttribute('aria-busy', 'false')
  await expect(root.locator(activePaperSelector)).toHaveAttribute('aria-busy', 'false')
  await expect.poll(routes).toContain('thumbnail')
  const before = (await routes()).filter(route => route === 'native').length
  await evaluateWorkbench(page, async ({ officeAPI }) => { await officeAPI.getActivePdf()!.getPageByIndex(0)!.render({ dpi: 12 }) })
  const calls = await routes()
  expect(calls.filter(route => route === 'native').length).toBeGreaterThanOrEqual(before)
  expect(calls.at(-1)).toBe('native')
  await root.getByRole('button', { name: '组织页面', exact: true }).click()
  const organizer = page.getByRole('dialog', { name: '组织页面', exact: true })
  await expect(organizer.locator('.pdf-page-canvas').first()).toHaveAttribute('aria-busy', 'false')
  await expect.poll(async () => (await routes()).slice(calls.length)).toContain('thumbnail')
})

test('page organizer transfers the selection to print and extraction without changing the active page or revision', async ({ page }) => {
  await openSource(page, preciseDestinationFixture())
  const workbench = page.locator('.pdf-workbench')
  const read = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())
  const before = await read()
  for (const [action, title] of [['打印所选页', '打印 PDF'], ['提取所选页', '提取 PDF 页面']] as const) {
    await workbench.getByRole('button', { name: '组织页面', exact: true }).click()
    const organizer = page.getByRole('dialog', { name: '组织页面', exact: true })
    await organizer.getByRole('button', { name: '第 2 页', exact: true }).click({ modifiers: ['ControlOrMeta'] })
    await organizer.getByRole('button', { name: action, exact: true }).click()
    const output = page.getByRole('dialog', { name: title, exact: true })
    await expect(output.getByText('所选页面（2 页）', { exact: true })).toBeVisible()
    await output.getByRole('button', { name: /取\s*消/u }).click()
    await expect(output).toBeHidden()
    expect(await read()).toBe(before)
  }
})

test('PDF page organizer honors cancelled commands and locks before one-transaction batch edits', async ({ page }) => {
  await openSource(page, preciseDestinationFixture())
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  await workbench.getByRole('button', { name: '组织页面', exact: true }).click()
  const organizer = page.getByRole('dialog', { name: '组织页面', exact: true })
  await organizer.getByRole('button', { name: '第 2 页', exact: true }).click({ modifiers: ['ControlOrMeta'] })
  await expect(organizer.getByText('已选 2 页', { exact: true })).toBeVisible()
  const before = await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    const veto = studio.events.addEvent('BeforeCommandExecute', event => {
      if (['pdf.ui.rotate-left', 'pdf.ui.rotate-right', 'pdf.ui.remove', 'pdf.ui.move-later', 'pdf.ui.insert-after',
        'pdf.ui.page-numbers', 'pdf.ui.go-to-page', 'pdf.ui.close-page-organizer'].includes(event.id)) event.cancel = true
    })
    Object.assign(window, { releaseOrganizerVeto: () => veto.dispose() })
    return { revision: pdf.getRevision(), pages: pdf.getPages().map(page => ({ id: page.id, rotation: page.rotation })) }
  })
  for (const name of ['向左旋转所选页', '向右旋转所选页', '后移所选页', '删除所选页', '插入空白页', '所选页页码']) {
    await organizer.getByRole('button', { name, exact: true }).click()
    await expect(organizer).toBeVisible()
  }
  await organizer.getByRole('button', { name: '第 3 页', exact: true }).dblclick()
  await expect(organizer).toBeVisible()
  await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 3 页')
  await organizer.press('Escape')
  await expect(organizer).toBeVisible()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(before.revision)
  await page.evaluate(() => (window as Window & { releaseOrganizerVeto(): void }).releaseOrganizerVeto())
  await organizer.getByRole('button', { name: '第 1 页', exact: true }).click()
  await organizer.getByRole('button', { name: '第 2 页', exact: true }).click({ modifiers: ['ControlOrMeta'] })
  await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    const lock = studio.acquireCommandLock(['pdf.ui.rotate-right', 'pdf.ui.reorder-pages'],
      { id: 'organizer-lock', message: 'Locked organizer actions' }, { unitId: officeAPI.getActivePdf()!.getId() })
    Object.assign(window, { releaseOrganizerLock: () => lock.dispose() })
  })
  await expect(organizer.getByRole('button', { name: '向右旋转所选页', exact: true })).toBeDisabled()
  await expect(organizer.locator('li[draggable="true"]')).toHaveCount(0)
  await expect(evaluateWorkbench(page, ({ studio, officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return studio.executeCommandSync('pdf.ui.reorder-pages', { unitId: pdf.getId(), pageIds: pdf.getPages().map(page => page.id).reverse() })
  })).rejects.toThrow('Locked organizer actions')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(before.revision)
  await page.evaluate(() => (window as Window & { releaseOrganizerLock(): void }).releaseOrganizerLock())
  await organizer.getByRole('button', { name: '向右旋转所选页', exact: true }).click()
  await expect.poll(() => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPages().map(page => page.rotation))).toEqual([90, 90, 0])
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(before.revision + 1)
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.undo())
  await expect.poll(() => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPages().map(page => page.rotation))).toEqual([0, 0, 0])
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.redo())
  await organizer.getByRole('button', { name: '后移所选页', exact: true }).click()
  await expect.poll(() => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPages().map(page => page.id)))
    .toEqual([before.pages[2]!.id, before.pages[0]!.id, before.pages[1]!.id])
  await organizer.getByRole('button', { name: '所选页页码', exact: true }).click()
  await expect(organizer).toBeHidden()
  const numbers = page.getByRole('dialog', { name: /页码/ })
  await expect(numbers).toBeVisible()
  await numbers.getByRole('button', { name: /^取\s*消$/ }).click()
  await workbench.getByRole('button', { name: '组织页面', exact: true }).click()
  await organizer.getByRole('button', { name: '第 3 页', exact: true }).dblclick()
  await expect(organizer).toBeHidden()
  await expect(viewport).toHaveAccessibleName('PDF 第 3 页，共 3 页')
  await expect(viewport).toBeFocused()
  await saveAndReopenPdf(page, viewport)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPages().map(page => page.rotation))).toEqual([0, 90, 90])
})

test('PDF organizer numbers a single selected page and retains settings on native cancellation', async ({ page }) => {
  await openSource(page, preciseDestinationFixture())
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  await workbench.getByRole('button', { name: '组织页面', exact: true }).click()
  const organizer = page.getByRole('dialog', { name: '组织页面', exact: true })
  await organizer.getByRole('button', { name: '第 2 页', exact: true }).click()
  await organizer.getByRole('button', { name: '所选页页码', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: 'PDF 页码', exact: true })
  await expect(dialog.getByText('已选页面', { exact: true })).toBeVisible()
  await dialog.getByRole('spinbutton', { name: '起始页码', exact: true }).fill('7')
  const before = await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    const veto = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id === 'pdf.command.page-numbers') event.cancel = true
    })
    Object.assign(window, { releasePageNumbersVeto: () => veto.dispose() })
    return officeAPI.getActivePdf()!.getRevision()
  })
  await dialog.getByRole('button', { name: /^应\s*用$/ }).click()
  await expect(dialog).toBeVisible()
  await expect(dialog.getByRole('spinbutton', { name: '起始页码', exact: true })).toHaveValue('7')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(before)
  await page.evaluate(() => (window as Window & { releasePageNumbersVeto(): void }).releasePageNumbersVeto())
  await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    const lock = studio.acquireCommandLock(['pdf.command.page-numbers'], { id: 'page-number-lock', message: 'Locked page numbers' },
      { unitId: officeAPI.getActivePdf()!.getId() })
    Object.assign(window, { releasePageNumberLock: () => lock.dispose() })
  })
  await expect(dialog.getByRole('button', { name: /^应\s*用$/ })).toBeDisabled()
  await expect(dialog.getByRole('button', { name: /^取\s*消$/ })).toBeEnabled()
  await page.evaluate(() => (window as Window & { releasePageNumberLock(): void }).releasePageNumberLock())
  await dialog.getByRole('button', { name: /^应\s*用$/ }).click()
  await expect(dialog).toBeHidden()
  const numbers = () => evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return pdf.getPages().map(page => pdf.getContentObjects(page.id).filter(object => object.id.startsWith('office-page-number-')).map(object => object.text))
  })
  await expect.poll(numbers).toEqual([[], ['7'], []])
  await viewport.press('ControlOrMeta+z')
  await expect.poll(numbers).toEqual([[], [], []])
  await viewport.press('ControlOrMeta+y')
  await expect.poll(numbers).toEqual([[], ['7'], []])
  await saveAndReopenPdf(page, viewport)
  expect(await numbers()).toEqual([[], ['7'], []])
})

test('PDF precise navigation re-resolves its target after committing a live structured draft', async ({ page }) => {
  await openSource(page, preciseDestinationFixture())
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  const target = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, first = pdf.getPageByIndex(0)!
    const paragraph = first.insertParagraph({ left: 60, top: 100, width: 300, height: 100, text: 'Draft before navigation' })
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    return { id: paragraph.getId(), pageId: pdf.getPages()[1]!.id, revision: pdf.getRevision() }
  })
  const paper = viewport.locator(activePaperSelector)
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const box = (await paper.boundingBox())!
  await paper.dblclick({ position: { x: box.width * .25, y: box.height * .16 } })
  const input = paper.getByRole('textbox', { name: '编辑页内文字', exact: true })
  await expect(input).toBeFocused()
  await input.fill('Draft committed by navigation')
  await expect(paper.locator('[data-pdf-editing-object]')).toHaveAttribute('data-pdf-layout-current', 'true')
  for (const key of ['f', 'h', 'F3']) {
    expect(await input.evaluate((element, key) => element.dispatchEvent(new KeyboardEvent('keydown',
      { key, ctrlKey: key !== 'F3', bubbles: true, cancelable: true })), key)).toBe(true)
    await expect(input).toBeFocused()
  }
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(target.revision)
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }, target) => {
    const pdf = officeAPI.getActivePdf()!
    const moved = studio.executeCommandSync('pdf.ui.go-to-page', { unitId: pdf.getId(), pageId: target.pageId,
      destination: { kind: 'xyz', left: .25, top: .75, zoom: 2 } })
    return { moved, revision: pdf.getRevision(), text: pdf.getPageByIndex(0)!.getParagraphs().find(item => item.getId() === target.id)?.getBlocks()[0]?.text }
  }, target)).toEqual({ moved: true, revision: target.revision + 1, text: 'Draft committed by navigation' })
  await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 3 页')
  await expect(input).toBeHidden()
})

test('PDF named destinations preserve coordinates, command cancellation and native author edits', async ({ page }) => {
  await openSource(page, preciseDestinationFixture())
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  await workbench.getByRole('tab', { name: '视图', exact: true }).click()
  await workbench.getByRole('button', { name: '目录导航', exact: true }).click()
  const outline = workbench.getByRole('complementary', { name: 'PDF 目录' })
  const original = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, bookmark = pdf.getOutline()[0]!, link = pdf.getLinks(pdf.getPages()[0]!.id)[0]!
    const browser = window as Window & { cancelDestination?: { dispose(): void } }
    browser.cancelDestination = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id === 'pdf.ui.set-zoom') event.cancel = true
    })
    return { bookmark: bookmark.destination, link: link.target, revision: pdf.getRevision() }
  })
  expect(original.bookmark).toEqual({ kind: 'xyz', left: .25, top: .75, zoom: 2 })
  expect(original.link).toMatchObject({ kind: 'page', destination: original.bookmark })
  const before = await viewport.evaluate(element => ({ top: element.scrollTop, left: element.scrollLeft,
    width: element.querySelector('.pdf-page-canvas')!.getBoundingClientRect().width }))
  await outline.getByText('Precise target', { exact: true }).click()
  await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 3 页')
  expect(await viewport.evaluate(element => ({ top: element.scrollTop, left: element.scrollLeft,
    width: element.querySelector('.pdf-page-canvas')!.getBoundingClientRect().width }))).toEqual(before)
  await page.evaluate(() => { (window as Window & { cancelDestination?: { dispose(): void } }).cancelDestination?.dispose() })
  await outline.getByText('Precise target', { exact: true }).click()
  await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 3 页')
  await expect.poll(() => viewport.evaluate(element => {
    const paper = element.querySelector('[data-pdf-current-page="true"] .pdf-page-canvas')!.getBoundingClientRect()
    const viewport = element.getBoundingClientRect()
    return Math.abs(paper.left + paper.width * .25 - viewport.left - 24) < 2
      && Math.abs(paper.top + paper.height * .25 - viewport.top - 24) < 2 && Math.abs(paper.width - 1600) < 2
  })).toBe(true)
  await outline.getByRole('button', { name: '编辑书签', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '编辑书签', exact: true })
  await expect(dialog.getByRole('spinbutton', { name: '目标距顶部百分比', exact: true })).toHaveValue('25')
  await dialog.getByRole('spinbutton', { name: '目标距顶部百分比', exact: true }).fill('40')
  await dialog.getByRole('button', { name: '应用书签设置', exact: true }).click()
  await expect(dialog).toBeHidden()
  await expect.poll(() => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getOutline()[0]!.destination))
    .toEqual({ kind: 'xyz', left: .25, top: .6, zoom: 2 })
  await viewport.press('ControlOrMeta+z')
  await expect.poll(() => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getOutline()[0]!.destination)).toEqual(original.bookmark)
  await viewport.press('ControlOrMeta+y')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, first = pdf.getPages()[0]!, link = pdf.getLinks(first.id)[0]!
    if (link.target.kind !== 'page') throw new Error('Expected native page link')
    return pdf.updateLink(first.id, link.id, { ...link.target, destination: { kind: 'xyz', left: .3, top: .65, zoom: 1.5 } })
  })).toBe(true)
  await saveAndReopenPdf(page, viewport)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getOutline()[0]!.destination))
    .toEqual({ kind: 'xyz', left: .25, top: .6, zoom: 2 })
  expect(await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return pdf.getLinks(pdf.getPages()[0]!.id)[0]!.target
  })).toMatchObject({ kind: 'page', destination: { kind: 'xyz', left: .3, top: .65, zoom: 1.5 } })
})

interface PdfPrintCapture {
  title: string
  pages: Array<{ width: string; height: string; loaded: boolean; imageBox?: string[] }>
}

test('PDF outline navigation and editing preserve selection when UI commands are cancelled', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  await workbench.getByRole('tab', { name: '视图', exact: true }).click()
  await workbench.getByRole('button', { name: '目录导航', exact: true }).click()
  const outline = workbench.getByRole('complementary', { name: 'PDF 目录' })
  await evaluateWorkbench(page, ({ studio }) => {
    const veto = studio.events.addEvent('BeforeCommandExecute', event => {
      if (['pdf.ui.go-to-page', 'pdf.ui.add-bookmark', 'pdf.ui.add-child-bookmark', 'pdf.ui.edit-bookmark',
        'pdf.ui.move-bookmark', 'pdf.ui.remove-bookmark', 'pdf.ui.toggle-outline'].includes(event.id)) event.cancel = true
    })
    Object.assign(window, { releasePdfOutlineVeto: () => veto.dispose() })
  })
  await outline.getByText('Second chapter', { exact: true }).click()
  await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 2 页')
  await expect(outline.locator('.ant-tree-node-selected')).toHaveText('First chapter')
  const before = await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())
  for (const name of ['添加书签', '添加子书签', '编辑书签', '移动书签', '删除书签']) {
    await outline.getByRole('button', { name, exact: true }).click()
    await expect(page.getByRole('dialog')).toHaveCount(0)
  }
  await outline.getByRole('button', { name: '关闭目录', exact: true }).click()
  await expect(outline).toBeVisible()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(before)
  await page.evaluate(() => (window as Window & { releasePdfOutlineVeto?: () => void }).releasePdfOutlineVeto?.())
  await outline.getByRole('button', { name: '编辑书签', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '编辑书签', exact: true })
  await expect(dialog.getByRole('textbox', { name: '书签标题', exact: true })).toHaveValue('First chapter')
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
  await outline.getByText('Second chapter', { exact: true }).click()
  await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 2 页')
  await viewport.press('ControlOrMeta+Home')
  await expect(outline.locator('.ant-tree-node-selected')).toHaveText('First chapter')
})

for (const title of ['Chapters', 'First chapter']) test(`PDF selecting ${title} commits the active draft and refuses IME on the same page`, async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  const identity = await evaluateWorkbench(page, ({ officeAPI, studio }, title) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    const object = target.addContentObject({ kind: 'text', text: 'Before', bounds: [.2, .5, .8, .65] })!
    studio.executeCommandSync('pdf.ui.toggle-outline', { unitId: pdf.getId() })
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    return { object, bookmark: pdf.getOutline().find(entry => entry.title === title)!.id, revision: pdf.getRevision() }
  }, title)
  const paper = viewport.locator(activePaperSelector)
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const size = (await paper.boundingBox())!
  await paper.dblclick({ position: { x: size.width * .3, y: size.height * .56 } })
  const input = paper.getByRole('textbox', { name: '编辑页内文字' })
  await expect(input).toBeFocused()
  await input.fill('Accepted from bookmark selection')
  await input.dispatchEvent('compositionstart')
  const select = () => evaluateWorkbench(page, ({ officeAPI, studio }, id) => studio.executeCommandSync('pdf.ui.select-bookmark',
    { unitId: officeAPI.getActivePdf()!.getId(), value: id }), identity.bookmark)
  expect(await select()).toBe(false)
  await expect(input).toHaveValue('Accepted from bookmark selection')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(identity.revision)
  await input.dispatchEvent('compositionend', { data: 'Accepted from bookmark selection' })
  expect(await select()).toBe(true)
  await expect(workbench.getByRole('complementary', { name: 'PDF 目录' }).locator('.ant-tree-node-selected')).toHaveText(title)
  const state = () => evaluateWorkbench(page, ({ officeAPI }, id) => {
    const pdf = officeAPI.getActivePdf()!
    return { text: pdf.getPageByIndex(0)!.getContentObjects().find(item => item.id === id)?.text, revision: pdf.getRevision() }
  }, identity.object)
  expect(await state()).toEqual({ text: 'Accepted from bookmark selection', revision: identity.revision + 1 })
  await viewport.press('ControlOrMeta+z')
  expect((await state()).text).toBe('Before')
})

test('PDF find shortcuts require the bound modifiers and an enabled shortcut service', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  await workbench.locator('.pdf-viewport').press('ControlOrMeta+f')
  const find = workbench.getByRole('search', { name: 'PDF 查找' })
  const query = find.getByRole('textbox', { name: '在 PDF 中查找' })
  await find.getByRole('checkbox', { name: '区分大小写' }).check()
  await query.fill('Alpha')
  const first = find.getByText('1 / 2', { exact: true }), last = find.getByText('2 / 2', { exact: true })
  await expect(first).toBeVisible()
  await find.getByRole('button', { name: '查找和替换', exact: true }).click()
  await expect(query).toBeFocused()
  const replacement = find.getByRole('textbox', { name: '替换为' })
  await replacement.focus()
  for (const key of ['f', 'h']) {
    expect(await replacement.evaluate((element, key) => element.dispatchEvent(new KeyboardEvent('keydown',
      { key, ctrlKey: true, bubbles: true, cancelable: true })), key)).toBe(true)
    await expect(replacement).toBeFocused()
  }
  for (const key of ['Control+Enter', 'Alt+Enter', 'Meta+Enter', 'Shift+Escape']) {
    await query.press(key)
    await expect(first).toBeVisible()
  }
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const lease = officeAPI.getShortcut().disableShortcut()
    Object.assign(window, { releaseFindShortcuts: () => lease.dispose() })
  })
  await query.press('Enter')
  await query.press('Escape')
  await expect(first).toBeVisible()
  await find.getByRole('button', { name: '下一个结果', exact: true }).click()
  await expect(last).toBeVisible()
  await page.evaluate(() => (window as Window & { releaseFindShortcuts(): void }).releaseFindShortcuts())
  await query.press('Shift+Enter')
  await expect(first).toBeVisible()
  await query.press('Enter')
  await expect(last).toBeVisible()
  await query.press('Escape')
  await expect(find).toBeHidden()
})

test('PDF find keeps the accepted hit on cancelled navigation and shares locks, F3 and IME guards', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  await viewport.press('ControlOrMeta+f')
  const find = workbench.getByRole('search', { name: 'PDF 查找' })
  await find.getByRole('checkbox', { name: '区分大小写' }).check()
  const query = find.getByRole('textbox', { name: '在 PDF 中查找' })
  await query.fill('Alpha')
  await expect(find.getByText('1 / 2', { exact: true })).toBeVisible()
  await evaluateWorkbench(page, ({ studio }) => {
    const veto = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id === 'pdf.ui.go-to-page' || event.id === 'pdf.ui.close-find') event.cancel = true
    })
    Object.assign(window, { releasePdfFindVeto: () => veto.dispose() })
  })
  await find.getByRole('button', { name: '下一个结果', exact: true }).click()
  await expect(find.getByText('1 / 2', { exact: true })).toBeVisible()
  await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 2 页')
  await query.press('Escape')
  await expect(find).toBeVisible()
  await page.evaluate(() => (window as Window & { releasePdfFindVeto?: () => void }).releasePdfFindVeto?.())
  await query.press('F3')
  await expect(find.getByText('2 / 2', { exact: true })).toBeVisible()
  await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 2 页')
  await query.press('Shift+F3')
  await expect(find.getByText('1 / 2', { exact: true })).toBeVisible()
  await find.getByRole('button', { name: '查找和替换', exact: true }).click()
  const replacement = find.getByRole('textbox', { name: '替换为', exact: true })
  await replacement.dispatchEvent('compositionstart')
  await expect(find.getByRole('button', { name: '下一个结果', exact: true })).toBeDisabled()
  expect(await evaluateWorkbench(page, ({ studio, officeAPI }) => studio.executeCommandSync('pdf.ui.close-find',
    { unitId: officeAPI.getActivePdf()!.getId() }))).toBe(false)
  await expect(find).toBeVisible()
  await replacement.dispatchEvent('compositionend')
  await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    studio.acquireCommandLock(['pdf.ui.find-next', 'pdf.ui.find-previous', 'pdf.command.replace-text'],
      { id: 'pdf-find-test', message: '查找替换已锁定' }, { unitId: officeAPI.getActivePdf()!.getId() })
  })
  await expect(find.getByRole('button', { name: '下一个结果', exact: true })).toBeDisabled()
  await expect(find.getByRole('button', { name: '上一个结果', exact: true })).toBeDisabled()
  await expect(find.getByRole('button', { name: '替换全文档', exact: true })).toBeDisabled()
  await find.getByRole('button', { name: '关闭查找', exact: true }).click()
  await expect(find).toBeHidden()
  await expect(viewport).toBeFocused()
})

test('PDF outline and thumbnail controls display shared native and UI command locks', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  await workbench.getByRole('tab', { name: '视图', exact: true }).click()
  await workbench.getByRole('button', { name: '目录导航', exact: true }).click()
  const outline = workbench.getByRole('complementary', { name: 'PDF 目录' })
  await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    const lock = studio.acquireCommandLock(['pdf.command.edit-outline', 'pdf.ui.go-to-page', 'pdf.ui.toggle-outline', 'pdf.ui.toggle-thumbnails'],
      { id: 'pdf-navigation-test', message: '导航编辑已锁定' }, { unitId: officeAPI.getActivePdf()!.getId() })
    Object.assign(window, { releasePdfNavigationLock: () => lock.dispose() })
  })
  for (const name of ['添加书签', '添加子书签', '编辑书签', '移动书签', '删除书签', '关闭目录']) {
    await expect(outline.getByRole('button', { name, exact: true })).toBeDisabled()
  }
  await expect(workbench.getByRole('button', { name: '目录导航', exact: true })).toBeDisabled()
  await page.evaluate(() => (window as Window & { releasePdfNavigationLock?: () => void }).releasePdfNavigationLock?.())
  await expect(outline.getByRole('button', { name: '编辑书签', exact: true })).toBeEnabled()
  await outline.getByRole('button', { name: '关闭目录', exact: true }).click()
  await evaluateWorkbench(page, ({ studio, officeAPI }) => studio.executeCommandSync('pdf.ui.toggle-thumbnails', { unitId: officeAPI.getActivePdf()!.getId() }))
  const thumbnails = workbench.getByRole('complementary', { name: '页面缩略图' })
  await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    studio.acquireCommandLock(['pdf.ui.go-to-page', 'pdf.ui.toggle-thumbnails'],
      { id: 'pdf-thumbnails-test', message: '缩略图导航已锁定' }, { unitId: officeAPI.getActivePdf()!.getId() })
  })
  await expect(thumbnails.getByRole('button', { name: '第 2 页', exact: true })).toBeDisabled()
  await expect(thumbnails.getByRole('button', { name: '关闭缩略图', exact: true })).toBeDisabled()
})

test('PDF bookmark deletion commits the active text draft, refuses IME and keeps separate undo entries', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  const identity = await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    const object = target.addContentObject({ kind: 'text', text: 'Before', bounds: [.2, .5, .8, .65] })!
    studio.executeCommandSync('pdf.ui.toggle-outline', { unitId: pdf.getId() })
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    return { object, bookmark: pdf.getOutline().find(entry => entry.title === 'First chapter')!.id }
  })
  const paper = viewport.locator(activePaperSelector)
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const size = (await paper.boundingBox())!
  await paper.dblclick({ position: { x: size.width * .3, y: size.height * .56 } })
  const input = paper.getByRole('textbox', { name: '编辑页内文字' })
  await expect(input).toBeFocused()
  await input.fill('After')
  // Invalid explicit targets must not fall back to deleting the current bookmark.
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, before = pdf.getRevision()
    const result = ['edit', 'move', 'remove'].map(action => studio.executeCommandSync('pdf.ui.' + action + '-bookmark', { unitId: pdf.getId(), value: 0 }))
    return { result, commits: pdf.getRevision() - before }
  })).toEqual({ result: [false, false, false], commits: 0 })
  await expect(input).toHaveValue('After')
  await input.dispatchEvent('compositionstart')
  const remove = () => evaluateWorkbench(page, ({ studio, officeAPI }, id) => studio.executeCommandSync('pdf.ui.remove-bookmark',
    { unitId: officeAPI.getActivePdf()!.getId(), value: id }), identity.bookmark)
  expect(await remove()).toBe(false)
  await expect(input).toHaveValue('After')
  await input.dispatchEvent('compositionend', { data: 'After' })
  expect(await remove()).toBe(true)
  const snapshot = () => evaluateWorkbench(page, ({ officeAPI }, identity) => {
    const pdf = officeAPI.getActivePdf()!
    return { text: pdf.getPageByIndex(0)!.getContentObjects().find(item => item.id === identity.object)?.text,
      bookmark: pdf.getOutline().some(entry => entry.id === identity.bookmark) }
  }, identity)
  await expect.poll(snapshot).toEqual({ text: 'After', bookmark: false })
  await viewport.press('ControlOrMeta+z')
  await expect.poll(snapshot).toEqual({ text: 'After', bookmark: true })
  await viewport.press('ControlOrMeta+z')
  await expect.poll(snapshot).toEqual({ text: 'Before', bookmark: true })
})

async function interceptPrint(page: Page, inspectLayout = false, deferAfterPrint = false): Promise<void> {
  await page.evaluate(({ inspectLayout, deferAfterPrint }) => {
    const capture = window as Window & { pdfPrintCaptures?: PdfPrintCapture[] }
    capture.pdfPrintCaptures = []
    const observer = new MutationObserver(records => {
      for (const record of records) for (const node of record.addedNodes) {
        if (!(node instanceof HTMLIFrameElement) || node.title !== 'workbench.pdf') continue
        const host = node.contentWindow
        if (!host) continue
        host.print = () => {
          const sections = Array.from(node.contentDocument?.querySelectorAll('section') ?? [])
          const pages = sections.map(section => {
            const image = section.querySelector('img')
            return { width: section.style.width, height: section.style.height, loaded: (image?.naturalWidth ?? 0) > 0,
              ...(inspectLayout && image ? { imageBox: [image.style.left, image.style.top, image.style.width, image.style.height] } : {}) }
          })
          capture.pdfPrintCaptures?.push({ title: node.contentDocument?.title ?? '', pages })
          if (!deferAfterPrint) host.dispatchEvent(new Event('afterprint'))
        }
      }
    })
    observer.observe(document.body, { childList: true })
    window.addEventListener('pagehide', () => observer.disconnect(), { once: true })
  }, { inspectLayout, deferAfterPrint })
}

function printCaptures(page: Page): Promise<PdfPrintCapture[]> {
  return page.evaluate(() => (window as Window & { pdfPrintCaptures?: PdfPrintCapture[] }).pdfPrintCaptures ?? [])
}

test('PDF Start Print opens the system printer and keeps the job exclusive through afterprint', async ({ page }) => {
  await openSource(page)
  await interceptPrint(page, false, true)
  const workbench = page.locator('.pdf-workbench')
  await workbench.getByRole('tab', { name: '开始', exact: true }).click()
  const print = workbench.getByRole('button', { name: '打印', exact: true })
  await print.click()
  await expect.poll(async () => (await printCaptures(page)).length).toBe(1)
  await expect(page.getByRole('dialog', { name: '打印 PDF' })).toBeHidden()
  await expect(workbench.locator('.pdf-print-preparing')).toHaveCount(0)
  await expect(print).toBeDisabled()
  const frame = page.locator('iframe[title="workbench.pdf"]')
  await expect(frame).toHaveCount(1)
  expect(await evaluateWorkbench(page, async ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!
    const another = officeAPI.createPdf({ makeCurrent: false })
    try {
      return { busy: pdf.isPrinting(), duplicate: await another.print(),
        command: await studio.executeCommand('pdf.operation.print', { unitId: pdf.getId() }) }
    } finally { officeAPI.closePdf(another.getId()) }
  })).toEqual({ busy: true, duplicate: false, command: false })
  await frame.evaluate(element => (element as HTMLIFrameElement).contentWindow?.dispatchEvent(new Event('afterprint')))
  await expect(frame).toHaveCount(0)
  await expect(print).toBeEnabled()

  await print.click()
  await expect.poll(async () => (await printCaptures(page)).length).toBe(2)
  await frame.evaluate(element => (element as HTMLIFrameElement).contentWindow?.dispatchEvent(new Event('afterprint')))
  await expect(frame).toHaveCount(0)
})

test('PDF print rechecks cancellation after preparation and releases the frame and print slot', async ({ page }) => {
  await openSource(page)
  await interceptPrint(page)
  const cancelled = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, controller = new AbortController()
    try {
      await pdf.print({ signal: controller.signal, onPrepared: () => controller.abort() })
      return { name: '', busy: pdf.isPrinting() }
    } catch (error) { return { name: (error as Error).name, busy: pdf.isPrinting() } }
  })
  expect(cancelled).toEqual({ name: 'AbortError', busy: false })
  await expect(page.locator('iframe[title="workbench.pdf"]')).toHaveCount(0)
  expect(await printCaptures(page)).toEqual([])
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.print())).toBe(true)
  await expect.poll(async () => (await printCaptures(page)).length).toBe(1)
})

test('PDF exchange appends a File or URL to the requested unit through one reversible page change', async ({ page }) => {
  await openSource(page)
  const outcome = await evaluateWorkbench(page, async ({ officeAPI }, bytes) => {
    const pdf = officeAPI.getActivePdf()!
    const initial = pdf.getPages().map(item => item.id)
    const body = Uint8Array.from(bytes)
    const url = new URL('/pdf-exchange-append.pdf', location.href).href
    const fetch = globalThis.fetch
    let requests = 0
    globalThis.fetch = (input, init) => {
      if (String(input) !== url) return fetch(input, init)
      requests++
      return Promise.resolve(new Response(body, { headers: { 'Content-Type': 'application/pdf' } }))
    }
    try {
      const missing = await officeAPI.appendPdfAsync(url, 'missing-pdf')
      const added = await officeAPI.appendPdfAsync(url, pdf.getId(), { index: 1 })
      const afterUrl = pdf.getPages().map(item => item.id)
      const undone = pdf.undo(), afterUndo = pdf.getPages().map(item => item.id)
      const addedFile = await officeAPI.appendPdfAsync(new File([body], 'attachment.pdf', { type: 'application/pdf' }))
      return { missing, added, requests, retained: [afterUrl[0], afterUrl[3]], initial, afterUndo, undone, addedFile,
        afterFile: pdf.getPages().length }
    } finally { globalThis.fetch = fetch }
  }, [...nativePdfFixture()])
  expect(outcome).toMatchObject({ missing: false, added: true, requests: 1, undone: true, addedFile: true, afterFile: 4 })
  expect(outcome.retained).toEqual(outcome.initial)
  expect(outcome.afterUndo).toEqual(outcome.initial)
})

test('PDF URL append drops the fetched source if its target revision changes', async ({ page }) => {
  await openSource(page)
  const outcome = await evaluateWorkbench(page, async ({ officeAPI }, bytes) => {
    const pdf = officeAPI.getActivePdf()!, before = pdf.getRevision()
    const url = new URL('/pdf-exchange-late.pdf', location.href).href
    const fetch = globalThis.fetch
    let received!: () => void, complete!: (response: Response) => void
    const started = new Promise<void>(resolve => { received = resolve })
    globalThis.fetch = (input, init) => {
      if (String(input) !== url) return fetch(input, init)
      return new Promise<Response>(resolve => { complete = resolve; received() })
    }
    try {
      const append = officeAPI.appendPdfAsync(url)
      await Promise.race([started, append.then(() => { throw new Error('PDF fetch was not started') })])
      const rotated = pdf.getPageByIndex(0)!.rotate(90)
      complete(new Response(Uint8Array.from(bytes), { headers: { 'Content-Type': 'application/pdf' } }))
      return { rotated, appended: await append, pages: pdf.getPages().length, revision: pdf.getRevision() - before }
    } finally { globalThis.fetch = fetch }
  }, [...nativePdfFixture()])
  expect(outcome).toEqual({ rotated: true, appended: false, pages: 2, revision: 1 })
})

test('PDF print dialog validates open-ended ranges and prints the same planned page order and copies', async ({ page }) => {
  await openSource(page)
  await interceptPrint(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await viewport.press('ControlOrMeta+p')
  const dialog = page.getByRole('dialog', { name: '打印 PDF' })
  await expect(dialog.getByRole('region', { name: 'PDF 打印预览' }).locator('canvas')).toBeVisible()
  await dialog.getByRole('combobox', { name: '打印范围', exact: true }).click()
  await page.getByRole('option', { name: '自定义页码' }).click()
  const ranges = dialog.getByRole('textbox', { name: 'PDF 打印页码' })
  await ranges.fill('3-')
  await dialog.getByRole('button', { name: /^打\s*印$/ }).click()
  await expect(dialog.getByRole('alert')).toContainText('打印页码超出')
  expect(await printCaptures(page)).toEqual([])

  await ranges.fill('1-')
  await dialog.getByRole('spinbutton', { name: 'PDF 打印份数' }).fill('2')
  await dialog.getByRole('checkbox', { name: '从最后一页开始' }).check()
  await dialog.getByRole('checkbox', { name: '打印批注和标记' }).uncheck()
  await dialog.getByRole('combobox', { name: '颜色', exact: true }).click()
  await page.getByRole('option', { name: '灰度' }).click()
  await expect(dialog.locator('.pdf-print-paper.is-grayscale .pdf-page-canvas')).toHaveCSS('width', '242px')
  await dialog.getByRole('button', { name: /^打\s*印$/ }).click()
  const narrow = { width: '240pt', height: '320pt', loaded: true }
  const wide = { width: '360pt', height: '300pt', loaded: true }
  await expect.poll(() => printCaptures(page)).toEqual([{ title: 'workbench.pdf', pages: [wide, narrow, wide, narrow] }])
  await expect(dialog).toBeHidden()
  await expect(viewport).toBeFocused()
  await expect(page.locator('iframe[title="workbench.pdf"]')).toHaveCount(0)
})

test('PDF print preview and printer frame share the selected paper, orientation and margins', async ({ page }) => {
  await openSource(page)
  await interceptPrint(page, true)
  const viewport = page.locator('.pdf-workbench').getByRole('region', { name: /^PDF 第/ })
  await viewport.press('ControlOrMeta+p')
  const dialog = page.getByRole('dialog', { name: '打印 PDF' })
  await dialog.getByRole('combobox', { name: '打印范围', exact: true }).click()
  await page.getByRole('option', { name: '当前页面（第 1 页）', exact: true }).click()
  await dialog.getByRole('combobox', { name: '纸张大小', exact: true }).click()
  await page.getByRole('option', { name: 'Letter', exact: true }).click()
  await dialog.getByRole('combobox', { name: '纸张方向', exact: true }).click()
  await page.getByRole('option', { name: '横向', exact: true }).click()
  await dialog.getByRole('spinbutton', { name: '左边距', exact: true }).fill('24')
  await dialog.getByRole('spinbutton', { name: '上边距', exact: true }).fill('700')
  await dialog.getByRole('button', { name: /^打\s*印$/ }).click()
  await expect(dialog.getByRole('alert')).toContainText('页边距必须为内容保留空间')
  expect(await printCaptures(page)).toEqual([])
  await dialog.getByRole('spinbutton', { name: '上边距', exact: true }).fill('36')
  const sheet = dialog.locator('.pdf-print-preview-sheet')
  await expect(sheet.locator('canvas')).toBeVisible()
  const preview = await sheet.evaluate(element => {
    const paper = element.getBoundingClientRect(), image = element.querySelector('.pdf-page-canvas')!.getBoundingClientRect()
    return { aspect: paper.width / paper.height, left: (image.left - paper.left) / paper.width,
      top: (image.top - paper.top) / paper.height, width: image.width / paper.width, height: image.height / paper.height }
  })
  expect(preview.aspect).toBeCloseTo(792 / 612)
  expect(preview.left).toBeCloseTo(192 / 792)
  expect(preview.top).toBeCloseTo(36 / 612)
  expect(preview.width).toBeCloseTo(432 / 792)
  expect(preview.height).toBeCloseTo(576 / 612)
  await dialog.getByRole('button', { name: /^打\s*印$/ }).click()
  await expect.poll(() => printCaptures(page)).toEqual([{ title: 'workbench.pdf', pages: [
    { width: '792pt', height: '612pt', loaded: true, imageBox: ['192pt', '36pt', '432pt', '576pt'] },
  ] }])
  await expect(dialog).toBeHidden()
  await expect(viewport).toBeFocused()
})

test('late quick print completion leaves a newly focused control alone', async ({ page }) => {
  await openSource(page)
  const viewport = page.locator('.pdf-viewport')
  await openPdfToolTab(page.locator('.pdf-workbench'), '文件')
  await viewport.focus()
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, prototype = Object.getPrototypeOf(pdf) as typeof pdf, original = prototype.print
    prototype.print = () => new Promise<boolean>(resolve => {
      Object.assign(window, { releaseQuickPrint: () => { prototype.print = original; resolve(true) } })
    })
    if (!studio.executeCommandSync('pdf.ui.quick-print', { unitId: pdf.getId() })) throw new Error('Quick print not admitted')
  })
  await page.waitForFunction(() => 'releaseQuickPrint' in window)
  const pageNumber = page.getByRole('spinbutton', { name: '跳转页码' })
  await pageNumber.focus()
  await page.evaluate(() => (window as Window & { releaseQuickPrint(): void }).releaseQuickPrint())
  await expect(page.getByRole('button', { name: '快速打印', exact: true })).toBeEnabled()
  await expect(pageNumber).toBeFocused()
})

test('PDF print cancel restores focus and revoked permission closes the dialog before any printer frame', async ({ page }) => {
  await openSource(page)
  await interceptPrint(page)
  const workbench = page.locator('.pdf-workbench')
  await openPdfToolTab(workbench, '文件')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await viewport.press('ControlOrMeta+p')
  const dialog = page.getByRole('dialog', { name: '打印 PDF' })
  await expect(dialog).toBeVisible()
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(dialog).toBeHidden()
  await expect(viewport).toBeFocused()
  await viewport.press('ControlOrMeta+p')
  await expect(dialog).toBeVisible()
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()
    if (!pdf) throw new Error('Expected the active PDF')
    officeAPI.registerPdfPermissionProvider(pdf.getId(), ({ action }) => action !== 'print')
  })
  await expect(dialog).toBeHidden()
  await expect(workbench.getByRole('button', { name: '快速打印', exact: true })).toBeDisabled()
  expect(await printCaptures(page)).toEqual([])
})

test('PDF multiline link ignores the gap for pointer and context menu while retaining both active bands', async ({ page }) => {
  await openSource(page, nativePdfFixture(true))
  const viewport = page.locator('.pdf-workbench').getByRole('region', { name: /^PDF 第/ })
  const paper = viewport.locator(activePaperSelector)
  for (const line of [241, 221]) {
    await expect(paper).toHaveAttribute('aria-busy', 'false')
    const bounds = await paper.boundingBox()
    if (!bounds) throw new Error('Missing PDF canvas')
    const position = (userY: number) => ({ x: bounds.width * .32, y: bounds.height * (1 - userY / 320) })
    await paper.click({ position: position(230), button: 'right' })
    await expect(page.getByRole('menuitem', { name: '编辑链接' })).toBeHidden()
    await page.keyboard.press('Escape')
    await paper.click({ position: position(230) })
    await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 2 页')
    await paper.click({ position: position(line) })
    await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 2 页')
    await viewport.press('ControlOrMeta+Home')
  }
})

test('tagged PDF form Tab follows structure children without changing annotation paint order', async ({ page }) => {
  const widget = (name: string, y: number, flags = 0) =>
    `<< /Type /Annot /Subtype /Widget /P 3 0 R /FT /Tx /F 4 /Ff ${flags} /T (${name}) /V () /Rect [20 ${y} 160 ${y + 20}] >>`
  await openSource(page, encodedPdf([
    '<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [4 0 R 5 0 R 6 0 R] >> /StructTreeRoot 7 0 R /MarkInfo << /Marked true >> >>',
    '<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 240 320] /Resources << >> >>',
    '<< /Type /Page /Parent 2 0 R /Tabs /S /Annots [4 0 R 5 0 R 6 0 R] >>',
    widget('First', 220), widget('Second', 160), widget('Locked', 100, 1),
    '<< /Type /StructTreeRoot /K [8 0 R] >>',
    '<< /Type /StructElem /S /Form /P 7 0 R /Pg 3 0 R /K [<< /Type /OBJR /Obj 5 0 R >> << /Type /OBJR /Obj 6 0 R >> << /Type /OBJR /Obj 4 0 R >>] >>',
  ]))
  const result = await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, first = pdf.getPageByIndex(0)!
    return { paint: first.getFormFields().map(field => field.name), tab: first.getFormFieldsInTabOrder().map(field => field.name),
      started: studio.executeCommandSync('pdf.ui.fill-forms', { unitId: pdf.getId() }) }
  })
  expect(result).toEqual({ paint: ['First', 'Second', 'Locked'], tab: ['Second', 'Locked', 'First'], started: true })
  const second = page.locator('.pdf-viewport').getByRole('textbox', { name: 'Second' })
  await expect(second).toBeFocused()
  await second.fill('edited')
  await second.press('Tab')
  const first = page.locator('.pdf-viewport').getByRole('textbox', { name: 'First' })
  await expect(first).toBeFocused()
  await first.press('Shift+Tab')
  await expect(second).toBeFocused()
  expect(await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, reopened = await officeAPI.openPdf(await pdf.exportPdf(), { makeCurrent: false })
    try { return reopened.getFormFieldsInTabOrder().map(field => field.name) }
    finally { officeAPI.closePdf(reopened.getId()) }
  })).toEqual(result.tab)
})

test('PDF AcroForm Tab follows right-to-left columns and reflects a page rotation before and after export', async ({ page }) => {
  const widget = (name: string, bounds: string, flags = 0) =>
    `<< /Type /Annot /Subtype /Widget /P 3 0 R /FT /Tx /F 4 /Ff ${flags} /T (${name}) /V () /Rect [${bounds}] >>`
  await openSource(page, encodedPdf([
    '<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [4 0 R 5 0 R 6 0 R 7 0 R] >> /ViewerPreferences << /Direction /R2L >> >>',
    '<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 240 320] /Resources << >> >>',
    '<< /Type /Page /Parent 2 0 R /Tabs /C /Annots [4 0 R 5 0 R 6 0 R 7 0 R] >>',
    widget('Left bottom', '20 120 90 140'), widget('Right bottom', '140 120 215 140', 1),
    widget('Left top', '20 230 90 250'), widget('Right top', '140 230 215 250'),
  ]))
  const original = await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return { paint: pdf.getFormFields().map(field => field.name), tab: pdf.getFormFieldsInTabOrder().map(field => field.name),
      started: studio.executeCommandSync('pdf.ui.fill-forms', { unitId: pdf.getId() }) }
  })
  expect(original).toEqual({ paint: ['Left bottom', 'Right bottom', 'Left top', 'Right top'],
    tab: ['Right top', 'Right bottom', 'Left top', 'Left bottom'], started: true })
  const right = page.locator('.pdf-viewport').getByRole('textbox', { name: 'Right top' })
  await expect(right).toBeFocused()
  await right.fill('edited')
  await right.press('Tab')
  const left = page.locator('.pdf-viewport').getByRole('textbox', { name: 'Left top' })
  await expect(left).toBeFocused()
  await left.press('Shift+Tab')
  await expect(right).toBeFocused()

  await openPdfToolTab(page.locator('.pdf-workbench'), '表单')
  await page.locator('.pdf-workbench').getByRole('button', { name: '结束填写' }).click()
  await expect(right).toBeHidden()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.rotate(90))).toBe(true)
  await expect(page.locator(activePaperSelector)).toHaveAttribute('aria-busy', 'false')
  const rotation = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    const live = pdf.getFormFieldsInTabOrder().map(field => field.name)
    const reopened = await officeAPI.openPdf(await pdf.exportPdf(), { makeCurrent: false })
    try { return { live, reopened: reopened.getFormFieldsInTabOrder().map(field => field.name),
      paint: reopened.getFormFields().map(field => field.name), value: reopened.getFormFields().find(field => field.name === 'Right top')?.value } }
    finally { officeAPI.closePdf(reopened.getId()) }
  })
  const rotated = ['Left top', 'Right top', 'Left bottom', 'Right bottom']
  expect(rotation).toEqual({ live: rotated, reopened: rotated, paint: original.paint, value: { kind: 'text', text: 'edited' } })
})

test('native logical labels follow page identities through duplicate-label navigation, reorder and reopen', async ({ page }) => {
  await openSource(page, encodedPdf([
    '<< /Type /Catalog /Pages 2 0 R /PageLabels << /Nums [0 << /S /r /St 4 >> 1 << /P (Appendix) >>] >> >>',
    '<< /Type /Pages /Count 3 /Kids [3 0 R 4 0 R 5 0 R] /Resources << >> /MediaBox [0 0 240 320] >>',
    '<< /Type /Page /Parent 2 0 R >>', '<< /Type /Page /Parent 2 0 R >>', '<< /Type /Page /Parent 2 0 R >>',
  ]))
  const viewport = page.locator('.pdf-viewport'), choice = page.locator('[aria-label="按页面标签跳转"]').getByRole('combobox')
  await choice.click()
  await page.getByRole('option', { name: '第 3 页 · Appendix', exact: true }).click()
  await expect(viewport).toHaveAccessibleName('PDF 第 3 页，共 3 页')
  const labels = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, first = pdf.getPageByIndex(0)!
    const before = first.getLabel()
    first.move(2)
    const moved = pdf.getPages().map(page => pdf.getPageLabel(page.id))
    const reopened = await officeAPI.openPdf(await pdf.exportPdf())
    return { before, moved, reopened: reopened.getPages().map(page => reopened.getPageLabel(page.id)) }
  })
  expect(labels).toEqual({ before: 'iv', moved: ['Appendix', 'Appendix', 'iv'], reopened: ['Appendix', 'Appendix', 'iv'] })
})

test('an open page link context menu is retired when its canvas becomes a background page', async ({ page }) => {
  await openSource(page)
  const viewport = page.locator('.pdf-viewport')
  const paper = viewport.locator(activePaperSelector)
  const bounds = (await paper.boundingBox())!
  await paper.click({ button: 'right', position: { x: bounds.width * .32, y: bounds.height * .27 } })
  const edit = page.getByRole('menuitem', { name: '编辑链接' })
  await expect(edit).toBeVisible()
  await evaluateWorkbench(page, ({ officeAPI, studio }) => studio.executeCommandSync('pdf.ui.go-to-page', { unitId: officeAPI.getActivePdf()!.getId(), index: 1 }))
  await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 2 页')
  await expect(edit).toBeHidden()
  await expect(page.getByRole('dialog', { name: '编辑链接' })).toBeHidden()
})

test('move-only PDF links keep native multiline geometry through undo, rotation and export', async ({ page }) => {
  await openSource(page, nativePdfFixture(true))
  const paper = page.locator(activePaperSelector)
  const original = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    return pdf.getPageByIndex(0)!.getLinks()
  })
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const box = (await paper.boundingBox())!
  const move = (x: number, y: number) => page.mouse.move(box.x + box.width * x, box.y + box.height * y)
  // The first quad overlaps the editable "Alpha alpha" text. Use the second
  // quad (PDF y = 218..224 on a 320 pt page) to hit the link itself.
  const dragLink = async () => {
    await move(.26, .31); await page.mouse.down(); await move(.36, .51)
  }
  await dragLink()
  await expect(paper).toHaveAttribute('data-pdf-selected-link', original[0]!.id)
  await expect(paper).toHaveAttribute('data-pdf-link-frame', /^\[/)
  await expect(paper).toHaveAttribute('data-pdf-link-preview', /"linkId"/)
  await page.keyboard.press('Escape')
  await page.mouse.up()
  await expect(paper).not.toHaveAttribute('data-pdf-link-preview', /./)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getLinks())).toEqual(original)
  // Escape also exits object selection mode.
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) =>
    studio.executeCommandSync('pdf.ui.select-object', { unitId: officeAPI.getActivePdf()!.getId() }))).toBe(true)
  await dragLink()
  await expect(paper).toHaveAttribute('data-pdf-link-preview', /"linkId"/)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getLinks())).toEqual(original)
  await page.mouse.up()
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, first = pdf.getPageByIndex(0)!, moved = first.getLinks()
    pdf.undo()
    const undone = first.getLinks()
    pdf.redo()
    const redone = first.getLinks()
    first.rotate(90)
    const rotated = first.getLinks(), reopened = await officeAPI.openPdf(await pdf.exportPdf(), { makeCurrent: false })
    return { moved, undone, redone, rotated, saved: reopened.getPageByIndex(0)!.getLinks() }
  })
  expect(result.undone).toEqual(original)
  expect(result.redone).toEqual(result.moved)
  expect(result.moved[1]).toEqual(original[1])
  expect(result.moved[0]!.target).toEqual(original[0]!.target)
  expect(result.moved[0]!.rectangle.x).toBeCloseTo(original[0]!.rectangle.x + .1, 2)
  expect(result.moved[0]!.rectangle.y).toBeCloseTo(original[0]!.rectangle.y + .2, 2)
  expect(result.saved[0]!.quads).toHaveLength(2)
  result.rotated[0]!.quads!.flat().forEach((v, i) => expect(result.saved[0]!.quads!.flat()[i]).toBeCloseTo(v, 5))
})

test('target-only PDF link edits retain native layer order and activation geometry before and after export', async ({ page }) => {
  await openSource(page, nativePdfFixture(true))
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, page = pdf.getPageByIndex(0)!
    const original = page.getLinks(), id = original[0]!.id
    const changed = page.updateLink(id, { kind: 'uri', url: 'https://office.test/new' })
    const edited = page.getLinks()
    pdf.undo()
    const undone = page.getLinks()
    pdf.redo()
    page.rotate(90)
    const rotated = page.getLinks()
    const reopened = (await officeAPI.openPdf(await pdf.exportPdf())).getPageByIndex(0)!.getLinks()
    return { original, changed, edited, undone, rotated, reopened }
  })
  expect(result.original[0]!.quads).toHaveLength(2)
  expect(result.changed).toBe(true)
  expect(result.edited).toEqual([{ ...result.original[0], target: { kind: 'uri', url: 'https://office.test/new' } }, result.original[1]])
  expect(result.undone).toEqual(result.original)
  expect(result.rotated[0]!.quads).not.toEqual(result.original[0]!.quads)
  expect(result.reopened).toEqual(result.rotated)
})

test('native PDF link hit-testing and keyboard activation respect the cancellable link command', async ({ page }) => {
  await openSource(page)
  await selectPageText(page)
  const viewport = page.locator('.pdf-workbench').getByRole('region', { name: /^PDF 第/ })
  const paper = viewport.locator(activePaperSelector)
  const bounds = await paper.boundingBox()
  if (!bounds) throw new Error('Expected the main page canvas')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const observer = officeAPI.addEvent(officeAPI.Event.BeforeCommandExecute, event => {
      if (event.id === 'pdf.operation.follow-link') event.cancel = true
    })
    const host = window as Window & { releasePdfLinkVeto?: () => void }
    host.releasePdfLinkVeto = () => observer.dispose()
  })
  await paper.click({ position: { x: bounds.width * .32, y: bounds.height * .27 } })
  await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 2 页')
  await page.evaluate(() => (window as Window & { releasePdfLinkVeto?: () => void }).releasePdfLinkVeto?.())
  await paper.click({ position: { x: bounds.width * .32, y: bounds.height * .27 } })
  await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 2 页')
  await viewport.press('ControlOrMeta+Home')
  await expect(paper).toHaveAttribute('aria-busy', 'false')

  await page.evaluate(() => {
    const host = window as Window & { openedPdfLinks?: string[] }
    host.openedPdfLinks = []
    window.open = url => { host.openedPdfLinks?.push(String(url)); return null }
  })
  const firstLink = paper.getByRole('link', { name: '跳转到第 2 页' })
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const lock = studio.acquireCommandLock(['pdf.ui.go-to-page'], { id: 'link-target-lock', message: 'Locked' }, { unitId: officeAPI.getActivePdf()!.getId() })
    Object.assign(window, { unlockLinkTarget: () => lock.dispose() })
  })
  await expect(firstLink).toHaveAttribute('aria-disabled', 'true')
  await firstLink.press('ArrowRight')
  const external = paper.getByRole('link', { name: 'https://office.test/' })
  await expect(external).toHaveAttribute('aria-disabled', 'false')
  await page.evaluate(() => (window as Window & { unlockLinkTarget: () => void }).unlockLinkTarget())
  await expect(external).toBeFocused()
  await external.press('Home')
  await expect(firstLink).toBeFocused()
  await firstLink.press('End')
  await expect(external).toBeFocused()
  await external.press('Enter')
  await expect.poll(() => page.evaluate(() => (window as Window & { openedPdfLinks?: string[] }).openedPdfLinks)).toEqual(['https://office.test/'])
  // Command observers may switch pages without editing the source PDF. A trusted
  // keyboard click from the previous page must not open its URL afterwards.
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!
    const listener = studio.events.addEvent('CommandExecuted', event => {
      if (event.id === 'pdf.operation.follow-link') studio.executeCommandSync('pdf.ui.go-to-page', { unitId: pdf.getId(), index: 1 })
    })
    Object.assign(window, { releaseFollowObserver: () => listener.dispose() })
  })
  await external.press('Enter')
  await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 2 页')
  expect(await page.evaluate(() => (window as Window & { openedPdfLinks?: string[] }).openedPdfLinks)).toEqual(['https://office.test/'])
  await page.evaluate(() => (window as Window & { releaseFollowObserver: () => void }).releaseFollowObserver())
})

test('a zoom observer navigating elsewhere supersedes the pending precise PDF destination', async ({ page }) => {
  await openSource(page, preciseDestinationFixture())
  const viewport = page.locator('.pdf-viewport')
  const accepted = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, unitId = pdf.getId(), pages = pdf.getPages()
    const listener = studio.events.addEvent('CommandExecuted', event => {
      if (event.id === 'pdf.ui.set-zoom') studio.executeCommandSync('pdf.ui.go-to-page', { unitId, pageId: pages[2]!.id })
    })
    try {
      return studio.executeCommandSync('pdf.ui.go-to-page', { unitId, pageId: pages[1]!.id,
        destination: { kind: 'xyz', left: .25, top: .75, zoom: 2 } })
    } finally { listener.dispose() }
  })
  expect(accepted).toBe(false)
  await expect(viewport).toHaveAccessibleName('PDF 第 3 页，共 3 页')
})

function firstPagePdfLinks(page: Page) {
  return evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()
    if (!pdf) throw new Error('Expected the active PDF')
    const pages = pdf.getPages()
    return { destination: pages[1]!.id, links: pdf.getLinks(pages[0]!.id) }
  })
}

test('PDF link drawing on a rotated page, target editing and deletion share the native history and export', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  const paper = viewport.locator(activePaperSelector)
  await workbench.getByRole('button', { name: '向右旋转', exact: true }).click()
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '插入链接', exact: true }).click()
  await expect(paper).toHaveClass(/is-drawing-link/)
  const bounds = await paper.boundingBox()
  if (!bounds) throw new Error('Expected the rotated page canvas')
  await page.mouse.move(bounds.x + bounds.width * .18, bounds.y + bounds.height * .58)
  await page.mouse.down()
  await page.mouse.move(bounds.x + bounds.width * .42, bounds.y + bounds.height * .76, { steps: 6 })
  await page.mouse.up()
  const insert = page.getByRole('dialog', { name: '插入链接' })
  await expect(insert).toBeVisible()
  await insert.getByRole('combobox', { name: '链接类型' }).click()
  await page.getByRole('option', { name: '本文档中的页面' }).click()
  await insert.getByRole('combobox', { name: '目标页面' }).click()
  await page.getByRole('option', { name: '第 2 页', exact: true }).click()
  await insert.getByRole('button', { name: /^应\s*用$/ }).click()
  await expect(insert).toBeHidden()
  await expect(viewport).toBeFocused()
  const afterCreate = await firstPagePdfLinks(page)
  expect(afterCreate.links).toHaveLength(3)
  const created = afterCreate.links.find(link => link.rectangle.y > .57 && link.rectangle.x < .20)
  expect(created?.target).toEqual({ kind: 'page', pageId: afterCreate.destination })
  expect(created!.rectangle.width).toBeCloseTo(.24, 2)
  expect(created!.rectangle.height).toBeCloseTo(.18, 2)
  const clickLink = async (button: 'left' | 'right') => {
    await expect(paper).toHaveAttribute('aria-busy', 'false')
    const rectangle = await paper.boundingBox()
    if (!rectangle) throw new Error('Expected the rotated page canvas')
    await paper.click({ button, position: { x: rectangle.width * .3, y: rectangle.height * .65 } })
  }
  await clickLink('left')
  await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 2 页')
  await viewport.press('ControlOrMeta+Home')

  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const unitId = officeAPI.getActivePdf()!.getId()
    const lock = studio.acquireCommandLock(['pdf.command.update-link', 'pdf.command.remove-link'],
      { id: 'pdf-link-context-test', message: '链接修改已锁定' }, { unitId })
    Object.assign(window, { releasePdfLinkContextLock: () => lock.dispose() })
  })
  await clickLink('right')
  await expect(page.getByRole('menuitem', { name: '编辑链接' })).toHaveAttribute('aria-disabled', 'true')
  await expect(page.getByRole('menuitem', { name: '删除链接' })).toHaveAttribute('aria-disabled', 'true')
  await page.keyboard.press('Escape')
  await page.evaluate(() => (window as Window & { releasePdfLinkContextLock: () => void }).releasePdfLinkContextLock())
  await evaluateWorkbench(page, ({ studio }) => {
    const cancel = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id === 'pdf.ui.edit-link') event.cancel = true
    })
    Object.assign(window, { releasePdfLinkContextEvent: () => cancel.dispose() })
  })
  await clickLink('right')
  await page.getByRole('menuitem', { name: '编辑链接' }).click()
  await expect(page.getByRole('dialog', { name: '编辑链接' })).toBeHidden()
  expect((await firstPagePdfLinks(page)).links).toEqual(afterCreate.links)
  await page.evaluate(() => (window as Window & { releasePdfLinkContextEvent: () => void }).releasePdfLinkContextEvent())
  await clickLink('right')
  await page.getByRole('menuitem', { name: '编辑链接' }).click()
  const edit = page.getByRole('dialog', { name: '编辑链接' })
  await edit.getByRole('combobox', { name: '链接类型' }).click()
  await page.getByRole('option', { name: '网页链接' }).click()
  await edit.getByRole('textbox', { name: '链接地址' }).fill('https://office.test/updated')
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const lock = studio.acquireCommandLock(['pdf.command.update-link'], { id: 'link-draft-lock', message: 'locked' },
      { unitId: officeAPI.getActivePdf()!.getId() })
    Object.assign(window, { releaseLinkDraft: () => lock.dispose() })
  })
  await expect(edit.getByRole('button', { name: /^应\s*用$/ })).toBeDisabled()
  await expect(edit.getByRole('textbox', { name: '链接地址' })).toHaveValue('https://office.test/updated')
  await page.evaluate(() => (window as Window & { releaseLinkDraft: () => void }).releaseLinkDraft())
  await edit.getByRole('button', { name: /^应\s*用$/ }).click()
  await expect(edit).toBeHidden()
  const updated = { ...created, target: { kind: 'uri', url: 'https://office.test/updated' } }
  expect((await firstPagePdfLinks(page)).links.find(link => link.id === created!.id)).toEqual(updated)
  await clickLink('right')
  await page.getByRole('menuitem', { name: '编辑链接' }).click()
  await edit.getByRole('button', { name: /^应\s*用$/ }).click()
  await expect(edit).toBeHidden()
  await expect(viewport).toBeFocused()
  await viewport.press('ControlOrMeta+z')
  expect((await firstPagePdfLinks(page)).links.find(link => link.id === created!.id)).toEqual(created)
  await viewport.press('ControlOrMeta+y')
  expect((await firstPagePdfLinks(page)).links.find(link => link.id === created!.id)).toEqual(updated)

  await clickLink('right')
  await page.getByRole('menuitem', { name: '删除链接' }).click()
  expect((await firstPagePdfLinks(page)).links).toHaveLength(2)
  await viewport.press('ControlOrMeta+z')
  expect((await firstPagePdfLinks(page)).links.find(link => link.id === created!.id)).toEqual(updated)
  await saveAndReopenPdf(page, viewport)
  await expect.poll(async () => (await firstPagePdfLinks(page)).links.find(link => link.target.kind === 'uri'
    && link.target.url === 'https://office.test/updated')?.rectangle.y).toBeCloseTo(.58, 2)
  await clickLink('right')
  await page.getByRole('menuitem', { name: '删除链接' }).click()
  await saveAndReopenPdf(page, viewport)
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  expect((await firstPagePdfLinks(page)).links.map(link => link.target.kind)).toEqual(['page', 'uri'])
})

test('PDF link keyboard rectangle rejects invalid geometry and discards a draft after edit permission is revoked', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  const insertLink = workbench.getByRole('button', { name: '插入链接', exact: true })
  await insertLink.click()
  await viewport.press('Escape')
  await expect(viewport.locator(activePaperSelector)).not.toHaveClass(/is-drawing-link/)
  await insertLink.click()
  await viewport.press('Enter')
  const dialog = page.getByRole('dialog', { name: '插入链接' })
  await dialog.getByRole('textbox', { name: '链接地址' }).fill('https://office.test/new')
  await dialog.getByRole('spinbutton', { name: '宽度百分比' }).fill('100')
  await dialog.getByRole('button', { name: /^应\s*用$/ }).click()
  await expect(dialog.getByRole('alert')).toContainText('页面内的有效区域')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()
    if (!pdf) throw new Error('Expected the active PDF')
    officeAPI.registerPdfPermissionProvider(pdf.getId(), ({ action }) => action !== 'edit')
  })
  await expect(dialog).toBeHidden()
  await expect(insertLink).toBeDisabled()
  expect((await firstPagePdfLinks(page)).links).toHaveLength(2)
})

test('PDF native glyph drag and clipboard respect selection, rotation and copy permission', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  const paper = viewport.locator(activePaperSelector)
  await selectPageText(page)
  const selectAll = workbench.getByRole('button', { name: '选择本页文字' })
  const copy = workbench.getByRole('button', { name: '复制', exact: true })
  await expect(selectAll).toBeEnabled()
  const selectAlpha = async () => {
    const glyphs = await evaluateWorkbench(page, ({ officeAPI }) => {
      const pdf = officeAPI.getActivePdf()!
      return pdf.getPageText(pdf.getPages()[0]!.id).then(spans => spans[0]!.glyphs.slice(0, 5))
    })
    const bounds = await paper.boundingBox()
    if (!bounds) throw new Error('Expected the page canvas')
    const first = glyphs[0]!.rectangle, last = glyphs[4]!.rectangle
    const sideways = Math.abs(last.y - first.y) > Math.abs(last.x - first.x)
    const start = { x: first.x + first.width * (sideways ? .5 : .1), y: first.y + first.height * (sideways ? .1 : .5) }
    const end = { x: last.x + last.width * (sideways ? .5 : .9), y: last.y + last.height * (sideways ? .9 : .5) }
    await page.mouse.move(bounds.x + bounds.width * start.x, bounds.y + bounds.height * start.y)
    await page.mouse.down()
    await page.mouse.move(bounds.x + bounds.width * end.x, bounds.y + bounds.height * end.y, { steps: 6 })
    await page.mouse.up()
    await expect(paper).toHaveAttribute('data-pdf-text-selection', /[1-9]/)
    await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 2 页')
  }
  await selectAlpha()
  await viewport.press('ControlOrMeta+c')
  await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toBe('Alpha')
  await workbench.getByRole('button', { name: '向右旋转', exact: true }).click()
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  await expect(selectAll).toBeEnabled()
  await selectAlpha()
  await copy.click()
  await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toBe('Alpha')
  await selectAll.click()
  await viewport.press('ControlOrMeta+c')
  await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toBe('Alpha alpha')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    officeAPI.registerPdfPermissionProvider(pdf.getId(), ({ action }) => action !== 'copy')
  })
  await expect(copy).toBeDisabled()
  await expect(paper).not.toHaveAttribute('data-pdf-text-selection', /.+/)
})

test('PDF Hand tool pans the current page and leaves native text selection to Select mode', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  const paper = viewport.locator(activePaperSelector)
  await zoomPdf(page, workbench, '250%')
  await expect.poll(async () => Math.abs((await paper.boundingBox())!.height - 320 * 4 / 3 * 2.5)).toBeLessThan(1)
  await workbench.getByRole('combobox', { name: '选择模式' }).click()
  await page.getByRole('option', { name: '手形工具', exact: true }).click()
  const bounds = await viewport.boundingBox()
  if (!bounds) throw new Error('Expected a scrollable PDF viewport')
  await page.mouse.move(bounds.x + bounds.width / 2, bounds.y + bounds.height / 2)
  await page.mouse.down()
  await page.mouse.move(bounds.x + bounds.width / 2, bounds.y + bounds.height / 2 - 180, { steps: 4 })
  await page.mouse.up()
  await expect.poll(() => viewport.evaluate(element => element.scrollTop)).toBeGreaterThan(100)
  await page.mouse.move(bounds.x + bounds.width / 2, bounds.y + bounds.height / 2)
  await page.mouse.down()
  await page.mouse.move(bounds.x + bounds.width / 2, bounds.y + bounds.height / 2 - 30, { steps: 2 })
  await expect(viewport).toHaveClass(/is-grabbing/)
  await page.evaluate(() => window.dispatchEvent(new Event('blur')))
  await expect(viewport).not.toHaveClass(/is-grabbing/)
  const cancelledScroll = await viewport.evaluate(element => element.scrollTop)
  await page.mouse.move(bounds.x + bounds.width / 2, bounds.y + bounds.height / 2 - 100, { steps: 2 })
  await page.mouse.up()
  expect(await viewport.evaluate(element => element.scrollTop)).toBe(cancelledScroll)
  await expect(workbench.getByRole('button', { name: '选择本页文字' })).toBeDisabled()
  await workbench.getByRole('combobox', { name: '选择模式' }).click()
  await page.getByRole('option', { name: '选择文字', exact: true }).click()
  await expect(workbench.getByRole('button', { name: '选择本页文字' })).toBeEnabled()
  await viewport.press('ControlOrMeta+a')
  await expect(paper).toHaveAttribute('data-pdf-text-selection', /[1-9]/)
  await viewport.press('Escape')
  await expect(paper).not.toHaveAttribute('data-pdf-text-selection', /.+/)
})

function pageAnnotations(page: Page) {
  return evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return pdf.getAnnotations(pdf.getPages()[0]!.id)
  })
}

test('PDF ink abandons a blurred pointer, then commits one fresh stroke through history and native reopen', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  const paper = viewport.locator(activePaperSelector)
  await workbench.getByRole('tab', { name: '批注', exact: true }).click()
  await workbench.getByRole('button', { name: '自由画笔', exact: true }).click()
  await expect(paper).toHaveAttribute('data-pdf-annotation-tool', 'ink')
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const bounds = (await paper.boundingBox())!
  const before = await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())
  await page.mouse.move(bounds.x + bounds.width * .2, bounds.y + bounds.height * .6)
  await page.mouse.down()
  await page.mouse.move(bounds.x + bounds.width * .4, bounds.y + bounds.height * .7, { steps: 4 })
  await page.evaluate(() => window.dispatchEvent(new Event('blur')))
  await page.mouse.move(bounds.x + bounds.width * .6, bounds.y + bounds.height * .6, { steps: 4 })
  await page.mouse.up()
  expect(await pageAnnotations(page)).toHaveLength(0)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(before)
  await page.mouse.move(bounds.x + bounds.width * .2, bounds.y + bounds.height * .4)
  await page.mouse.down()
  await page.mouse.move(bounds.x + bounds.width * .6, bounds.y + bounds.height * .5, { steps: 6 })
  await page.mouse.up()
  await expect.poll(async () => (await pageAnnotations(page)).length).toBe(1)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(before + 1)
  const stroke = (await pageAnnotations(page))[0]!
  await viewport.press('ControlOrMeta+z')
  await expect.poll(async () => (await pageAnnotations(page)).length).toBe(0)
  await viewport.press('ControlOrMeta+y')
  await expect.poll(async () => (await pageAnnotations(page))[0]!.id).toBe(stroke.id)
  await saveAndReopenPdf(page, viewport)
  await expect.poll(async () => (await pageAnnotations(page))[0]?.kind).toBe('ink')
  const reopened = (await pageAnnotations(page))[0]!
  expect(reopened.strokes[0]!.length).toBe(stroke.strokes[0]!.length)
  reopened.strokes[0]!.forEach((point, index) => point.forEach((value, axis) => expect(value).toBeCloseTo(stroke.strokes[0]![index]![axis]!, 5)))
})

test('PDF comment tools create rotated text markup and native ink using persistent appearance and history', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  const paper = viewport.locator(activePaperSelector)
  await workbench.getByRole('button', { name: '向右旋转', exact: true }).click()
  await selectPageText(page)
  const selectAll = workbench.getByRole('button', { name: '选择本页文字' })
  await expect(selectAll).toBeEnabled()
  await selectAll.click()
  await workbench.getByRole('tab', { name: '批注', exact: true }).click()
  await workbench.getByRole('button', { name: '下划线', exact: true }).click()
  await expect.poll(async () => (await pageAnnotations(page)).map(annotation => annotation.kind)).toEqual(['underline'])
  const underline = (await pageAnnotations(page))[0]!
  const [tl, tr, bl] = underline.quads[0]!
  expect(tl[0]).toBeCloseTo(tr[0])
  expect(tr[1]).toBeGreaterThan(tl[1])
  expect(tl[0]).toBeGreaterThan(bl[0])
  await viewport.press('ControlOrMeta+z')
  expect(await pageAnnotations(page)).toHaveLength(0)
  await viewport.press('ControlOrMeta+y')
  expect((await pageAnnotations(page))[0]!.id).toBe(underline.id)

  await workbench.getByRole('button', { name: '自由画笔' }).click()
  await workbench.getByRole('button', { name: '批注样式' }).click()
  const style = page.getByRole('dialog', { name: '自由绘图样式' })
  await style.getByRole('spinbutton', { name: '批注不透明度' }).fill('58')
  await style.getByRole('spinbutton', { name: '批注线宽' }).fill('3.5')
  await style.getByRole('button', { name: /^应\s*用$/ }).click()
  await expect(style).toBeHidden()
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const bounds = await paper.boundingBox()
  if (!bounds) throw new Error('Expected the PDF page canvas')
  await page.mouse.move(bounds.x + bounds.width * .2, bounds.y + bounds.height * .6)
  await page.mouse.down()
  await page.mouse.move(bounds.x + bounds.width * .4, bounds.y + bounds.height * .73, { steps: 4 })
  await page.mouse.move(bounds.x + bounds.width * .56, bounds.y + bounds.height * .6, { steps: 4 })
  await page.mouse.up()
  await expect.poll(async () => (await pageAnnotations(page)).length).toBe(2)
  const ink = (await pageAnnotations(page)).find(annotation => annotation.kind === 'ink')!
  expect(ink.strokes[0]!.length).toBeGreaterThan(2)
  expect(ink.lineWidth).toBeCloseTo(3.5)
  expect(ink.opacity).toBeCloseTo(.58)
  await viewport.press('Escape')
  await expect(paper).not.toHaveAttribute('data-pdf-annotation-tool', /.+/)

  await saveAndReopenPdf(page, viewport)
  await expect.poll(async () => (await pageAnnotations(page)).map(annotation => annotation.kind).sort()).toEqual(['ink', 'underline'])
  const reopenedInk = (await pageAnnotations(page)).find(annotation => annotation.kind === 'ink')!
  expect(reopenedInk.lineWidth).toBeCloseTo(3.5)
  expect(reopenedInk.opacity).toBeCloseTo(.58)
  expect(reopenedInk.strokes[0]!.length).toBeGreaterThan(2)
})

test('PDF note list edits and replies, deletes the annotation thread, and restores that thread with undo', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await workbench.getByRole('tab', { name: '批注', exact: true }).click()
  await workbench.getByRole('button', { name: '添加便签' }).click()
  await viewport.press('Enter')
  const add = page.getByRole('dialog', { name: '添加便签' })
  await add.getByRole('textbox', { name: '批注内容' }).fill('Review the first paragraph.')
  await add.getByRole('button', { name: /^应\s*用$/ }).click()
  await expect(add).toBeHidden()
  const panel = workbench.getByRole('complementary', { name: 'PDF 批注' })
  const note = panel.locator('.pdf-annotation-item').filter({ hasText: 'Review the first paragraph.' })
  await expect(note).toBeVisible()
  const original = (await pageAnnotations(page))[0]!
  await note.getByRole('button', { name: '编辑批注' }).click()
  const change = page.getByRole('dialog', { name: '编辑便签' })
  await change.getByRole('textbox', { name: '批注内容' }).fill('Review updated.')
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const lock = studio.acquireCommandLock(['pdf.command.update-annotation'], { id: 'annotation-draft-lock', message: 'locked' },
      { unitId: officeAPI.getActivePdf()!.getId() })
    Object.assign(window, { releaseAnnotationLock: () => lock.dispose() })
  })
  await expect(change.getByRole('button', { name: /^应\s*用$/ })).toBeDisabled()
  await expect(change.getByRole('textbox', { name: '批注内容' })).toHaveValue('Review updated.')
  await page.evaluate(() => (window as Window & { releaseAnnotationLock: () => void }).releaseAnnotationLock())
  await change.getByRole('button', { name: /^应\s*用$/ }).click()
  await expect(panel.getByText('Review updated.', { exact: true })).toBeVisible()
  const edited = panel.locator('.pdf-annotation-item').filter({ hasText: 'Review updated.' })
  await edited.getByRole('button', { name: '回复便签' }).click()
  const reply = page.getByRole('dialog', { name: '回复便签' })
  await reply.getByRole('textbox', { name: '批注内容' }).fill('Addressed.')
  await reply.getByRole('button', { name: /^应\s*用$/ }).click()
  await expect(panel.getByText('Addressed.', { exact: true })).toBeVisible()
  const response = (await pageAnnotations(page)).find(annotation => annotation.content === 'Addressed.')!
  expect(response.parentId).toBe(original.id)
  await edited.getByRole('button', { name: '解决批注', exact: true }).click()
  await expect(edited.getByRole('button', { name: '重新打开批注' })).toBeVisible()
  await expect.poll(async () => (await pageAnnotations(page)).map(annotation => annotation.content).sort()).toEqual(['Addressed.', 'Review updated.'])
  await viewport.press('ControlOrMeta+z')
  await expect(edited.getByRole('button', { name: '解决批注', exact: true })).toBeVisible()
  await viewport.press('ControlOrMeta+y')
  await expect(edited.getByRole('button', { name: '重新打开批注' })).toBeVisible()
  const filter = panel.getByRole('combobox', { name: '状态' })
  await filter.click()
  await page.getByRole('option', { name: '未解决', exact: true }).click()
  await expect(edited).toBeHidden()
  await expect(panel.getByText('Addressed.', { exact: true })).toBeHidden()
  await filter.click()
  await page.getByRole('option', { name: '已解决', exact: true }).click()
  await expect(edited).toBeVisible()
  await expect(panel.getByText('Addressed.', { exact: true })).toBeVisible()
  await edited.getByRole('button', { name: '删除批注' }).click()
  await expect.poll(async () => (await pageAnnotations(page)).length).toBe(0)
  await viewport.press('ControlOrMeta+z')
  await expect(panel.getByText('Review updated.', { exact: true })).toBeVisible()
  await expect(panel.getByText('Addressed.', { exact: true })).toBeVisible()

  await saveAndReopenPdf(page, viewport)
  await expect.poll(async () => (await pageAnnotations(page)).map(annotation => annotation.content).sort()).toEqual(['Addressed.', 'Review updated.'])
  const reopened = await pageAnnotations(page)
  expect(reopened.find(annotation => annotation.content === 'Addressed.')?.parentId).toBe(reopened.find(annotation => annotation.content === 'Review updated.')?.id)
  expect(reopened.find(annotation => annotation.content === 'Review updated.')?.resolved).toBe(true)
})

test('PDF canvas comment selection reveals the complete thread on its own paginated sidebar', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  const identity = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, pageId = pdf.getPages()[0]!.id
    let last = ''
    for (let index = 0; index < 20; index++) last = pdf.addAnnotation(pageId, { kind: 'text',
      bounds: index === 19 ? [.76, .7, .82, .76] : [.04, .03 + index * .025, .08, .05 + index * .025],
      content: `Thread ${index + 1}: ${'Keep the entire review thread together. '.repeat(18)}` })!
    const reply = pdf.addAnnotation(pageId, { kind: 'text', parentId: last, bounds: [.76, .7, .82, .76], content: 'Final reply to reveal' })!
    studio.executeCommandSync('pdf.ui.annotation-panel', { unitId: pdf.getId() })
    return { pageId, last, reply, revision: pdf.getRevision() }
  })
  const panel = workbench.getByRole('complementary', { name: 'PDF 批注' })
  const paper = viewport.locator(activePaperSelector)
  await expect(panel.locator('.pdf-comment-thread')).toHaveCount(15)
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const size = (await paper.boundingBox())!
  await paper.click({ position: { x: size.width * .79, y: size.height * .73 } })
  const last = panel.locator('.pdf-annotation-item').filter({ hasText: 'Final reply to reveal' })
  await expect(panel.locator('.pdf-comment-thread')).toHaveCount(5)
  await viewport.focus()
  // The Canvas hit may select the reply above its root. Both identities must
  // reach the same thread page, and explicit commands must reveal either one.
  await evaluateWorkbench(page, ({ officeAPI, studio }, identity) => studio.executeCommandSync('pdf.ui.select-annotation',
    { unitId: officeAPI.getActivePdf()!.getId(), pageId: identity.pageId, value: identity.reply }), identity)
  await expect(last).toHaveClass(/is-selected/)
  await expect.poll(() => last.evaluate(item => {
    const list = item.closest('.pdf-annotation-list')!, bounds = item.getBoundingClientRect(), viewport = list.getBoundingClientRect()
    return bounds.bottom > viewport.top && bounds.top < viewport.bottom && list.scrollTop > 0
  })).toBe(true)
  await expect(viewport).toBeFocused()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(identity.revision)
})

async function pdfStamps(page: Page) {
  return (await pageAnnotations(page)).filter(annotation => annotation.kind === 'stamp')
}

for (const invalidGeometry of ['zero-size', 'offscreen'] as const)
test(`PDF stamp refuses a ${invalidGeometry} current page without clearing the pending text tool`, async ({ page }) => {
  await openSource(page, singlePagePdfFixture('Visible stamp owner'))
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  const paper = viewport.locator(activePaperSelector)
  const revision = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!
    if (!studio.executeCommandSync('pdf.ui.insert-text-box', { unitId: pdf.getId() })) throw new Error('Text insertion was refused')
    return pdf.getRevision()
  })
  await paper.evaluate((element, invalidGeometry) => {
    if (invalidGeometry === 'zero-size') (element as HTMLElement).style.display = 'none'
    else (element as HTMLElement).style.transform = 'translate(6000px, 6000px)'
  }, invalidGeometry)
  try {
    const refused = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
      const pdf = officeAPI.getActivePdf()!
      return { accepted: studio.executeCommandSync('pdf.ui.annotation-stamp', { unitId: pdf.getId(), stampName: 'SB_Draft' }),
        revision: pdf.getRevision(), stamps: pdf.getPageByIndex(0)!.getAnnotations().filter(annotation => annotation.kind === 'stamp').length,
        objects: pdf.getPageByIndex(0)!.getContentObjects().length }
    })
    expect(refused).toEqual({ accepted: false, revision, stamps: 0, objects: 1 })
  } finally {
    await paper.evaluate(element => { (element as HTMLElement).style.display = ''; (element as HTMLElement).style.transform = '' })
  }
  const size = (await paper.boundingBox())!
  await paper.click({ position: { x: size.width * .3, y: size.height * .3 } })
  await expect(paper.getByRole('textbox', { name: '编辑页内文字' })).toBeFocused()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return { revision: pdf.getRevision(), kinds: pdf.getPageByIndex(0)!.getContentObjects().map(object => object.kind) }
  })).toEqual({ revision: revision + 1, kinds: ['text', 'text'] })
  expect(await pdfStamps(page)).toHaveLength(0)
})

test('PDF replies keep the author display mention through native save without inferring an account', async ({ page }, testInfo) => {
  await openSource(page, singlePagePdfFixture('Mention review'))
  const viewport = page.locator('.pdf-workbench').getByRole('region', { name: /^PDF 第/ })
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, sheet = pdf.getPageByIndex(0)!
    const id = sheet.addAnnotation({ kind: 'text', author: '林', content: '复核', bounds: [.1, .1, .2, .2] })!
    return studio.executeCommandSync('pdf.ui.reply-annotation', { unitId: pdf.getId(), pageId: sheet.getId(), value: id })
  })
  const dialog = page.getByRole('dialog', { name: '回复便签' })
  const input = dialog.getByRole('textbox', { name: '批注内容' })
  await expect(input).toHaveValue('@林 ')
  await input.fill('@林 已完成')
  await dialog.getByRole('button', { name: /应\s*用/ }).click()
  await expect(dialog).toBeHidden()
  await saveAndReopenPdf(page, viewport, testInfo.outputPath('reply-mention.pdf'))
  const reply = (await pageAnnotations(page)).find(item => item.content === '@林 已完成')
  expect(reply?.mentions).toEqual([{ start: 0, label: '@林' }])
})

test('PDF custom stamp cancels without edits and reopens with its Unicode label', async ({ page }, testInfo) => {
  await openSource(page, singlePagePdfFixture('Stamp text'))
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await workbench.getByRole('tab', { name: '批注', exact: true }).click()
  await workbench.getByRole('button', { name: '图章选项', exact: true }).click()
  await page.getByRole('menuitem', { name: '自定义文字图章', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '自定义文字图章' })
  await dialog.getByLabel('图章文字').fill('取消')
  await dialog.getByRole('button', { name: /取\s*消/ }).click()
  await expect(dialog).toBeHidden()
  expect(await pdfStamps(page)).toHaveLength(0)
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) => studio.executeCommandSync('pdf.ui.annotation-stamp', {
    unitId: officeAPI.getActivePdf()!.getId(), stampName: 'OfficeViewerCustomText' }))).toBe(true)
  await dialog.getByLabel('图章文字').fill('复核 A-17')
  await dialog.getByRole('button', { name: /应\s*用/ }).click()
  await expect(dialog).toBeHidden()
  await expect.poll(() => pdfStamps(page)).toMatchObject([{ content: '复核 A-17' }])
  await saveAndReopenPdf(page, viewport, testInfo.outputPath('custom-stamp.pdf'))
  expect(await pdfStamps(page)).toMatchObject([{ stampName: 'OfficeViewerCustomText', content: '复核 A-17' }])
})

test('PDF image stamps keep the native annotation across undo, redo and file reopen', async ({ page }, testInfo) => {
  await openSource(page, singlePagePdfFixture('Raster stamp'))
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await workbench.getByRole('tab', { name: '批注', exact: true }).click()
  await workbench.getByRole('button', { name: '图章选项', exact: true }).click()
  await page.getByRole('menuitem', { name: '自定义图片图章', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '自定义图片图章' })
  await dialog.locator('input[type=file]').setInputFiles({ name: 'seal.png', mimeType: 'image/png',
    buffer: Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=', 'base64') })
  await dialog.getByRole('button', { name: '插入图章' }).click()
  await expect(dialog).toBeHidden()
  await expect.poll(() => pdfStamps(page)).toMatchObject([{ stampName: 'OfficeViewerCustomImage' }])
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.undo())
  await expect.poll(() => pdfStamps(page)).toHaveLength(0)
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.redo())
  await expect.poll(() => pdfStamps(page)).toHaveLength(1)
  await saveAndReopenPdf(page, viewport, testInfo.outputPath('image-stamp.pdf'))
  expect(await pdfStamps(page)).toMatchObject([{ stampName: 'OfficeViewerCustomImage' }])
})

test('PDF stamp presets place on a rotated page, move with one history entry and reopen as native annotations', async ({ page }, testInfo) => {
  await openSource(page, singlePagePdfFixture('Stamp review'))
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  const paper = viewport.locator(activePaperSelector)
  await workbench.getByRole('button', { name: '向右旋转', exact: true }).click()
  await workbench.getByRole('tab', { name: '批注', exact: true }).click()
  const stamp = workbench.getByRole('button', { name: '图章', exact: true })
  const options = workbench.getByRole('button', { name: '图章选项', exact: true })
  await stamp.click()
  await expect.poll(() => pdfStamps(page)).toMatchObject([{ stampName: 'D_Approved', stampDate: expect.stringMatching(/^\d{4}-\d{2}-\d{2}$/), author: expect.any(String) }])
  await options.click()
  for (const group of ['动态图章', '标准图章', '签署图章', '状态图章']) {
    await expect(page.getByRole('menuitem', { name: group, exact: true })).toBeVisible()
  }
  const standard = page.getByRole('menuitem', { name: '标准图章', exact: true })
  await standard.click()
  await expect(standard).toHaveAttribute('aria-expanded', 'true')
  await page.getByRole('menuitem', { name: '草稿', exact: true }).click()
  await expect.poll(async () => (await pdfStamps(page)).map(annotation => annotation.stampName)).toEqual(['D_Approved', 'SB_Draft'])
  const original = (await pdfStamps(page))[1]!
  const center: [number, number] = [(original.bounds[0] + original.bounds[2]) / 2, (original.bounds[1] + original.bounds[3]) / 2]
  expect(center[0]).toBeCloseTo(.5, 2)
  expect(center[1]).toBeCloseTo(.5, 2)
  const revision = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!
    const cancel = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.unitId === pdf.getId() && event.id === 'pdf.ui.move-stamp') event.cancel = true
    })
    Object.assign(window, { permitStampMove: () => cancel.dispose() })
    return pdf.getRevision()
  })
  await dragPageRegion(page, paper, center, [center[0] + .19, center[1] + .17])
  await viewport.press('Shift+ArrowRight')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.moveSelectedStamp([.2, .3]))).toBe(false)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(revision)
  expect((await pdfStamps(page))[1]!.bounds).toEqual(original.bounds)
  await page.evaluate(() => (window as Window & { permitStampMove(): void }).permitStampMove())
  await dragPageRegion(page, paper, center, [center[0] + .19, center[1] + .17])
  const moved = (await pdfStamps(page)).find(annotation => annotation.id === original.id)!
  expect(moved.bounds[0] - original.bounds[0]).toBeCloseTo(.19, 2)
  expect(moved.bounds[1] - original.bounds[1]).toBeCloseTo(.17, 2)
  await viewport.press('ControlOrMeta+z')
  await expect.poll(async () => (await pdfStamps(page)).find(annotation => annotation.id === original.id)?.bounds).toEqual(original.bounds)
  await viewport.press('ControlOrMeta+y')
  await expect.poll(async () => (await pdfStamps(page)).find(annotation => annotation.id === original.id)?.bounds).toEqual(moved.bounds)

  await stamp.click()
  await expect.poll(async () => (await pdfStamps(page)).map(annotation => annotation.stampName)).toEqual(['D_Approved', 'SB_Draft', 'SB_Draft'])
  await viewport.press('ControlOrMeta+z')
  await expect.poll(async () => (await pdfStamps(page)).map(annotation => annotation.stampName)).toEqual(['D_Approved', 'SB_Draft'])
  const transformed = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, sheet = pdf.getPageByIndex(0)!
    const stamp = sheet.getAnnotationElements().find(item => item.getAnnotationType() === 'stamp')!
    // On this rotated 320 × 240 pt page the dynamic stamp is 304 pt wide.
    // A quarter turn only fits after a proportional resize around its center.
    const before = stamp.getTransform(), revision = pdf.getRevision()
    let rejected = false
    try { stamp.setRotation(90) }
    catch (error) {
      if (!(error instanceof RangeError) || !error.message.includes('outside the page')) throw error
      rejected = true
    }
    const unchanged = pdf.getRevision() === revision && JSON.stringify(stamp.getTransform()) === JSON.stringify(before)
    stamp.setTransform({ ...before, left: before.left + before.width / 4, top: before.top + before.height / 4,
      width: before.width / 2, height: before.height / 2 })
    const apply = (value: string) => studio.executeCommandSync('pdf.ui.annotation-transform', {
      unitId: pdf.getId(), pageId: sheet.getId(), objectId: stamp.getId(), value })
    return { rejected, unchanged, results: [apply('rotate-right'), apply('flip-horizontal'), stamp.getTransform()] }
  })
  expect(transformed).toMatchObject({ rejected: true, unchanged: true, results: [true, true, { rotation: 90, flipX: true }] })
  await saveAndReopenPdf(page, viewport, testInfo.outputPath('pdf-stamp-reopen.pdf'))
  const reopened = await pdfStamps(page)
  expect(reopened.map(annotation => annotation.stampName)).toEqual(['D_Approved', 'SB_Draft'])
  expect(reopened[0]?.stampDate).toMatch(/^\d{4}-\d{2}-\d{2}$/)
  expect(reopened[0]?.frame).toMatchObject({ angle: 90, flipX: true, flipY: false })
  for (const [index, value] of moved.bounds.entries()) expect(reopened[1]?.bounds[index]).toBeCloseTo(value, 3)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    officeAPI.registerPdfPermissionProvider(pdf.getId(), ({ operation }) => operation !== 'annotate')
  })
  await workbench.getByRole('tab', { name: '批注', exact: true }).click()
  await expect(stamp).toBeDisabled()
  await expect(options).toBeDisabled()
})

function pdfPagesText(page: Page): Promise<string[]> {
  return evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    const text: string[] = []
    for (const page of pdf.getPages()) {
      const spans = await pdf.getPageText(page.id)
      text.push(spans.map((span, index) => (index ? span.separatorBefore : '') + span.text).join(''))
    }
    return text
  })
}

test('find open and close do not reclaim focus from a newer status input', async ({ page }) => {
  await openSource(page)
  const pageNumber = page.getByRole('spinbutton', { name: '跳转页码' })
  for (const id of ['pdf.ui.find', 'pdf.ui.close-find']) {
    await evaluateWorkbench(page, ({ officeAPI, studio }, command) => {
      const root = document.querySelector<HTMLElement>('.pdf-workbench')!
      root.querySelector<HTMLElement>('.pdf-viewport')!.focus()
      if (!studio.executeCommandSync(command, { unitId: officeAPI.getActivePdf()!.getId() })) throw Error('Find command rejected')
      root.querySelector<HTMLInputElement>('input[aria-label="跳转页码"]')!.focus()
    }, id)
    await expect(pageNumber).toBeFocused()
  }
})

test('PDF search preserves a leading, trailing or standalone space through input, Worker and native replacement', async ({ page }) => {
  await openSource(page)
  await page.locator('.pdf-viewport').press('ControlOrMeta+h')
  const toolbar = page.getByRole('search', { name: 'PDF 查找' }), input = toolbar.getByRole('textbox', { name: '在 PDF 中查找' })
  await toolbar.getByRole('checkbox', { name: '区分大小写' }).check()
  await input.fill(' Alpha ')
  await expect(toolbar.getByText('无结果', { exact: true })).toBeVisible()
  for (const literal of ['Alpha ', ' Alpha']) {
    await input.fill(literal)
    await expect(toolbar.getByText('1 / 1', { exact: true })).toBeVisible()
    expect(await evaluateWorkbench(page, async ({ officeAPI }, text) => {
      const outcome = await officeAPI.getActivePdf()!.search(text, { matchCase: true })
      return outcome.matches.map(hit => hit.text)
    }, literal)).toEqual([literal])
  }
  await input.fill(' ')
  await expect(toolbar.getByText(/^[12] \/ 2$/)).toBeVisible()
  await toolbar.getByRole('textbox', { name: '替换为' }).fill('_')
  await toolbar.getByRole('button', { name: '替换全文档' }).click()
  await expect(toolbar.getByText('已替换 2 处', { exact: true })).toBeVisible()
  expect(await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, first = pdf.getPageByIndex(0)!
    const spans = await pdf.getPageText(first.getId())
    return { objects: first.getContentObjects().map(object => object.text), extracted: spans.map(span => span.text).join('') }
  })).toEqual({ objects: ['Alpha_alpha'], extracted: 'Alpha_alpha' })
  await expect.poll(() => pdfPagesText(page)).toEqual(['Alpha_alpha', 'alphabet_Alpha'])
  await page.locator('.pdf-viewport').press('ControlOrMeta+z')
  await expect.poll(() => pdfPagesText(page)).toEqual(['Alpha alpha', 'alphabet Alpha'])
})

test('PDF replace uses the active find settings, current page scope and one native history transaction per batch', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await viewport.press('ControlOrMeta+h')
  const toolbar = workbench.getByRole('search', { name: 'PDF 查找' })
  const query = toolbar.getByRole('textbox', { name: '在 PDF 中查找' })
  await toolbar.getByRole('checkbox', { name: '区分大小写' }).check()
  await toolbar.getByRole('checkbox', { name: '全词匹配' }).check()
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const unitId = officeAPI.getActivePdf()!.getId()
    return ['pdf.ui.replace-page', 'pdf.ui.replace-document'].map(id => studio.executeCommandSync(id, { unitId }))
  })).toEqual([false, false])
  await query.fill('no-such-PDF-hit')
  await expect(toolbar.getByText('无结果', { exact: true })).toBeVisible()
  await expect(toolbar.getByRole('button', { name: '替换本页全部' })).toBeDisabled()
  await expect(toolbar.getByRole('button', { name: '替换全文档' })).toBeDisabled()
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) => studio.executeCommandSync('pdf.ui.replace-document',
    { unitId: officeAPI.getActivePdf()!.getId() }))).toBe(false)
  await query.fill('Alpha')
  await expect(toolbar.getByText('1 / 2', { exact: true })).toBeVisible()
  await toolbar.getByRole('textbox', { name: '替换为' }).fill('Omega')
  await toolbar.getByRole('button', { name: '替换本页全部' }).click()
  await expect(toolbar.getByText('已替换 1 处', { exact: true })).toBeVisible()
  await expect.poll(() => pdfPagesText(page)).toEqual(['Omega alpha', 'alphabet Alpha'])
  await viewport.press('ControlOrMeta+z')
  await expect.poll(() => pdfPagesText(page)).toEqual(['Alpha alpha', 'alphabet Alpha'])
  await expect(toolbar.getByText(/\d \/ 2/)).toBeVisible()
  await toolbar.getByRole('button', { name: '替换全文档' }).click()
  await expect(toolbar.getByText('已替换 2 处', { exact: true })).toBeVisible()
  await expect.poll(() => pdfPagesText(page)).toEqual(['Omega alpha', 'alphabet Omega'])
  await viewport.press('ControlOrMeta+z')
  await expect.poll(() => pdfPagesText(page)).toEqual(['Alpha alpha', 'alphabet Alpha'])
  await viewport.press('ControlOrMeta+y')
  await expect.poll(() => pdfPagesText(page)).toEqual(['Omega alpha', 'alphabet Omega'])
  await saveAndReopenPdf(page, viewport)
  await expect.poll(() => pdfPagesText(page)).toEqual(['Omega alpha', 'alphabet Omega'])
})

test('PDF replace permission loss closes the replacement row while keeping find and the source untouched', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await viewport.press('ControlOrMeta+h')
  const toolbar = workbench.getByRole('search', { name: 'PDF 查找' })
  await toolbar.getByRole('textbox', { name: '在 PDF 中查找' }).fill('Alpha')
  await toolbar.getByRole('textbox', { name: '替换为' }).fill('Omega')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    officeAPI.registerPdfPermissionProvider(pdf.getId(), ({ action }) => action !== 'edit')
  })
  await expect(toolbar).toBeVisible()
  await expect(toolbar.getByRole('textbox', { name: '替换为' })).toBeHidden()
  await expect(workbench.getByRole('button', { name: '替换', exact: true })).toBeDisabled()
  await expect.poll(() => pdfPagesText(page)).toEqual(['Alpha alpha', 'alphabet Alpha'])
})

function fieldValues(page: Page) {
  return evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return Object.fromEntries(pdf.getFormFields().map(field => [field.name, field.value]))
  })
}

test('native field rotation and justification reach the active PDF input independently of page rotation', async ({ page }) => {
  await openSource(page, formPdfFixture('/MK << /R 90 >> /Q 2'))
  const workbench = page.locator('.pdf-workbench')
  await openPdfToolTab(workbench, '表单')
  await workbench.getByRole('button', { name: '开始填写' }).click()
  const editor = workbench.locator('.pdf-form-editor')
  const name = editor.getByRole('textbox', { name: 'Name' })
  await expect(name).toBeFocused()
  await expect(name).toHaveCSS('text-align', 'right')
  expect(await editor.locator('.pdf-form-control').evaluate(element => {
    const matrix = new DOMMatrix(getComputedStyle(element).transform)
    return [matrix.a, matrix.b, matrix.c, matrix.d].map(Math.round)
  })).toEqual([0, -1, 1, 0])
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getFormFields().find(f => f.name === 'Name')))
    .toMatchObject({ rotation: 0, widgetRotation: 90, quadding: 2 })
})

test('PDF AcroForm fill mode commits text, checkboxes, cross-page radio groups and choice values', async ({ page }) => {
  await openSource(page, formPdfFixture())
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await openPdfToolTab(workbench, '表单')
  await workbench.getByRole('button', { name: '开始填写' }).click()
  const editor = viewport.locator('.pdf-form-editor')
  const name = editor.getByRole('textbox', { name: 'Name' })
  await expect(name).toBeFocused()
  await expect(name).toHaveValue('Initial')
  await name.fill('Edited')
  await name.press('Tab')
  const checkbox = editor.getByRole('checkbox', { name: 'Agree' })
  await expect(checkbox).toBeFocused()
  await checkbox.press('Space')
  await expect(checkbox).toBeChecked()
  await checkbox.press('Tab')
  await expect(editor.getByRole('radio', { name: 'Option' })).toBeChecked()
  await workbench.getByRole('button', { name: '下一个字段' }).click()
  await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 2 页')
  await editor.getByRole('radio', { name: 'Option' }).click()
  await workbench.getByRole('button', { name: '下一个字段' }).click()
  const city = editor.getByRole('combobox', { name: 'City' })
  await city.click()
  await page.getByRole('option', { name: 'Unspecified city' }).click()
  await expect.poll(async () => (await fieldValues(page)).City).toEqual({ kind: 'choice', values: [''] })
  await city.click()
  await page.getByRole('option', { name: 'Beta city' }).click()
  const filled = { Name: { kind: 'text', text: 'Edited' }, Agree: { kind: 'button', name: 'Yes' }, Option: { kind: 'button', name: 'B' },
    City: { kind: 'choice', values: ['b'] }, Locked: { kind: 'text', text: 'Read only' } }
  await expect.poll(() => fieldValues(page)).toEqual(filled)

  await workbench.getByRole('button', { name: '字段属性' }).click()
  const panel = workbench.getByRole('complementary', { name: 'PDF 表单属性' })
  await panel.getByRole('combobox', { name: '表单字段' }).click()
  await page.getByRole('option', { name: 'Locked · 第 2 页' }).click()
  await expect(panel.getByText('只读', { exact: true })).toBeVisible()
  await expect(editor).toHaveCount(0)
  await workbench.getByRole('button', { name: '清空表单' }).click()
  await expect.poll(() => fieldValues(page)).toEqual({ Name: { kind: 'text', text: '' }, Agree: { kind: 'button', name: null }, Option: { kind: 'button', name: null },
    City: { kind: 'choice', values: [] }, Locked: { kind: 'text', text: 'Read only' } })
  await viewport.press('ControlOrMeta+z')
  await expect.poll(() => fieldValues(page)).toEqual(filled)
  await workbench.getByRole('button', { name: '恢复默认值' }).click()
  await expect.poll(() => fieldValues(page)).toEqual({ Name: { kind: 'text', text: 'Default' }, Agree: { kind: 'button', name: null }, Option: { kind: 'button', name: 'A' },
    City: { kind: 'choice', values: ['a'] }, Locked: { kind: 'text', text: 'Read only' } })
  await viewport.press('ControlOrMeta+z')
  await expect.poll(() => fieldValues(page)).toEqual(filled)
  await workbench.getByRole('button', { name: '结束填写' }).click()
  await expect(viewport).toBeFocused()
  await expect(editor).toHaveCount(0)
  await saveAndReopenPdf(page, viewport)
  await expect.poll(() => fieldValues(page)).toEqual(filled)
})

test('PDF AcroForm revokes the active input bridge and discards its uncommitted draft', async ({ page }) => {
  await openSource(page, formPdfFixture())
  const workbench = page.locator('.pdf-workbench')
  await openPdfToolTab(workbench, '表单')
  await workbench.getByRole('button', { name: '开始填写' }).click()
  const name = workbench.locator('.pdf-form-editor').getByRole('textbox', { name: 'Name' })
  await name.fill('Uncommitted')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    officeAPI.registerPdfPermissionProvider(pdf.getId(), ({ action }) => action !== 'edit')
  })
  await expect(name).toBeHidden()
  await expect(workbench.getByRole('button', { name: '开始填写' })).toBeDisabled()
  expect((await fieldValues(page)).Name).toEqual({ kind: 'text', text: 'Initial' })
})

function pdfContentObjects(page: Page) {
  return evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return pdf.getContentObjects(pdf.getPages()[0]!.id)
  })
}

async function firstPageImages(page: Page) {
  return (await pdfContentObjects(page)).filter(object => object.kind === 'image')
}

async function dragPageRegion(page: Page, paper: Locator, from: [number, number], to: [number, number]): Promise<void> {
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const bounds = await paper.boundingBox()
  if (!bounds) throw new Error('Expected the page canvas')
  await page.mouse.move(bounds.x + bounds.width * from[0], bounds.y + bounds.height * from[1])
  await page.mouse.down()
  await page.mouse.move(bounds.x + bounds.width * to[0], bounds.y + bounds.height * to[1], { steps: 6 })
  await page.mouse.up()
}

test('PDF export and print commit the current text draft once and wait for linked IME input', async ({ page }) => {
  await openSource(page)
  await interceptPrint(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '插入文本框' }).click()
  await page.getByRole('menuitem', { name: '横排文本框', exact: true }).click()
  const paper = viewport.locator(activePaperSelector)
  await dragPageRegion(page, paper, [.15, .42], [.6, .60])
  const editor = paper.getByRole('textbox', { name: '编辑页内文字' })
  await expect(editor).toBeFocused()
  await editor.fill('Before export')
  await editor.press('ControlOrMeta+Enter')
  await expect(editor).toBeHidden()
  const id = await paper.getAttribute('data-pdf-selected-object')
  expect(id).toBeTruthy()
  const box = async () => (await pdfContentObjects(page)).find(item => item.id === id)!
  const text = (await openObjectInspector(page)).getByRole('textbox', { name: '对象文字' })
  await text.fill('Current export draft')
  const revision = await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())
  expect((await box()).text).toBe('Before export')

  await text.dispatchEvent('compositionstart', { data: '文' })
  const blocked = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    try { return !await officeAPI.exportPdfAsync(pdf.getId()) }
    catch (reason) { return reason instanceof DOMException && reason.name === 'AbortError' }
  })
  expect(blocked).toBe(true)
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const unitId = officeAPI.getActivePdf()!.getId()
    return ['pdf.ui.print', 'pdf.ui.quick-print', 'pdf.ui.visual-signature', 'pdf.ui.recognize-text',
      'pdf.ui.protect', 'pdf.ui.sanitize-pdf', 'pdf.ui.inspect-signatures'].map(id => studio.executeCommandSync(id, { unitId }))
  })).toEqual(Array(7).fill(false))
  await expect(page.getByRole('dialog', { name: '打印 PDF' })).toBeHidden()
  expect(await printCaptures(page)).toEqual([])
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(revision)
  await expect(text).toHaveValue('Current export draft')
  await text.dispatchEvent('compositionend', { data: '' })

  const reopenedText = await evaluateWorkbench(page, async ({ officeAPI }, id) => {
    const pdf = officeAPI.getActivePdf()!
    const file = await officeAPI.exportPdfAsync(pdf.getId())
    if (!file) throw new Error('The open PDF must export after composition ends')
    const reopened = await officeAPI.openPdf(file, { makeCurrent: false })
    try { return reopened.getContentObjects(reopened.getPages()[0]!.id).find(item => item.id === id)?.text }
    finally { officeAPI.closePdf(reopened.getId()) }
  }, id)
  expect(reopenedText).toBe('Current export draft')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(revision + 1)

  await text.fill('Current print draft')
  await viewport.press('ControlOrMeta+p')
  const dialog = page.getByRole('dialog', { name: '打印 PDF' })
  await expect(dialog).toBeVisible()
  expect((await box()).text).toBe('Current print draft')
  await dialog.getByRole('button', { name: /^打\s*印$/ }).click()
  await expect.poll(async () => (await printCaptures(page)).length).toBe(1)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(revision + 2)
})

test('PDF content text boxes accept native content and properties, move and resize through the canvas, and reopen', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  const paper = viewport.locator(activePaperSelector)
  const existing = await pdfContentObjects(page)
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '插入文本框' }).click()
  await page.getByRole('menuitem', { name: '横排文本框', exact: true }).click()
  await dragPageRegion(page, paper, [.15, .42], [.6, .60])
  const editor = paper.getByRole('textbox', { name: '编辑页内文字' })
  await expect(editor).toBeFocused()
  await editor.fill('Editable box')
  await editor.press('ControlOrMeta+Enter')
  await expect(editor).toBeHidden()
  const added = (await pdfContentObjects(page)).filter(item => !existing.some(previous => previous.id === item.id))
  expect(added).toMatchObject([{ kind: 'text', text: 'Editable box' }])
  const id = added[0]!.id
  const box = async () => (await pdfContentObjects(page)).find(item => item.id === id)!
  await expect(paper).toHaveAttribute('data-pdf-selected-object', id)
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) =>
    studio.executeCommandSync('pdf.ui.object-properties', { unitId: officeAPI.getActivePdf()!.getId(), value: 'open' }))).toBe(true)
  const panel = workbench.getByRole('complementary', { name: 'PDF 对象属性' })
  const text = panel.getByRole('textbox', { name: '对象文字' })
  await expect(text).toHaveValue('Editable box')
  await panel.getByRole('spinbutton', { name: '对象字号' }).fill('16')
  await panel.getByRole('checkbox', { name: '粗体' }).check()
  await panel.getByRole('combobox', { name: '对齐', exact: true }).click()
  await page.getByRole('option', { name: '居中' }).click()
  await panel.getByRole('button', { name: '应用属性' }).click()
  const initial = await box()
  expect(initial).toMatchObject({ text: 'Editable box', kind: 'text', fontSize: 16, bold: true, alignment: 'center' })
  const revision = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())
  const before = await revision()
  const [left, top, right, bottom] = initial.bounds
  const x = (left + right) / 2, y = (top + bottom) / 2
  await dragPageRegion(page, paper, [x, y], [x + .07, y + .06])
  const moved = await box()
  expect(await revision()).toBe(before + 1)
  expect(moved).toEqual({ ...initial, bounds: moved.bounds })
  moved.bounds.forEach((v, i) => expect(v - initial.bounds[i]!).toBeCloseTo(i % 2 ? .06 : .07, 2))
  expect((await pdfContentObjects(page)).filter(item => item.id !== id)).toEqual(existing)
  await expect(paper).toHaveAttribute('data-pdf-object-controls', /bottom-right/)
  const grip = await paper.evaluate(element => {
    const controls = JSON.parse(element.getAttribute('data-pdf-object-controls')!)
    const handle = controls.resize.find((item: { handle: string }) => item.handle === 'bottom-right')
    return { x: handle.x / controls.width, y: handle.y / controls.height }
  })
  await dragPageRegion(page, paper, [grip.x, grip.y], [grip.x + .08, grip.y + .06])
  const resized = await box()
  expect(resized.bounds[2]).toBeGreaterThan(moved.bounds[2])
  expect(resized.bounds[3]).toBeGreaterThan(moved.bounds[3])
  await panel.getByRole('spinbutton', { name: '对象旋转' }).fill('12')
  await panel.getByRole('button', { name: '应用属性' }).click()
  expect((await box()).angle).toBe(12)
  await viewport.press('ControlOrMeta+z')
  expect((await box()).angle).toBe(0)
  await viewport.press('ControlOrMeta+y')
  expect((await box()).angle).toBe(12)
  await saveAndReopenPdf(page, viewport)
  await expect.poll(async () => (await box())?.text).toBe('Editable box')
  const saved = await box()
  expect(saved).toMatchObject({ angle: 12, fontSize: 16, bold: true, alignment: 'center' })
  saved.bounds.forEach((v, i) => expect(v).toBeCloseTo(resized.bounds[i]!, 5))
  expect((await pdfPagesText(page))[0]).toContain('Editable box')
})

test('PDF overlapping shapes use native layer order, object deletion and history', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  const paper = viewport.locator(activePaperSelector)
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '形状', exact: true }).click()
  await page.getByRole('menuitem', { name: '矩形', exact: true }).click()
  await dragPageRegion(page, paper, [.2, .42], [.62, .7])
  await workbench.getByRole('button', { name: '形状', exact: true }).click()
  await page.getByRole('menuitem', { name: '椭圆', exact: true }).click()
  await dragPageRegion(page, paper, [.35, .48], [.7, .66])
  const panel = await openObjectInspector(page)
  expect((await pdfContentObjects(page)).map(object => object.kind)).toEqual(['text', 'rectangle', 'ellipse'])
  await panel.getByRole('button', { name: '置于底层' }).click()
  expect((await pdfContentObjects(page)).map(object => object.kind)).toEqual(['ellipse', 'text', 'rectangle'])
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const bounds = await paper.boundingBox()
  if (!bounds) throw new Error('Expected the page canvas')
  await paper.click({ position: { x: bounds.width * .5, y: bounds.height * .57 } })
  const selected = (await pdfContentObjects(page)).find(object => object.kind === 'rectangle')!
  await expect(paper).toHaveAttribute('data-pdf-selected-object', selected.id)
  await viewport.press('Delete')
  expect((await pdfContentObjects(page)).map(object => object.kind)).toEqual(['ellipse', 'text'])
  await viewport.press('ControlOrMeta+z')
  expect((await pdfContentObjects(page)).map(object => object.kind)).toEqual(['ellipse', 'text', 'rectangle'])
  await saveAndReopenPdf(page, viewport)
  await expect.poll(async () => (await pdfContentObjects(page)).map(object => object.kind)).toEqual(['ellipse', 'text', 'rectangle'])
})

test('PDF page insertion from the thumbnail context menu preserves file order, history and native reopening', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await workbench.getByLabel('页面缩略图').getByRole('button', { name: '第 2 页', exact: true }).click({ button: 'right' })
  await page.getByRole('menuitem', { name: '从 PDF 插入到前面' }).click()
  const dialog = page.getByRole('dialog', { name: '从 PDF 插入页面' })
  await expect(dialog.getByText('第 2 页之前', { exact: true })).toBeVisible()
  await dialog.locator('input[type=file]').setInputFiles([
    { name: 'append-a.pdf', mimeType: 'application/pdf', buffer: singlePagePdfFixture('Imported A') },
    { name: 'append-b.pdf', mimeType: 'application/pdf', buffer: singlePagePdfFixture('Imported B') },
  ])
  await dialog.getByRole('button', { name: /^插\s*入$/ }).click()
  await expect(dialog.getByText('已插入 2 页', { exact: true })).toBeVisible()
  await dialog.getByRole('button', { name: /^完\s*成$/ }).click()
  await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 4 页')
  await expect(viewport).toBeFocused()
  const merged = ['Alpha alpha', 'Imported A', 'Imported B', 'alphabet Alpha']
  await expect.poll(() => pdfPagesText(page)).toEqual(merged)
  await viewport.press('ControlOrMeta+z')
  await expect.poll(() => pdfPagesText(page)).toEqual(['Alpha alpha', 'alphabet Alpha'])
  await viewport.press('ControlOrMeta+y')
  await expect.poll(() => pdfPagesText(page)).toEqual(merged)
  await saveAndReopenPdf(page, viewport)
  await expect.poll(() => pdfPagesText(page)).toEqual(merged)
})

test('PDF page extraction uses output ranges and a split streams one independently downloadable file at a time', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  await openPdfToolTab(workbench, '文件')
  await workbench.getByRole('button', { name: '提取页面', exact: true }).click()
  const extract = page.getByRole('dialog', { name: '提取 PDF 页面' })
  await extract.getByRole('combobox', { name: '页码范围', exact: true }).click()
  await page.getByRole('option', { name: '指定页码' }).click()
  const ranges = extract.getByRole('textbox', { name: '输出页码' })
  await ranges.fill('4')
  await extract.getByRole('button', { name: '提取并下载' }).click()
  await expect(extract.getByRole('alert')).toBeVisible()
  await ranges.fill('2')
  const extractDownload = page.waitForEvent('download')
  await extract.getByRole('button', { name: '提取并下载' }).click()
  const extracted = await extractDownload
  expect(extracted.suggestedFilename()).toContain('提取页面')
  await extract.getByRole('button', { name: /^完\s*成$/ }).click()

  await workbench.getByRole('button', { name: '拆分 PDF', exact: true }).click()
  const split = page.getByRole('dialog', { name: '拆分 PDF' })
  await split.getByRole('button', { name: '开始拆分' }).click()
  const firstDownload = page.waitForEvent('download')
  await split.getByRole('button', { name: '下载第 1 份' }).click()
  const first = await firstDownload
  const secondDownload = page.waitForEvent('download')
  await split.getByRole('button', { name: '下载第 2 份' }).click()
  const second = await secondDownload
  await expect(split.getByText('已发起 2 / 2 份下载')).toBeVisible()
  expect(first.suggestedFilename()).toMatch(/-1\.pdf$/)
  expect(second.suggestedFilename()).toMatch(/-2\.pdf$/)
  await split.getByRole('button', { name: /^完\s*成$/ }).click()

  for (const [download, expected] of [[extracted, 'alphabet Alpha'], [first, 'Alpha alpha'], [second, 'alphabet Alpha']] as const) {
    const path = await download.path()
    if (!path) throw new Error('Expected a downloaded native PDF')
    await page.locator('.file-picker-host input[type=file]').setInputFiles({
      name: download.suggestedFilename(), mimeType: 'application/pdf', buffer: await readFile(path),
    })
    await expect.poll(() => pdfPagesText(page)).toEqual([expected])
  }
})

async function pngPdfFixture(page: Page, width: number, height: number): Promise<Buffer> {
  const bytes = await page.evaluate(async ({ width, height }) => {
    const canvas = new OffscreenCanvas(width, height)
    const context = canvas.getContext('2d')!
    context.fillStyle = '#d04036'
    context.fillRect(0, 0, width, height)
    context.fillStyle = '#3361ff'
    context.fillRect(width / 2, 0, width / 2, height / 2)
    return Array.from(new Uint8Array(await (await canvas.convertToBlob({ type: 'image/png' })).arrayBuffer()))
  }, { width, height })
  return Buffer.from(bytes)
}

test('PDF visual signatures insert typed, drawn and uploaded artwork and keep their methods through native reopening', async ({ page }, testInfo) => {
  await openSource(page, singlePagePdfFixture('Signature review page'))
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  const dialog = page.getByRole('dialog', { name: '插入签名' })
  const apply = dialog.getByRole('button', { name: '应用签名' })
  const showDialog = async () => {
    await workbench.getByRole('tab', { name: '批注', exact: true }).click()
    await workbench.getByRole('button', { name: '插入签名', exact: true }).click()
    await expect(dialog).toBeVisible()
  }
  const methods = async () => (await firstPageImages(page)).map(object => object.image?.visualSignature)

  await showDialog()
  await expect(apply).toBeDisabled()
  await dialog.getByRole('textbox', { name: '签名文字' }).fill('Ada Example')
  await apply.click()
  await expect(dialog).toBeHidden()
  await expect(viewport).toBeFocused()
  await expect.poll(methods).toEqual(['typed'])

  await showDialog()
  await dialog.getByText('手写', { exact: true }).click()
  const canvas = dialog.getByRole('img', { name: '手写签名画布' })
  const box = await canvas.boundingBox()
  if (!box) throw new Error('Expected the drawing surface for the signature')
  await page.mouse.move(box.x + .22 * box.width, box.y + .66 * box.height)
  await page.mouse.down()
  await page.mouse.move(box.x + .46 * box.width, box.y + .24 * box.height, { steps: 5 })
  await page.mouse.move(box.x + .74 * box.width, box.y + .66 * box.height, { steps: 5 })
  await page.mouse.up()
  await expect(apply).toBeEnabled()
  await dialog.getByRole('button', { name: '撤销笔画' }).click()
  await expect(apply).toBeDisabled()
  await dialog.getByRole('button', { name: '重做笔画' }).click()
  await apply.click()
  await expect(dialog).toBeHidden()
  await expect.poll(methods).toEqual(['typed', 'drawn'])

  await showDialog()
  await dialog.getByText('图片', { exact: true }).click()
  await dialog.locator('input[type=file]').setInputFiles({
    name: 'uploaded-signature.png', mimeType: 'image/png', buffer: await pngPdfFixture(page, 160, 60),
  })
  await expect(dialog.getByText('uploaded-signature.png', { exact: true })).toBeVisible()
  await apply.click()
  await expect(dialog).toBeHidden()
  await expect.poll(methods).toEqual(['typed', 'drawn', 'image'])
  const images = (await firstPageImages(page)).map(object => object.image)
  expect(images.map(image => [image?.width, image?.height])).toEqual([[1200, 360], [1200, 360], [160, 60]])
  await viewport.press('ControlOrMeta+z')
  await expect.poll(methods).toEqual(['typed', 'drawn'])
  await viewport.press('ControlOrMeta+y')
  await expect.poll(methods).toEqual(['typed', 'drawn', 'image'])
  await saveAndReopenPdf(page, viewport, testInfo.outputPath('pdf-visual-signatures.pdf'))
  await expect.poll(methods).toEqual(['typed', 'drawn', 'image'])

  await showDialog()
  await dialog.getByRole('textbox', { name: '签名文字' }).fill('Discard this draft')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    officeAPI.registerPdfPermissionProvider(pdf.getId(), ({ action }) => action !== 'edit')
  })
  await expect(dialog).toBeHidden()
  await expect(workbench.getByRole('button', { name: '插入签名', exact: true })).toBeDisabled()
  expect(await methods()).toEqual(['typed', 'drawn', 'image'])
})

test('PDF image insertion, crop and replacement keep the native object geometry and edit history', async ({ page }) => {
  await openSource(page)
  const source = await pngPdfFixture(page, 12, 8), replacement = await pngPdfFixture(page, 8, 12)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  const revision = await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '插入图片', exact: true }).click()
  const insert = page.getByRole('dialog', { name: '插入 PDF 图片' })
  await insert.locator('input[type=file]').setInputFiles({ name: 'source.png', mimeType: 'image/png', buffer: source })
  await insert.getByRole('button', { name: '插入图片', exact: true }).click()
  await expect(insert).toBeHidden()
  await expect.poll(async () => (await firstPageImages(page)).length).toBe(1)
  const panel = workbench.getByRole('complementary', { name: 'PDF 对象属性' })
  await expect(panel).toBeHidden()
  const first = (await firstPageImages(page))[0]!
  const frame = await visiblePdfPageFrame(page)
  expect((first.bounds[2] - first.bounds[0]) * frame.width).toBeCloseTo(9)
  expect((first.bounds[3] - first.bounds[1]) * frame.height).toBeCloseTo(6)
  expect(first.bounds[0] + first.bounds[2]).toBeCloseTo(1)
  expect(first.bounds[1] + first.bounds[3]).toBeCloseTo(1)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(revision + 1)
  expect(first.image?.crop).toEqual([0, 0, 1, 1])
  await workbench.getByRole('tab', { name: '视图', exact: true }).click()
  await workbench.getByRole('button', { name: '属性', exact: true }).click()
  await expect(panel.getByText('12 × 8 px')).toBeVisible()
  await panel.getByRole('spinbutton', { name: '左侧裁剪' }).fill('25')
  await panel.getByRole('spinbutton', { name: '底部裁剪' }).fill('12.5')
  await panel.getByRole('button', { name: '应用属性' }).click()
  expect((await firstPageImages(page))[0]!.image?.crop).toEqual([.25, 0, 1, .875])

  await panel.getByRole('button', { name: '替换图片' }).click()
  const replace = page.getByRole('dialog', { name: '替换 PDF 图片' })
  await replace.locator('input[type=file]').setInputFiles({ name: 'bad.png', mimeType: 'image/png', buffer: Buffer.from('invalid image') })
  await replace.getByRole('button', { name: /^替\s*换$/ }).click()
  await expect(replace.getByRole('alert')).toBeVisible()
  await replace.locator('input[type=file]').setInputFiles({ name: 'replacement.png', mimeType: 'image/png', buffer: replacement })
  await replace.getByRole('button', { name: /^替\s*换$/ }).click()
  await expect(replace).toBeHidden()
  await expect(panel.getByText('8 × 12 px')).toBeVisible()
  const replaced = (await firstPageImages(page))[0]!
  expect(replaced.id).toBe(first.id)
  expect(replaced.bounds).toEqual(first.bounds)
  expect(replaced.image?.crop).toEqual([.25, 0, 1, .875])
  expect(replaced.image?.assetId).not.toBe(first.image?.assetId)
  await viewport.press('ControlOrMeta+z')
  await expect(panel.getByText('12 × 8 px')).toBeVisible()
  await viewport.press('ControlOrMeta+y')
  await expect(panel.getByText('8 × 12 px')).toBeVisible()
  await saveAndReopenPdf(page, viewport)
  await expect.poll(async () => (await firstPageImages(page))[0]?.image).toMatchObject({ width: 8, height: 12, crop: [.25, 0, 1, .875] })
})

test('point-based markup and ink stay editable after a native save and reopen', async ({ page }) => {
  await openSource(page)
  const viewport = page.locator('.pdf-workbench .pdf-viewport')
  const inserted = await evaluateWorkbench(page, ({ officeAPI }) => {
    const target = officeAPI.getActivePdf()!.getPageByIndex(0)!
    const highlight = target.insertAnnotation({ annotationType: 'highlight', left: 36, top: 60, width: 120, height: 20 })
    highlight.setStyle({ fill: { color: '#ffd400' }, opacity: .5 })
    const ink = target.insertAnnotation({ annotationType: 'ink', left: 30, top: 120, width: 100, height: 40,
      ink: { paths: [[[32, 125], [64, 145], [120, 150]]], stroke: { color: '#334455', width: 2 } } })
    return [highlight, ink].map(element => target.getElementById(element.getId())?.getType())
  })
  expect(inserted).toEqual(['annotation', 'annotation'])
  await saveAndReopenPdf(page, viewport)
  const reopened = await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    const annotations = target.getAnnotationElements()
    const mark = annotations.find(item => item.getAnnotationType() === 'highlight')!
    const ink = annotations.find(item => item.getAnnotationType() === 'ink')!
    const originalOpacity = mark.getStyle().opacity
    mark.setStyle({ opacity: .25 })
    const applied = mark.getStyle().opacity
    pdf.undo()
    return { originalOpacity, applied, restored: mark.getStyle().opacity, point: ink.getInk()?.paths[0]?.[1],
      quad: mark.getMarkup()?.quadPoints?.[0]?.[0] }
  })
  expect(reopened.originalOpacity).toBeCloseTo(.5)
  expect(reopened.applied).toBeCloseTo(.25)
  expect(reopened.restored).toBeCloseTo(.5)
  expect(reopened.point?.[0]).toBeCloseTo(64)
  expect(reopened.point?.[1]).toBeCloseTo(145)
  expect(reopened.quad?.[0]).toBeCloseTo(36)
  expect(reopened.quad?.[1]).toBeCloseTo(60)
})

test('PDF frame cropping supports keyboard preview, cancellation, undo and native reopen', async ({ page }) => {
  await openSource(page)
  const source = await pngPdfFixture(page, 320, 160), workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '插入图片', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '插入 PDF 图片' })
  await dialog.locator('input[type=file]').setInputFiles({ name: 'frame.png', mimeType: 'image/png', buffer: source })
  await dialog.getByRole('button', { name: '插入图片', exact: true }).click()
  await expect(dialog).toBeHidden()
  await workbench.getByRole('tab', { name: '图片', exact: true }).click()
  const open = workbench.getByRole('button', { name: '裁剪图片', exact: true }).first()
  const editor = workbench.locator('[data-pdf-image-cropper]')
  const nw = editor.locator('[data-crop-handle=nw]')
  const first = (await firstPageImages(page))[0]!
  await open.click()
  await expect(nw).toBeEnabled()
  await nw.press('Shift+ArrowRight')
  await nw.press('Escape')
  await expect(editor).toBeHidden()
  expect((await firstPageImages(page))[0]!.bounds).toEqual(first.bounds)
  await open.click()
  await expect(nw).toBeEnabled()
  await nw.press('Shift+ArrowRight')
  await editor.getByRole('button', { name: /^完\s*成$/ }).click()
  await expect(editor).toBeHidden()
  const result = (await firstPageImages(page))[0]!
  expect(result.image!.crop[0]).toBeCloseTo(.1)
  expect(result.bounds[0]).toBeCloseTo(first.bounds[0] + (first.bounds[2] - first.bounds[0]) * .1)
  expect(result.bounds[2]).toBeCloseTo(first.bounds[2])
  await viewport.press('ControlOrMeta+z')
  await expect.poll(async () => (await firstPageImages(page))[0]?.bounds).toEqual(first.bounds)
  await viewport.press('ControlOrMeta+y')
  await expect.poll(async () => (await firstPageImages(page))[0]?.bounds).toEqual(result.bounds)
  await saveAndReopenPdf(page, viewport)
  const reopened = (await firstPageImages(page))[0]!
  expect(reopened.image!.crop[0]).toBeCloseTo(.1)
  expect(reopened.bounds[0]).toBeCloseTo(result.bounds[0])
})

test('PDF image manual placement remains an explicit canvas option', async ({ page }) => {
  await openSource(page)
  const source = await pngPdfFixture(page, 12, 8), workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ }), paper = viewport.locator(activePaperSelector)
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '插入图片', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '插入 PDF 图片' })
  await dialog.locator('input[type=file]').setInputFiles({ name: 'manual.png', mimeType: 'image/png', buffer: source })
  await dialog.locator('[aria-label="放置方式"]').getByRole('combobox').click()
  await page.locator('.ant-select-dropdown:visible').getByText('在页面上拖框放置', { exact: true }).click()
  await dialog.getByRole('button', { name: '放置图片', exact: true }).click()
  await expect(dialog).toBeHidden()
  expect(await firstPageImages(page)).toHaveLength(0)
  await dragPageRegion(page, paper, [.2, .42], [.55, .63])
  await expect.poll(async () => (await firstPageImages(page)).length).toBe(1)
  const image = (await firstPageImages(page))[0]!
  for (const [index, value] of [.2, .42, .55, .63].entries()) expect(image.bounds[index]).toBeCloseTo(value, 2)
  expect(image.image).toMatchObject({ width: 12, height: 8, crop: [0, 0, 1, 1] })
  await viewport.press('ControlOrMeta+z')
  expect(await firstPageImages(page)).toHaveLength(0)
})

test('PDF image default insertion keeps a refused request ready for retry', async ({ page }) => {
  await openSource(page)
  const source = await pngPdfFixture(page, 12, 8), workbench = page.locator('.pdf-workbench')
  const before = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, veto = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.unitId === pdf.getId() && event.id === 'pdf.command.add-image') event.cancel = true
    })
    Object.assign(window, { releaseImageVeto: () => veto.dispose() })
    return pdf.getRevision()
  })
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '插入图片', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '插入 PDF 图片' })
  await dialog.locator('input[type=file]').setInputFiles({ name: 'retry.png', mimeType: 'image/png', buffer: source })
  await dialog.getByRole('button', { name: '插入图片', exact: true }).click()
  await expect(dialog.getByRole('alert')).toContainText('图片命令未提交。')
  expect(await firstPageImages(page)).toHaveLength(0)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(before)
  await page.evaluate(() => (window as Window & { releaseImageVeto(): void }).releaseImageVeto())
  await dialog.getByRole('button', { name: '插入图片', exact: true }).click()
  await expect(dialog).toBeHidden()
  await expect.poll(async () => (await firstPageImages(page)).length).toBe(1)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(before + 1)
})

test('PDF large image insertion respects the rotated visible page and survives native reopening', async ({ page }) => {
  await openSource(page)
  const source = await pngPdfFixture(page, 800, 400), workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await workbench.getByRole('button', { name: '向右旋转', exact: true }).click()
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await workbench.getByRole('button', { name: '插入图片', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '插入 PDF 图片' })
  await dialog.locator('input[type=file]').setInputFiles({ name: 'large.png', mimeType: 'image/png', buffer: source })
  await dialog.getByRole('button', { name: '插入图片', exact: true }).click()
  await expect(dialog).toBeHidden()
  const image = (await firstPageImages(page))[0]!, frame = await visiblePdfPageFrame(page)
  const width = (image.bounds[2] - image.bounds[0]) * frame.width, height = (image.bounds[3] - image.bounds[1]) * frame.height
  expect(width / height).toBeCloseTo(2)
  expect(width / frame.width).toBeCloseTo(.6)
  expect(height / frame.height).toBeLessThanOrEqual(.6)
  expect(image.bounds[0] + image.bounds[2]).toBeCloseTo(1)
  expect(image.bounds[1] + image.bounds[3]).toBeCloseTo(1)
  await saveAndReopenPdf(page, viewport)
  const reopened = (await firstPageImages(page))[0]!
  expect(reopened.id).toBe(image.id)
  expect(reopened.image).toMatchObject({ width: 800, height: 400 })
  for (const [index, value] of image.bounds.entries()) expect(reopened.bounds[index]).toBeCloseTo(value)
})

function gifPdfImageFixture(): Buffer {
  // Two frames, including a transparent pixel. This is an actual GIF stream;
  // comparison uses the browser's default decode, as the fixed release does.
  const frame = (data: readonly number[]) => [33, 249, 4, 5, 10, 0, 1, 0, 44, 0, 0, 0, 0, 2, 0, 1, 0, 0, 2, 2, ...data, 0]
  return Buffer.from([...Buffer.from('GIF89a'), 2, 0, 1, 0, 128, 0, 0, 255, 0, 0, 0, 0, 255,
    ...frame([68, 10]), ...frame([12, 10]), 59])
}

function bmpPdfImageFixture(): Buffer {
  const bytes = Buffer.alloc(62)
  bytes.write('BM'); bytes.writeUInt32LE(bytes.length, 2); bytes.writeUInt32LE(54, 10); bytes.writeUInt32LE(40, 14)
  bytes.writeInt32LE(2, 18); bytes.writeInt32LE(1, 22); bytes.writeUInt16LE(1, 26); bytes.writeUInt16LE(24, 28)
  bytes.writeUInt32LE(8, 34); bytes.set([0, 0, 255, 255, 0, 0, 0, 0], 54)
  return bytes
}

async function signaturePdfImageFixture(page: Page, format: 'avif' | 'bmp' | 'gif' | 'jpeg' | 'png' | 'webp'): Promise<Buffer> {
  if (format === 'bmp') return bmpPdfImageFixture()
  if (format === 'gif') return gifPdfImageFixture()
  if (format === 'avif') return readFile(new URL('../fixtures/pdf-images/draw_points_idat.avif', import.meta.url))
  return Buffer.from(await page.evaluate(async format => {
    const canvas = new OffscreenCanvas(160, 60), context = canvas.getContext('2d')!
    try {
      context.fillStyle = '#111111'; context.fillRect(20, 15, 120, 5); context.fillRect(70, 20, 5, 30)
      const blob = await canvas.convertToBlob({ type: 'image/' + format, quality: 1 })
      if (blob.type !== 'image/' + format) throw new Error('Expected the requested browser image encoder')
      return Array.from(new Uint8Array(await blob.arrayBuffer()))
    } finally { canvas.width = 0; canvas.height = 0 }
  }, format))
}

for (const format of ['avif', 'bmp', 'gif', 'jpeg', 'png', 'webp'] as const) {
  test(`PDF ${format} signature previews the original source and writes once through native history and reopening`, async ({ page }, testInfo) => {
    await openSource(page, singlePagePdfFixture('Image signature source'))
    const bytes = await signaturePdfImageFixture(page, format), workbench = page.locator('.pdf-workbench')
    const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
    const revision = await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())
    await workbench.getByRole('tab', { name: '批注', exact: true }).click()
    await workbench.getByRole('button', { name: '插入签名', exact: true }).click()
    const dialog = page.getByRole('dialog', { name: '插入签名' })
    await dialog.getByText('图片', { exact: true }).click()
    await dialog.locator('input[type=file]').setInputFiles({ name: 'signature-source.dat', mimeType: 'application/octet-stream', buffer: bytes })
    await expect(dialog.getByText('signature-source.dat', { exact: true })).toBeVisible()
    expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(revision)
    expect(await firstPageImages(page)).toHaveLength(0)
    await dialog.getByRole('button', { name: '应用签名', exact: true }).click()
    await expect(dialog).toBeHidden()
    await expect(viewport).toBeFocused()
    const original = (await firstPageImages(page))[0]!
    expect(original.image?.visualSignature).toBe('image')
    const asset = await evaluateWorkbench(page, async ({ officeAPI }) => {
      const asset = officeAPI.getActivePdf()!.save().imageAssets![0]!
      return { format: asset.format, bytes: Array.from(new Uint8Array(await asset.blob.arrayBuffer())) }
    })
    expect(asset).toEqual({ format, bytes: Array.from(bytes) })
    expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(revision + 1)
    await viewport.press('ControlOrMeta+z')
    await expect.poll(() => firstPageImages(page)).toHaveLength(0)
    await viewport.press('ControlOrMeta+y')
    await expect.poll(async () => (await firstPageImages(page))[0]?.id).toBe(original.id)
    await saveAndReopenPdf(page, viewport, testInfo.outputPath(`pdf-signature-${format}.pdf`))
    const reopened = (await firstPageImages(page))[0]!
    expect(reopened).toMatchObject({ id: original.id, image: { width: original.image!.width, height: original.image!.height, visualSignature: 'image' } })
    for (const [index, value] of original.bounds.entries()) expect(reopened.bounds[index]).toBeCloseTo(value)
  })
}

test('PDF signature invalid and over-budget sources retain the dialog without writing content', async ({ page }) => {
  await openSource(page, singlePagePdfFixture('Signature validation'))
  const workbench = page.locator('.pdf-workbench')
  await workbench.getByRole('tab', { name: '批注', exact: true }).click()
  await workbench.getByRole('button', { name: '插入签名', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '插入签名' }), apply = dialog.getByRole('button', { name: '应用签名', exact: true })
  await dialog.getByText('图片', { exact: true }).click()
  const source = dialog.locator('input[type=file]')
  await source.setInputFiles({ name: 'unrecognized.png', mimeType: 'image/png', buffer: Buffer.from('unrecognized image') })
  await expect(dialog.getByRole('alert')).toContainText('AVIF、BMP、GIF、JPEG、PNG 或 WebP')
  await expect(apply).toBeDisabled()
  await source.setInputFiles({ name: 'too-large.png', mimeType: 'image/png', buffer: Buffer.alloc(8 * 1024 * 1024 + 1) })
  await expect(dialog.getByRole('alert')).toContainText('8 MiB')
  await expect(apply).toBeDisabled()
  expect(await firstPageImages(page)).toHaveLength(0)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.canUndo())).toBe(false)
  await source.setInputFiles({ name: 'valid-signature.png', mimeType: 'image/png', buffer: await pngPdfFixture(page, 160, 60) })
  await expect(dialog.getByText('valid-signature.png', { exact: true })).toBeVisible()
  await expect(dialog.getByRole('alert')).toHaveCount(0)
  await expect(apply).toBeEnabled()
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(dialog).toBeHidden()
  expect(await firstPageImages(page)).toHaveLength(0)
})

test('PDF typed signatures keep the shared plugin catalog, localized choices and selected font after release', async ({ page }) => {
  await openSource(page, singlePagePdfFixture('Signature font catalog'))
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const registration = officeAPI.addFonts([{ name: 'PDF Signature Font', label: '签署插件字体' },
      { name: 'Unused Signature Font', label: '未选签署字体' }])
    Object.assign(window, { releaseSignatureFonts: () => registration.dispose() })
  })
  const workbench = page.locator('.pdf-workbench')
  await workbench.getByRole('tab', { name: '批注', exact: true }).click()
  await workbench.getByRole('button', { name: '插入签名', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '插入签名' }), font = dialog.getByRole('combobox', { name: '字体', exact: true })
  await dialog.getByRole('textbox', { name: '签名文字', exact: true }).fill('Signature catalog')
  await font.click()
  await font.fill('PDF Signature Font')
  const choices = page.locator('.ant-select-dropdown:visible')
  await choices.getByText('签署插件字体', { exact: true }).click()
  await page.evaluate(() => (window as Window & { releaseSignatureFonts(): void }).releaseSignatureFonts())
  await font.click()
  await font.fill('Signature Font')
  await expect(choices.getByRole('option', { name: 'PDF Signature Font', exact: true })).toHaveAttribute('aria-selected', 'true')
  await expect(choices.locator('.ant-select-item-option-content')).toHaveText(['PDF Signature Font'])
  await expect(choices.getByText('未选签署字体', { exact: true })).toHaveCount(0)
  await font.press('Escape')
  expect(await firstPageImages(page)).toHaveLength(0)
  await dialog.getByRole('button', { name: '应用签名', exact: true }).click()
  await expect(dialog).toBeHidden()
  expect((await firstPageImages(page))[0]?.image?.visualSignature).toBe('typed')
})

for (const format of ['bmp', 'gif', 'webp', 'avif'] as const) {
  test(`PDF ${format} media retains its source, alpha and decoded pixels through native saving and reopening`, async ({ page }) => {
    await openSource(page)
    const bytes = format === 'bmp' ? bmpPdfImageFixture() : format === 'gif' ? gifPdfImageFixture()
      : format === 'avif' ? await readFile(new URL('../fixtures/pdf-images/draw_points_idat.avif', import.meta.url))
        : Buffer.from(await page.evaluate(async () => {
          const canvas = new OffscreenCanvas(12, 8), context = canvas.getContext('2d')!
          try {
            context.fillStyle = '#ff0000'; context.fillRect(0, 0, 6, 8)
            context.fillStyle = '#0000ff80'; context.fillRect(6, 0, 3, 8)
            const blob = await canvas.convertToBlob({ type: 'image/webp', quality: 1 })
            if (blob.type !== 'image/webp') throw new Error('Expected the browser WebP encoder')
            return Array.from(new Uint8Array(await blob.arrayBuffer()))
          } finally { canvas.width = 0; canvas.height = 0 }
        }))
    const workbench = page.locator('.pdf-workbench')
    await workbench.getByRole('tab', { name: '插入', exact: true }).click()
    await workbench.getByRole('button', { name: '插入图片', exact: true }).click()
    const dialog = page.getByRole('dialog', { name: '插入 PDF 图片' })
    await dialog.locator('input[type=file]').setInputFiles({ name: `sample.${format}`, mimeType: `image/${format}`, buffer: bytes })
    await dialog.getByRole('button', { name: '插入图片', exact: true }).click()
    await expect(dialog).toBeHidden()
    const result = await evaluateWorkbench(page, async ({ officeAPI }, { format, bytes }) => {
      const pdf = officeAPI.getActivePdf()!, page = pdf.getPageByIndex(0)!, object = page.getContentObjects().find(item => item.kind === 'image')!
      const asset = pdf.save().imageAssets![0]!, metrics: Array<{ normalizedImages?: number }> = []
      const source = new Blob([new Uint8Array(bytes)], { type: `image/${format}` })
      const pixels = async (image: Blob) => {
        const bitmap = await createImageBitmap(image), canvas = new OffscreenCanvas(bitmap.width, bitmap.height)
        try {
          const context = canvas.getContext('2d')!
          context.drawImage(bitmap, 0, 0)
          return { width: bitmap.width, height: bitmap.height, pixels: Array.from(context.getImageData(0, 0, bitmap.width, bitmap.height).data) }
        } finally { bitmap.close(); canvas.width = 0; canvas.height = 0 }
      }
      const expected = await pixels(source), raw = Array.from(new Uint8Array(await asset.blob.arrayBuffer()))
      const snapshot = await officeAPI.createPdf({ ...pdf.save(), id: 'pdf-image-snapshot-' + format }), snapshotAsset = snapshot.save().imageAssets![0]!
      const file = await pdf.exportPdf({ onMetrics: value => { if (value.imagePreparation) metrics.push(value.imagePreparation) } })
      const reopened = await officeAPI.openPdf(file), restored = reopened.getPageByIndex(0)!.getContentObjects().find(item => item.id === object.id)!
      const copied = await reopened.getPageByIndex(0)!.copyContentObject(restored.id)
      if (!copied?.image) throw new Error('Expected the embedded native image and alpha mask')
      return { format: asset.format, raw, expected, original: { id: object.id, bounds: object.bounds, image: object.image },
        snapshot: { format: snapshotAsset.format, bytes: Array.from(new Uint8Array(await snapshotAsset.blob.arrayBuffer())) },
        restored: { id: restored.id, bounds: restored.bounds, image: restored.image },
        actual: await pixels(copied.image), metrics }
    }, { format, bytes: Array.from(bytes) })
    expect(result.format).toBe(format)
    expect(result.raw).toEqual(Array.from(bytes))
    expect(result.snapshot).toEqual({ format, bytes: Array.from(bytes) })
    expect(result.restored.id).toBe(result.original.id)
    expect(result.restored.image).toMatchObject({ width: result.expected.width, height: result.expected.height })
    for (const [index, value] of result.original.bounds.entries()) expect(result.restored.bounds[index]).toBeCloseTo(value)
    expect(result.actual).toEqual(result.expected)
    expect(result.metrics.some(value => value.normalizedImages === 1)).toBe(true)
  })
}

function pdfSanitizeState(page: Page) {
  return evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return { title: pdf.getInformation().source?.title ?? null, fields: pdf.getFormFields().map(field => field.name), revision: pdf.getRevision() }
  })
}

test('PDF cleanup downloads a copy with selected metadata and forms removed and leaves the open unit intact', async ({ page }) => {
  await openSource(page, formPdfFixture())
  const before = await pdfSanitizeState(page)
  expect(before.title).toBe('AcroForm sample')
  expect(before.fields).toContain('Name')
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await openPdfToolTab(workbench, '文件')
  await workbench.getByRole('button', { name: '清理 PDF 副本' }).click()
  const dialog = page.getByRole('dialog', { name: '清理 PDF 副本' })
  const confirm = dialog.getByRole('button', { name: '清理并下载' })
  await expect(confirm).toBeDisabled()
  const crop = dialog.getByRole('checkbox', { name: '页面裁剪框外的正文' })
  const layers = dialog.getByRole('checkbox', { name: '默认隐藏的图层' })
  await expect(crop).not.toBeChecked()
  await expect(layers).not.toBeChecked()
  await crop.check()
  await expect(dialog.getByText(/边缘文字可能整字移除/)).toBeVisible()
  await expect(confirm).toBeEnabled()
  await crop.uncheck()
  await layers.check()
  await expect(dialog.getByText(/动态显隐/)).toBeVisible()
  await dialog.getByRole('checkbox', { name: '文档元数据' }).check()
  await dialog.getByRole('checkbox', { name: '表单字段' }).check()
  const downloading = page.waitForEvent('download')
  await confirm.click()
  const file = await downloading
  await expect(dialog).toBeHidden()
  await expect(viewport).toBeFocused()
  expect(await pdfSanitizeState(page)).toEqual(before)
  const path = await file.path()
  if (!path) throw new Error('Expected a sanitized native PDF file')
  await page.locator('.file-picker-host input[type=file]').setInputFiles({ name: file.suggestedFilename(), mimeType: 'application/pdf', buffer: await readFile(path) })
  await expect.poll(() => pdfSanitizeState(page)).toMatchObject({ title: null, fields: [] })
  await expect.poll(() => pdfPagesText(page)).toEqual(['Personal details', 'Location and read-only values'])
})

function nativeImageCropFixture(conflict = false) {
  const draw = 'q 60 40 80 80 re W n 160 0 0 80 20 40 cm /Im Do Q'
  const content = draw + (conflict ? ' q 160 0 0 80 20 40 cm /Im Do Q' : ' q 21 20 2 2 re W n 4 0 0 2 20 20 cm /Im Do Q')
  const image = (samples: number[], extra = '') => `<< /Type /XObject /Subtype /Image /Width 4 /Height 2 /ColorSpace /DeviceGray /BitsPerComponent 8 ${extra} /Length 8 >>\nstream\n${String.fromCharCode(...samples)}\nendstream`
  return encodedPdf([
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Count 1 /Kids [3 0 R] >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 160] /Resources << /XObject << /Im 5 0 R >> >> /Contents 4 0 R >>',
    `<< /Length ${content.length} >>\nstream\n${content}\nendstream`,
    image([91, 82, 73, 64, 55, 46, 37, 28], '/SMask 6 0 R'),
    image([13, 225, 237, 49, 51, 163, 175, 87]),
  ])
}

test('PDF cleanup scrubs clipped native image and mask samples and preserves visible pixels after reopening', async ({ page }) => {
  await openSource(page, nativeImageCropFixture())
  const sample = () => evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    const { pixels, width } = await pdf.getPageByIndex(0)!.render({ dpi: 72 })
    const read = (xs: number[], ys: number[]) => ys.flatMap(y => xs.map(x => pixels[(y * width + x) * 4]!))
    return { id: pdf.getId(), native: read([21, 22], [138, 139]), enlarged: read([80, 120], [60, 100]) }
  })
  const before = await pdfSanitizeState(page), original = await sample()
  expect(original.native.every(value => value < 255)).toBe(true)
  expect(original.enlarged.every(value => value < 255)).toBe(true)
  const workbench = page.locator('.pdf-workbench')
  await openPdfToolTab(workbench, '文件')
  await workbench.getByRole('button', { name: '清理 PDF 副本' }).click()
  const dialog = page.getByRole('dialog', { name: '清理 PDF 副本' })
  const native = dialog.getByRole('checkbox', { name: '原生页面图片矩形裁剪框外的像素' })
  await expect(native).not.toBeChecked()
  await native.check()
  await expect(dialog.getByRole('checkbox', { name: '可编辑图片裁剪框外的像素' })).not.toBeChecked()
  await expect(dialog.getByText(/放大时裁剪边缘的颜色可能变化.*共享冲突/)).toBeVisible()
  const downloading = page.waitForEvent('download')
  await dialog.getByRole('button', { name: '清理并下载' }).click()
  const file = await downloading
  await expect(dialog).toBeHidden()
  expect(await pdfSanitizeState(page)).toEqual(before)
  const buffer = await readFile((await file.path())!)
  const text = buffer.toString('latin1')
  const streams = [...text.matchAll(/<<([^<>]*\/Subtype\s*\/Image\b[^<>]*)>>\s*stream\r?\n/g)]
  expect(streams).toHaveLength(2)
  const samples = streams.map(match => {
    const length = Number(/\/Length\s+(\d+)/.exec(match[1]!)?.[1])
    const start = match.index! + match[0].length
    return Array.from(inflateSync(buffer.subarray(start, start + length), { maxOutputLength: 8 }))
  })
  expect(samples).toContainEqual([0, 82, 73, 0, 0, 46, 37, 0])
  expect(samples).toContainEqual([0, 225, 237, 0, 0, 163, 175, 0])
  await page.locator('.file-picker-host input[type=file]').setInputFiles({ name: file.suggestedFilename(), mimeType: 'application/pdf', buffer })
  await expect.poll(() => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()?.getId())).not.toBe(original.id)
  const reopened = await sample()
  expect(reopened.native).toEqual(original.native)
  // pdf_oxide samples the discarded neighbours when upscaling 40x. Keep
  // the measured values for both renders separate from the exact 1:1 test.
  expect(original.enlarged).toEqual([109, 96, 124, 110])
  expect(reopened.enlarged).toEqual([110, 98, 126, 114])
})

test('PDF cleanup rejects a conflicting second use of a cropped image without downloading a partial copy', async ({ page }) => {
  await openSource(page, nativeImageCropFixture(true))
  const before = await pdfSanitizeState(page), downloads: Download[] = []
  page.on('download', file => downloads.push(file))
  const workbench = page.locator('.pdf-workbench')
  await openPdfToolTab(workbench, '文件')
  await workbench.getByRole('button', { name: '清理 PDF 副本' }).click()
  const dialog = page.getByRole('dialog', { name: '清理 PDF 副本' })
  await dialog.getByRole('checkbox', { name: '原生页面图片矩形裁剪框外的像素' }).check()
  await dialog.getByRole('button', { name: '清理并下载' }).click()
  await expect(dialog.locator('.ant-alert-error')).toBeVisible()
  await dialog.press('Escape')
  await expect(dialog).toBeHidden()
  expect(await pdfSanitizeState(page)).toEqual(before)
  expect(downloads).toHaveLength(0)
})

test('PDF cleanup permission loss closes its dialog', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  await openPdfToolTab(workbench, '文件')
  const clean = workbench.getByRole('button', { name: '清理 PDF 副本' })
  await clean.click()
  const dialog = page.getByRole('dialog', { name: '清理 PDF 副本' })
  await dialog.getByRole('checkbox', { name: '批注' }).check()
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    officeAPI.registerPdfPermissionProvider(pdf.getId(), ({ action }) => action !== 'export')
  })
  await expect(dialog).toBeHidden()
  await expect(clean).toBeDisabled()
  expect((await pdfSanitizeState(page)).title).toBe('Workbench fixture')
})

function visiblePdfPageFrame(page: Page) {
  return evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, page = pdf.getPages()[0]!
    const { width, height, rotation } = page
    return { width: rotation % 180 === 0 ? width : height, height: rotation % 180 === 0 ? height : width, rotation }
  })
}

test('delayed page tool dismissal does not blur a newly focused page input', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench'), number = workbench.getByRole('spinbutton', { name: '跳转页码' })
  for (const [command, title] of [['pdf.ui.crop-page', '裁剪页面'], ['pdf.ui.extract-pages', '提取 PDF 页面']]) {
    expect(await evaluateWorkbench(page, ({ officeAPI, studio }, id) => studio.executeCommandSync(id, { unitId: officeAPI.getActivePdf()!.getId() }), command)).toBe(true)
    const dialog = page.getByRole('dialog', { name: title, exact: true })
    await expect(dialog).toBeVisible()
    await dialog.press('Escape')
    await number.focus()
    await expect(dialog).toBeHidden()
    await expect(number).toBeFocused()
  }
})

test('PDF crop and paper resize use rotated page coordinates and reopen through native history', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await workbench.getByRole('button', { name: '向右旋转' }).click()
  await workbench.getByRole('button', { name: '裁剪页面', exact: true }).click()
  const crop = page.getByRole('dialog', { name: '裁剪页面' })
  await expect(crop.getByRole('region', { name: '裁剪预览' }).locator('canvas')).toBeVisible()
  await crop.getByRole('spinbutton', { name: '左边裁剪' }).fill('10')
  await crop.getByRole('spinbutton', { name: '右边裁剪' }).fill('20')
  await crop.getByRole('spinbutton', { name: '上边裁剪' }).fill('10')
  const left = crop.getByRole('spinbutton', { name: '左边裁剪' })
  await left.dispatchEvent('compositionstart')
  await expect(crop.getByRole('button', { name: '应用设置' })).toBeDisabled()
  await left.press('Escape')
  await expect(crop).toBeVisible()
  await left.dispatchEvent('compositionend')
  await expect(crop.getByRole('button', { name: '应用设置' })).toBeEnabled()
  const beforeCrop = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!
    const listener = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.unitId === pdf.getId() && event.id === 'pdf.command.change-page-frame') event.cancel = true
    })
    Object.assign(window, { releaseFrameEdit: () => listener.dispose() })
    return pdf.getRevision()
  })
  await crop.getByRole('button', { name: '应用设置' }).click()
  await expect(crop.getByText('页面设置未更改。')).toBeVisible()
  await expect(crop.getByRole('spinbutton', { name: '左边裁剪' })).toHaveValue('10')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(beforeCrop)
  await page.evaluate(() => (window as Window & { releaseFrameEdit(): void }).releaseFrameEdit())
  await crop.getByRole('button', { name: '应用设置' }).click()
  await expect(crop).toBeHidden()
  await expect(viewport).toBeFocused()
  const cropped = await visiblePdfPageFrame(page)
  expect(cropped.width).toBeCloseTo(224)
  expect(cropped.height).toBeCloseTo(216)
  expect(cropped.rotation).toBe(90)
  await workbench.getByLabel('页面缩略图').getByRole('button', { name: '第 1 页', exact: true }).click({ button: 'right' })
  await page.getByRole('menuitem', { name: '页面尺寸', exact: true }).click()
  const paper = page.getByRole('dialog', { name: '页面尺寸' })
  await paper.getByRole('spinbutton', { name: '页面宽度' }).fill('400')
  await paper.getByRole('spinbutton', { name: '页面高度' }).fill('420')
  await paper.getByRole('button', { name: '应用设置' }).click()
  await expect(paper).toBeHidden()
  const resized = { width: 400, height: 420, rotation: 90 }
  await expect.poll(() => visiblePdfPageFrame(page)).toEqual(resized)
  await viewport.press('ControlOrMeta+z')
  expect(await visiblePdfPageFrame(page)).toEqual(cropped)
  await viewport.press('ControlOrMeta+y')
  expect(await visiblePdfPageFrame(page)).toEqual(resized)
  await saveAndReopenPdf(page, viewport)
  await expect.poll(() => visiblePdfPageFrame(page)).toEqual(resized)
})

test('PDF document properties edit title and clear author through native history and file reopening', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await openPdfToolTab(workbench, '文件')
  await workbench.getByRole('button', { name: '文档信息', exact: true }).click()
  const info = page.getByRole('dialog', { name: '文档信息' })
  await expect(info.getByText('Workbench fixture', { exact: true })).toBeVisible()
  await info.getByRole('button', { name: '编辑属性' }).click()
  const title = info.getByRole('textbox', { name: '标题', exact: true })
  await expect(title).toBeFocused()
  await title.fill('Edited native title')
  await info.getByRole('textbox', { name: '作者', exact: true }).fill('')
  const metadataRevision = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!
    const listener = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id === 'pdf.command.update-metadata' && event.unitId === pdf.getId()) event.cancel = true
    })
    Object.assign(window, { allowMetadata: () => listener.dispose() })
    return pdf.getRevision()
  })
  await info.getByRole('button', { name: '应用属性' }).click()
  await expect(info.getByText('文档属性未更改。')).toBeVisible()
  await expect(title).toHaveValue('Edited native title')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(metadataRevision)
  await page.evaluate(() => (window as Window & { allowMetadata(): void }).allowMetadata())

  await info.getByRole('button', { name: '应用属性' }).click()
  await expect(info.getByText('Edited native title', { exact: true })).toBeVisible()
  await expect(info.getByText('Office Studio', { exact: true })).toBeHidden()
  await page.keyboard.press('Escape')
  await expect(viewport).toBeFocused()
  await viewport.press('ControlOrMeta+z')
  expect((await pdfSanitizeState(page)).title).toBe('Workbench fixture')
  await viewport.press('ControlOrMeta+y')
  expect((await pdfSanitizeState(page)).title).toBe('Edited native title')
  await saveAndReopenPdf(page, viewport)
  await expect.poll(async () => (await pdfSanitizeState(page)).title).toBe('Edited native title')
})

function authoredRadioWidgets(page: Page) {
  return evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return pdf.getFormFields().flatMap(field => field.name === 'Delivery' ? [{ id: field.designId,
      page: pdf.getPages().findIndex(page => page.id === field.pageId), state: field.onValue, value: field.value }] : [])
  })
}

test('PDF form design links repeated radio states across pages only by explicit request', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  const paper = viewport.locator(activePaperSelector)
  await openPdfToolTab(workbench, '表单')
  await workbench.getByRole('button', { name: '添加单选组' }).click()
  await dragPageRegion(page, paper, [.25, .55], [.34, .64])
  const dialog = page.getByRole('dialog', { name: '添加单选组' })
  await dialog.getByRole('textbox', { name: '字段名' }).fill('Delivery')
  await dialog.getByRole('textbox', { name: '显示名称' }).fill('Delivery method')
  await dialog.getByRole('button', { name: '添加单选项' }).click()
  await expect(dialog).toBeHidden()
  await workbench.getByLabel('页面缩略图').getByRole('button', { name: '第 2 页', exact: true }).click()
  await dragPageRegion(page, paper, [.25, .55], [.34, .64])
  await expect(dialog.getByRole('textbox', { name: '字段名' })).toHaveValue('Delivery')
  await dialog.getByRole('textbox', { name: '选项 1 选中状态' }).fill('Express')
  await dialog.getByRole('textbox', { name: '选项 2 选中状态' }).fill('Express')
  await dialog.getByRole('button', { name: '创建字段' }).click()
  await expect(dialog.getByRole('alert')).toContainText('同值联动')
  await dialog.getByRole('checkbox', { name: '同值联动' }).check()
  await dialog.getByRole('combobox', { name: '默认项' }).click()
  await page.getByRole('option', { name: 'Express' }).click()
  await dialog.getByRole('button', { name: '创建字段' }).click()
  await expect(dialog).toBeHidden()
  await saveAndReopenPdf(page, viewport)
  await expect.poll(() => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getFormFields()
    .filter(field => field.name === 'Delivery').map(field => [field.radiosInUnison, field.onValue, field.value])))
    .toEqual(Array.from({ length: 2 }, () => [true, 'Express', { kind: 'button', name: 'Express' }]))
})

test('PDF form design places one radio group across pages, shares its default and restores native deletion through undo', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  const paper = viewport.locator(activePaperSelector)
  await openPdfToolTab(workbench, '表单')
  await workbench.getByRole('button', { name: '添加单选组' }).click()
  await dragPageRegion(page, paper, [.25, .55], [.34, .64])
  const dialog = page.getByRole('dialog', { name: '添加单选组' })
  await dialog.getByRole('textbox', { name: '字段名' }).fill('Delivery')
  await dialog.getByRole('textbox', { name: '显示名称' }).fill('Delivery method')
  await dialog.getByRole('button', { name: '添加单选项' }).click()
  await expect(dialog).toBeHidden()
  await workbench.getByLabel('页面缩略图').getByRole('button', { name: '第 2 页', exact: true }).click()
  await dragPageRegion(page, paper, [.25, .55], [.34, .64])
  await expect(dialog.getByRole('textbox', { name: '字段名' })).toHaveValue('Delivery')
  await dialog.getByRole('combobox', { name: '默认项' }).click()
  await page.getByRole('option', { name: 'Option2' }).click()
  await dialog.getByRole('button', { name: '创建字段' }).click()
  await expect(dialog).toBeHidden()
  const widgets = await authoredRadioWidgets(page)
  expect(widgets).toHaveLength(2)
  expect(widgets[0]?.id).toBeTruthy()
  expect(widgets.map(field => [field.page, field.state, field.value])).toEqual([
    [0, 'Option1', { kind: 'button', name: 'Option2' }], [1, 'Option2', { kind: 'button', name: 'Option2' }],
  ])
  await workbench.getByRole('button', { name: '删除设计字段' }).click()
  await expect.poll(() => authoredRadioWidgets(page)).toEqual([])
  await viewport.press('ControlOrMeta+z')
  await expect.poll(() => authoredRadioWidgets(page)).toEqual(widgets)
  await saveAndReopenPdf(page, viewport)
  await expect.poll(() => authoredRadioWidgets(page)).toEqual(widgets)
})

test('PDF form design saves a character-comb field and validates its filled value through reopening', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  const paper = viewport.locator(activePaperSelector)
  await openPdfToolTab(workbench, '表单')
  await workbench.getByRole('button', { name: '添加文本字段' }).click()
  await dragPageRegion(page, paper, [.25, .55], [.64, .64])
  const dialog = page.getByRole('dialog', { name: '添加文本字段' })
  await dialog.getByRole('textbox', { name: '字段名' }).fill('Postal code')
  await dialog.getByRole('textbox', { name: '导出映射名' }).fill('address.zip')
  await dialog.getByRole('combobox', { name: '控件逆时针旋转' }).click()
  await page.getByRole('option', { name: '180°', exact: true }).click()
  await dialog.getByRole('combobox', { name: '文本对齐' }).click()
  await page.getByRole('option', { name: '右对齐', exact: true }).click()
  await dialog.getByRole('checkbox', { name: '禁用拼写检查' }).check()
  await dialog.getByRole('checkbox', { name: '按字符分格' }).check()
  await dialog.getByRole('button', { name: '创建字段' }).click()
  await expect(dialog.getByRole('alert')).toContainText('需要设置最大字符数')
  await dialog.getByRole('spinbutton', { name: '最大字符数' }).fill('5')
  await dialog.getByRole('textbox', { name: '默认值' }).fill('123')
  await dialog.getByRole('button', { name: '创建字段' }).click()
  await expect(dialog).toBeHidden()
  await workbench.getByRole('button', { name: '开始填写' }).click()
  const field = viewport.getByRole('textbox', { name: 'Postal code' })
  await expect(field).toHaveValue('123')
  await expect(field).toHaveAttribute('spellcheck', 'false')
  await field.fill('45678')
  await field.press('Enter')
  await expect.poll(async () => (await fieldValues(page))['Postal code']).toEqual({ kind: 'text', text: '45678' })
  await saveAndReopenPdf(page, viewport)
  await expect.poll(() => evaluateWorkbench(page, ({ officeAPI }) => {
    const value = officeAPI.getActivePdf()!.getFormFields().find(field => field.name === 'Postal code')
    return value && { maxLength: value.maxLength, comb: value.comb, doNotSpellCheck: value.doNotSpellCheck, value: value.value,
      widgetRotation: value.widgetRotation, quadding: value.quadding, mappingName: value.mappingName }
  })).toEqual({ maxLength: 5, comb: true, doNotSpellCheck: true, widgetRotation: 180, quadding: 2, mappingName: 'address.zip', value: { kind: 'text', text: '45678' } })
})

test('PDF format downloads honor page scope, image dimensions and copy permission', async ({ page }, testInfo) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const toolbar = workbench.getByRole('region', { name: 'PDF 功能区' })
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await openPdfToolTab(toolbar, '文件')
  const open = toolbar.getByRole('button', { name: '下载内容', exact: true })
  const dialog = page.getByRole('dialog', { name: '下载 PDF 内容' })
  const confirm = dialog.getByRole('button', { name: '导出并下载' })
  const downloadedBytes = async (artifactName?: string) => {
    const downloading = page.waitForEvent('download')
    await confirm.click()
    const download = await downloading, path = await download.path()
    if (!path) throw new Error('Expected an exported file')
    if (artifactName) await download.saveAs(testInfo.outputPath(artifactName))
    await expect(dialog).toBeHidden()
    await expect(viewport).toBeFocused()
    return { name: download.suggestedFilename(), bytes: await readFile(path) }
  }
  await open.click()
  await dialog.getByRole('combobox', { name: '页码范围' }).click()
  await page.getByRole('option', { name: '指定页码' }).click()
  await dialog.getByRole('textbox', { name: '下载页码' }).fill('2')
  const text = await downloadedBytes()
  expect(text.name).toMatch(/\.txt$/)
  expect(text.bytes.toString('utf8').trim()).toBe('alphabet Alpha')

  await open.click()
  await dialog.getByRole('combobox', { name: '文件格式' }).click()
  await page.getByRole('option', { name: 'RTF' }).click()
  await expect(dialog.getByRole('spinbutton', { name: '图片分辨率' })).toBeHidden()
  await dialog.getByRole('combobox', { name: '页码范围' }).click()
  await page.getByRole('option', { name: '指定页码' }).click()
  await dialog.getByRole('textbox', { name: '下载页码' }).fill('2')
  const rtf = await downloadedBytes('pdf-range-export.rtf')
  expect(rtf.name).toMatch(/\.rtf$/)
  const richText = rtf.bytes.toString('ascii')
  expect(richText.startsWith('{\\rtf')).toBe(true)
  expect(richText).toContain('alphabet Alpha')
  expect(richText).not.toContain('Alpha alpha')

  await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    officeAPI.registerPdfPermissionProvider(pdf.getId(), ({ action }) => action !== 'copy')
  })
  await open.click()
  await dialog.getByRole('combobox', { name: '文件格式' }).click()
  await expect(page.getByRole('option', { name: 'TXT' })).toBeDisabled()
  await expect(page.getByRole('option', { name: 'RTF' })).toBeDisabled()
  await page.getByRole('option', { name: 'PNG' }).click()
  await dialog.getByRole('combobox', { name: '页码范围' }).click()
  await page.getByRole('option', { name: '当前页' }).click()
  await dialog.getByRole('spinbutton', { name: '图片分辨率' }).fill('72')
  const png = await downloadedBytes()
  expect(png.name).toMatch(/\.png$/)
  expect([png.bytes.readUInt32BE(0), png.bytes.readUInt32BE(16), png.bytes.readUInt32BE(20)]).toEqual([0x89504e47, 240, 320])

  await open.click()
  await dialog.getByRole('combobox', { name: '文件格式' }).click()
  await page.getByRole('option', { name: 'JPG' }).click()
  await dialog.getByRole('spinbutton', { name: '图片分辨率' }).fill('72')
  await dialog.getByRole('spinbutton', { name: 'JPG 质量' }).fill('80')
  const archive = await downloadedBytes()
  expect(archive.name).toMatch(/\.zip$/)
  expect(archive.bytes.readUInt32LE(0)).toBe(0x04034b50)
  expect(archive.bytes.includes(Buffer.from('page-1.jpg'))).toBe(true)
  expect(archive.bytes.includes(Buffer.from('page-2.jpg'))).toBe(true)
})

test('PDF DOCX download reopens the chosen page as text and follows copy permission', async ({ page }, testInfo) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const toolbar = workbench.getByRole('region', { name: 'PDF 功能区' })
  await openPdfToolTab(toolbar, '文件')
  const open = toolbar.getByRole('button', { name: '下载内容', exact: true })
  const dialog = page.getByRole('dialog', { name: '下载 PDF 内容' })
  const format = dialog.getByRole('combobox', { name: '文件格式' })
  const docx = page.getByRole('option', { name: 'DOCX', exact: true })
  await open.click()
  await format.click()
  await docx.click()
  await expect(dialog.getByRole('spinbutton', { name: '图片分辨率' })).toBeHidden()
  await dialog.getByRole('combobox', { name: '页码范围' }).click()
  await page.getByRole('option', { name: '指定页码' }).click()
  await dialog.getByRole('textbox', { name: '下载页码' }).fill('2')
  const downloading = page.waitForEvent('download')
  await dialog.getByRole('button', { name: '导出并下载' }).click()
  const download = await downloading
  expect(download.suggestedFilename()).toMatch(/\.docx$/i)
  const path = testInfo.outputPath('pdf-range-export.docx')
  await download.saveAs(path)
  const bytes = await readFile(path)
  expect(bytes.subarray(0, 4).toString('hex')).toBe('504b0304')
  await expect(dialog).toBeHidden()

  const previousDoc = await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    officeAPI.registerPdfPermissionProvider(pdf.getId(), ({ action }) => action !== 'copy')
    return officeAPI.getActiveDocument()?.id
  })
  await open.click()
  await format.click()
  await expect(docx).toBeDisabled()
  await page.getByRole('option', { name: 'PNG', exact: true }).click()
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(dialog).toBeHidden()

  await page.locator('.file-picker-host input[type=file]').setInputFiles({ name: download.suggestedFilename(),
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: bytes })
  await expect(page.locator('.document-workbench')).toBeVisible()
  await expect.poll(() => evaluateWorkbench(page, ({ officeAPI }) => {
    const document = officeAPI.getActiveDocument()
    return { id: document?.id, text: document?.getText().trim() }
  })).toEqual({ id: expect.any(String), text: 'alphabet Alpha' })
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()?.id)).not.toBe(previousDoc)
})

test('PDF/A-2b download writes the selected archival page and reopens its paper size', async ({ page }, testInfo) => {
  await openSource(page)
  const toolbar = page.getByRole('region', { name: 'PDF 功能区' })
  await openPdfToolTab(toolbar, '文件')
  await toolbar.getByRole('button', { name: '下载内容', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '下载 PDF 内容' })
  await dialog.getByRole('combobox', { name: '文件格式' }).click()
  await page.getByRole('option', { name: 'PDF/A-2b', exact: true }).click()
  await dialog.getByRole('combobox', { name: '页码范围' }).click()
  await page.getByRole('option', { name: '指定页码' }).click()
  await dialog.getByRole('textbox', { name: '下载页码' }).fill('2')
  await dialog.getByRole('spinbutton', { name: '图片分辨率' }).fill('72')
  await dialog.getByRole('checkbox', { name: '归档批注和标记的外观' }).uncheck()
  const downloading = page.waitForEvent('download')
  await dialog.getByRole('button', { name: '导出并下载' }).click()
  const download = await downloading
  expect(download.suggestedFilename()).toMatch(/\.pdf$/i)
  await download.saveAs(testInfo.outputPath('pdf-archive-2b.pdf'))
  await expect(dialog).toBeHidden()
  await reopenPdfDownload(page, download)
  const paper = await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPages()
    .map(({ width, height, rotation }) => ({ width, height, rotation })))
  expect(paper).toEqual([{ width: 360, height: 300, rotation: 0 }])
})

test('tagged PDF facsimile requires language and descriptions and reopens the selected page', async ({ page }, testInfo) => {
  await openSource(page)
  const toolbar = page.getByRole('region', { name: 'PDF 功能区' })
  await openPdfToolTab(toolbar, '文件')
  await toolbar.getByRole('button', { name: '下载内容', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '下载 PDF 内容' })
  await dialog.getByRole('combobox', { name: '文件格式' }).click()
  await page.getByRole('option', { name: 'PDF/A-2b', exact: true }).click()
  await dialog.getByRole('combobox', { name: '页码范围' }).click()
  await page.getByRole('option', { name: '指定页码' }).click()
  await dialog.getByRole('textbox', { name: '下载页码' }).fill('2')
  await dialog.getByRole('checkbox', { name: /带标签的页面影像/ }).check()
  await dialog.getByRole('button', { name: '导出并下载' }).click()
  await expect(dialog.getByText('请填写当前归档页的替代文本。')).toBeVisible()
  await dialog.getByRole('textbox', { name: '归档语言' }).fill('zh-CN')
  await dialog.getByRole('textbox', { name: '替代文本' }).fill('第二页的图像内容')
  const pending = page.waitForEvent('download')
  await dialog.getByRole('button', { name: '导出并下载' }).click()
  const download = await pending
  await download.saveAs(testInfo.outputPath('pdf-archive-2a-candidate.pdf'))
  await expect(dialog).toBeHidden()
  await reopenPdfDownload(page, download)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageCount())).toBe(1)
})

function authoredBookmarks(page: Page) {
  return evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, pages = pdf.getPages()
    return pdf.getOutline().filter(entry => entry.id.startsWith('office-outline-')).map(entry => ({ ...entry,
      page: entry.pageId === null ? null : pages.findIndex(page => page.id === entry.pageId) + 1 }))
  })
}

test('PDF bookmarks add a child, update its target, move it and reopen after undoing deletion', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await workbench.getByRole('tab', { name: '视图', exact: true }).click()
  await workbench.getByRole('button', { name: '目录导航', exact: true }).click()
  const sidebar = workbench.getByRole('complementary', { name: 'PDF 目录' })
  const add = page.getByRole('dialog', { name: '添加书签' })
  await sidebar.getByRole('button', { name: '添加书签', exact: true }).click()
  await add.getByRole('textbox', { name: '书签标题' }).fill('Review')
  await add.getByRole('checkbox', { name: '打开时展开' }).check()
  await add.getByRole('button', { name: '应用书签设置' }).click()
  await expect(add).toBeHidden()
  await sidebar.getByRole('button', { name: '添加子书签', exact: true }).click()
  await add.getByRole('textbox', { name: '书签标题' }).fill('Draft notes')
  await add.getByRole('button', { name: '应用书签设置' }).click()
  await expect(add).toBeHidden()
  const initial = await authoredBookmarks(page)
  const review = initial.find(entry => entry.title === 'Review')!, notes = initial.find(entry => entry.title === 'Draft notes')!
  expect(notes.parentId).toBe(review.id)
  await sidebar.getByRole('button', { name: '编辑书签', exact: true }).click()
  const edit = page.getByRole('dialog', { name: '编辑书签' })
  await edit.getByRole('textbox', { name: '书签标题' }).fill('Notes')
  await edit.getByRole('combobox', { name: '目标页面' }).click()
  await page.getByRole('option', { name: '第 2 页', exact: true }).click()
  await edit.getByRole('button', { name: '应用书签设置' }).click()
  await expect(edit).toBeHidden()
  await sidebar.getByRole('button', { name: '移动书签', exact: true }).click()
  const move = page.getByRole('dialog', { name: '移动书签' })
  await move.getByRole('combobox', { name: '父书签' }).click()
  await page.getByRole('option', { name: '顶层', exact: true }).click()
  await move.getByRole('button', { name: '应用书签设置' }).click()
  await expect(move).toBeHidden()
  await sidebar.getByText('Notes', { exact: true }).click()
  await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 2 页')
  await sidebar.getByRole('button', { name: '删除书签', exact: true }).click()
  await expect(sidebar.getByText('Notes', { exact: true })).toBeHidden()
  await viewport.press('ControlOrMeta+z')
  await expect(sidebar.getByText('Notes', { exact: true })).toBeVisible()
  await saveAndReopenPdf(page, viewport)
  expect((await authoredBookmarks(page)).find(entry => entry.id === notes.id)).toMatchObject({ title: 'Notes', parentId: null, page: 2 })
})

test('PDF chart dialog retains cancelled data, reflects native locks and reopens the accepted history', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  const identity = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, first = pdf.getPageByIndex(0)!
    const chart = first.insertChart({ kind: 'column', title: 'Before', categories: ['A', 'B'], series: [{ name: 'Count', values: [1, 2] }] },
      { left: 40, top: 80, width: 160, height: 100 })
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    return { id: chart.getId(), revision: pdf.getRevision() }
  })
  const paper = viewport.locator(activePaperSelector)
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const point = await evaluateWorkbench(page, ({ officeAPI }, id) => {
    const object = officeAPI.getActivePdf()!.getPageByIndex(0)!.getContentObjects().find(object => object.id === id)!
    return { x: (object.bounds[0] + object.bounds[2]) / 2, y: (object.bounds[1] + object.bounds[3]) / 2 }
  }, identity.id)
  const box = (await paper.boundingBox())!
  await paper.dblclick({ position: { x: box.width * point.x, y: box.height * point.y } })
  const dialog = page.getByRole('dialog', { name: '编辑图表数据' })
  const title = dialog.getByRole('textbox', { name: '图表标题' })
  await title.fill('After')
  await evaluateWorkbench(page, ({ studio }) => {
    const veto = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'pdf.command.update-content-object') event.cancel = true })
    Object.assign(window, { releaseChartVeto: () => veto.dispose() })
  })
  await dialog.getByRole('button', { name: /^保\s*存$/ }).click()
  await expect(dialog.getByRole('alert')).toContainText('未提交')
  await expect(title).toHaveValue('After')
  await page.evaluate(() => (window as Window & { releaseChartVeto: () => void }).releaseChartVeto())
  await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    const lock = studio.acquireCommandLock(['pdf.command.update-content-object'], { id: 'chart-lock', message: 'Locked chart' },
      { unitId: officeAPI.getActivePdf()!.getId() })
    Object.assign(window, { releaseChartLock: () => lock.dispose() })
  })
  await expect(dialog.getByRole('button', { name: /^保\s*存$/ })).toBeDisabled()
  await expect(title).toBeEnabled()
  await expect(dialog.getByRole('button', { name: /^取\s*消$/ })).toBeEnabled()
  await page.evaluate(() => (window as Window & { releaseChartLock: () => void }).releaseChartLock())
  await dialog.getByRole('button', { name: /^保\s*存$/ }).click()
  await expect(dialog).toBeHidden()
  await expect(viewport).toBeFocused()
  const chart = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getCharts()[0]!.getData())
  await expect.poll(chart).toMatchObject({ title: 'After' })
  await viewport.press('ControlOrMeta+z')
  await expect.poll(chart).toMatchObject({ title: 'Before' })
  await viewport.press('ControlOrMeta+y')
  await saveAndReopenPdf(page, viewport)
  expect(await chart()).toMatchObject({ title: 'After', categories: ['A', 'B'], series: [{ name: 'Count', values: [1, 2] }] })
})

test('PDF object panel close and removal preserve rejected drafts, shared locks and a single deletion history', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  const id = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, first = pdf.getPageByIndex(0)!
    const id = first.addContentObject({ kind: 'text', text: 'Saved object', bounds: [.2, .5, .8, .65] })!
    studio.executeCommandSync('pdf.ui.select-object', { unitId: pdf.getId() })
    return id
  })
  const paper = viewport.locator(activePaperSelector)
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const box = (await paper.boundingBox())!
  await paper.click({ position: { x: box.width * .3, y: box.height * .56 } })
  await expect(paper).toHaveAttribute('data-pdf-selected-object', id)
  const panel = await openObjectInspector(page)
  const text = panel.getByRole('textbox', { name: '对象文字' })
  await text.fill('Unsubmitted draft')
  await evaluateWorkbench(page, ({ studio }) => {
    const veto = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id === 'pdf.ui.object-properties' || event.id === 'pdf.ui.remove-object') event.cancel = true
    })
    Object.assign(window, { releasePanelVeto: () => veto.dispose() })
  })
  await panel.getByRole('button', { name: '关闭对象属性' }).click()
  await expect(text).toHaveValue('Unsubmitted draft')
  await panel.getByRole('button', { name: '删除对象' }).click()
  await expect(text).toHaveValue('Unsubmitted draft')
  await page.evaluate(() => (window as Window & { releasePanelVeto: () => void }).releasePanelVeto())
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const lock = studio.acquireCommandLock(['pdf.command.update-content-object', 'pdf.command.remove-content-object', 'pdf.ui.object-properties'],
      { id: 'panel-lock', message: 'Locked panel' }, { unitId: officeAPI.getActivePdf()!.getId() })
    Object.assign(window, { releasePanelLock: () => lock.dispose() })
  })
  for (const name of ['应用属性', '删除对象', '关闭对象属性']) await expect(panel.getByRole('button', { name, exact: true })).toBeDisabled()
  await expect(text).toBeEnabled()
  await expect(text).toHaveValue('Unsubmitted draft')
  await page.evaluate(() => (window as Window & { releasePanelLock: () => void }).releasePanelLock())
  const before = await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())
  await panel.getByRole('button', { name: '删除对象' }).click()
  const state = () => evaluateWorkbench(page, ({ officeAPI }, id) => {
    const pdf = officeAPI.getActivePdf()!
    return { revision: pdf.getRevision(), object: pdf.getPageByIndex(0)!.getContentObjects().find(object => object.id === id) }
  }, id)
  await expect.poll(state).toEqual({ revision: before + 1, object: undefined })
  await viewport.press('ControlOrMeta+z')
  await expect.poll(async () => (await state()).object?.text).toBe('Saved object')
})

test('PDF panel close does not restore stale Canvas focus after its command opens another input', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  await evaluateWorkbench(page, ({ studio, officeAPI }) => studio.executeCommandSync('pdf.ui.annotation-panel', { unitId: officeAPI.getActivePdf()!.getId() }))
  const panel = workbench.getByRole('complementary', { name: 'PDF 批注' })
  await expect(panel).toBeVisible()
  await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    const listener = studio.events.addEvent('CommandExecuted', event => {
      if (event.id === 'pdf.ui.annotation-panel') studio.executeCommandSync('pdf.ui.find', { unitId: officeAPI.getActivePdf()!.getId() })
    })
    Object.assign(window, { releasePanelFocusListener: () => listener.dispose() })
  })
  await panel.getByRole('button', { name: '关闭批注' }).click()
  await expect(panel).toBeHidden()
  const query = workbench.getByRole('textbox', { name: '在 PDF 中查找' })
  await expect(query).toBeFocused()
  await query.fill('Alpha')
  await expect(query).toHaveValue('Alpha')
  await page.evaluate(() => (window as Window & { releasePanelFocusListener: () => void }).releasePanelFocusListener())
})

test('annotation panel disables only other-page actions when page changes are locked', async ({ page }) => {
  await openSource(page)
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, unitId = pdf.getId()
    for (const [i, p] of pdf.getPages().entries()) pdf.addAnnotation(p.id, { kind: 'text', bounds: [.2, .2, .4, .4], content: 'page-note-' + i })
    studio.executeCommandSync('pdf.ui.annotation-panel', { unitId, value: 'open' })
    const lock = studio.acquireCommandLock(['pdf.ui.go-to-page'], { id: 'stay-here', message: 'Locked' }, { unitId })
    Object.assign(window, { unlockAnnotationNavigation: () => lock.dispose() })
  })
  const panel = page.locator('.pdf-annotation-panel')
  for (const name of ['编辑批注', '回复便签', '删除批注']) {
    await expect(panel.locator('article').filter({ hasText: 'page-note-0' }).getByRole('button', { name, exact: true })).toBeEnabled()
    await expect(panel.locator('article').filter({ hasText: 'page-note-1' }).getByRole('button', { name, exact: true })).toBeDisabled()
  }
  await page.evaluate(() => (window as Window & { unlockAnnotationNavigation: () => void }).unlockAnnotationNavigation())
  await expect(panel.locator('article').filter({ hasText: 'page-note-1' }).getByRole('button', { name: '编辑批注' })).toBeEnabled()
})

test('same-page annotation actions return the native result without a redundant page jump', async ({ page }) => {
  await openSource(page)
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    const id = target.addAnnotation({ kind: 'text', bounds: [.25, .25, .5, .5], content: 'vetoed' })!
    const request = { unitId: pdf.getId(), pageId: target.id, value: id }
    let jumps = 0, reject = true
    const listener = officeAPI.addEvent(officeAPI.Event.BeforeCommandExecute, event => {
      if (event.id === 'pdf.ui.go-to-page') { jumps++; event.cancel = true }
      if (reject && event.id === 'pdf.command.remove-annotation') event.cancel = true
    })
    try {
      const revision = pdf.getRevision()
      const denied = studio.executeCommandSync('pdf.ui.remove-annotation', request)
      const unchanged = revision === pdf.getRevision() && target.getAnnotations().some(note => note.id === id)
      reject = false
      const removed = studio.executeCommandSync('pdf.ui.remove-annotation', request)
      return { denied, unchanged, removed, gone: !target.getAnnotations().some(note => note.id === id), jumps }
    } finally { listener.dispose() }
  })).toEqual({ denied: false, unchanged: true, removed: true, gone: true, jumps: 0 })
})

test('inactive PDF panel targets are rejected without navigating or committing content', async ({ page }) => {
  await openSource(page)
  const pageNumber = page.getByRole('spinbutton', { name: '跳转页码' })
  await expect(pageNumber).toHaveValue('1')
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, unitId = pdf.getId(), pageId = pdf.getPageByIndex(1)!.id
    const revision = pdf.getRevision()
    const result = ['pdf.ui.select-annotation', 'pdf.ui.edit-annotation', 'pdf.ui.reply-annotation', 'pdf.ui.submit-form',
      'pdf.ui.remove-form-field', 'pdf.ui.annotation-scope'].map(id => studio.executeCommandSync(id, { unitId, pageId, value: 'unknown' }))
    return { result, revisionChange: pdf.getRevision() - revision }
  })).toEqual({ result: Array(6).fill(false), revisionChange: 0 })
  await expect(pageNumber).toHaveValue('1')
})

test('redaction admission distinguishes empty selections, invalid ranges and duplicate whole pages', async ({ page }) => {
  await openSource(page)
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, unitId = pdf.getId(), revision = pdf.getRevision()
    const run = (name: string, extra = {}) => studio.executeCommandSync('pdf.ui.' + name, { unitId, ...extra })
    return { result: [run('redact-clear'), run('redact-apply'), run('redact-selected-text'), run('redact-search-hit'),
      run('redact-page-range', { pageIds: ['missing'] }), run('redact-current-page'), run('redact-current-page'), run('redact-clear')],
      commits: pdf.getRevision() - revision }
  })).toEqual({ result: [false, false, false, false, false, true, false, true], commits: 0 })
})

test('PDF redaction panel selection and removal share cancellation and UI locks without losing marks', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  await openPdfToolTab(workbench, '脱敏')
  await workbench.getByRole('button', { name: '标记页码范围' }).click()
  const range = page.getByRole('dialog', { name: '标记页码范围' })
  await range.getByRole('textbox', { name: '脱敏页码' }).fill('1-2')
  await range.getByRole('button', { name: '标记页面' }).click()
  const panel = workbench.getByRole('complementary', { name: 'PDF 脱敏标记' })
  await evaluateWorkbench(page, ({ studio }) => {
    const veto = studio.events.addEvent('BeforeCommandExecute', event => {
      if (['pdf.ui.go-to-page', 'pdf.ui.remove-redaction-mark', 'pdf.ui.redact-list'].includes(event.id)) event.cancel = true
    })
    Object.assign(window, { releaseMarkVeto: () => veto.dispose() })
  })
  await panel.getByRole('button', { name: '第 2 页 · 标记 2' }).click()
  await expect(viewport).toHaveAccessibleName('PDF 第 1 页，共 2 页')
  await panel.getByRole('button', { name: '移除标记' }).first().click()
  await panel.getByRole('button', { name: '关闭脱敏标记' }).click()
  await expect(panel.getByRole('button', { name: '移除标记' })).toHaveCount(2)
  const firstMark = panel.getByRole('button', { name: '第 1 页 · 标记 1' })
  await firstMark.click()
  await expect(firstMark).toHaveAttribute('aria-pressed', 'true')
  await page.evaluate(() => (window as Window & { releaseMarkVeto: () => void }).releaseMarkVeto())
  await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    const lock = studio.acquireCommandLock(['pdf.ui.go-to-page'], { id: 'mark-navigation', message: 'Navigation locked' },
      { unitId: officeAPI.getActivePdf()!.getId() })
    Object.assign(window, { releaseMarkPageLock: () => lock.dispose() })
  })
  await expect(firstMark).toBeEnabled()
  await expect(panel.getByRole('button', { name: '第 2 页 · 标记 2' })).toBeDisabled()
  await page.evaluate(() => (window as Window & { releaseMarkPageLock: () => void }).releaseMarkPageLock())
  await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    const lock = studio.acquireCommandLock(['pdf.ui.select-redaction-mark', 'pdf.ui.remove-redaction-mark', 'pdf.ui.redact-list'],
      { id: 'mark-lock', message: 'Locked marks' }, { unitId: officeAPI.getActivePdf()!.getId() })
    Object.assign(window, { releaseMarkLock: () => lock.dispose() })
  })
  await expect(panel.getByRole('button', { name: '第 2 页 · 标记 2' })).toBeDisabled()
  await expect(panel.getByRole('button', { name: '移除标记' }).first()).toBeDisabled()
  await expect(panel.getByRole('button', { name: '关闭脱敏标记' })).toBeDisabled()
  await page.evaluate(() => (window as Window & { releaseMarkLock: () => void }).releaseMarkLock())
  await panel.getByRole('button', { name: '第 2 页 · 标记 2' }).click()
  await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 2 页')
  await panel.getByRole('button', { name: '移除标记' }).last().click()
  await expect(panel.getByRole('button', { name: '移除标记' })).toHaveCount(1)
})

test('partial PDF image redaction scrubs the editable source through undo, redo and reopen', async ({ page }) => {
  await openBlankPdf(page, 400, 500)
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    const canvas = document.createElement('canvas')
    canvas.width = 4; canvas.height = 1
    const brush = canvas.getContext('2d')!
    brush.fillStyle = '#ff0000'; brush.fillRect(0, 0, 4, 1)
    await target.insertImage(target.newImage('photo').setAbsolutePosition(80, 100).setSize(200, 100)
      .setSource(canvas.toDataURL('image/png')).setFlip(true, false).build())
    const source = async () => {
      const image = pdf.getPageByIndex(0)!.getImages().find(item => item.getId() === 'photo')!
      const bitmap = await createImageBitmap(await image.getSource())
      try {
        brush.clearRect(0, 0, 4, 1); brush.drawImage(bitmap, 0, 0)
        return [...brush.getImageData(0, 0, 4, 1).data].filter((_, i) => i % 4 === 3)
      } finally { bitmap.close() }
    }
    const applied = await pdf.applyRedactions([{ pageId: target.getId(), regions: [{ x: .225, y: .22, width: .075, height: .1 }] }])
    const erased = await source(), undo = pdf.undo(), original = await source(), redo = pdf.redo(), final = await source()
    return { applied, erased, undo, original, redo, final }
  })
  expect(result).toEqual({ applied: true, erased: [255, 255, 255, 0], undo: true, original: [255, 255, 255, 255],
    redo: true, final: [255, 255, 255, 0] })
  await saveAndReopenPdf(page, page.locator('.pdf-workbench .pdf-viewport'))
  expect(await evaluateWorkbench(page, async ({ officeAPI }) => {
    const image = officeAPI.getActivePdf()!.getPageByIndex(0)!.getImages().find(item => item.getId() === 'photo')!
    const bitmap = await createImageBitmap(await image.getSource())
    try {
      const canvas = document.createElement('canvas'), brush = canvas.getContext('2d')!
      brush.drawImage(bitmap, 0, 0)
      image.setPosition(90, 110)
      return { erased: [...brush.getImageData(3, 0, 1, 1).data], left: image.getTransform().left }
    } finally { bitmap.close() }
  })).toEqual({ erased: [0, 0, 0, 0], left: 90 })
})

test('partial rectangle redaction retains editable fragments through history and native reopening', async ({ page }) => {
  await openBlankPdf(page, 400, 500)
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    target.addContentObject({ kind: 'rectangle', stroke: null, fill: [0, .25, .5], bounds: [.1, .2, .5, .6] })
    const rects = () => pdf.getPageByIndex(0)!.getContentObjects().filter(item => item.kind === 'rectangle')
    const id = rects()[0]!.id
    const applied = await pdf.applyRedactions([{ pageId: target.getId(), regions: [{ x: .2, y: .3, width: .1, height: .1 }] }])
    const ids = rects().map(item => item.id), undo = pdf.undo(), original = rects().map(item => item.id)
    const redo = pdf.redo(), after = rects().map(item => item.id)
    return { applied, undo, redo, unique: new Set(ids).size, first: ids[0] === id,
      restored: original.length === 1 && original[0] === id, repeated: JSON.stringify(ids) === JSON.stringify(after) }
  })
  expect(result).toEqual({ applied: true, undo: true, redo: true, unique: 4, first: true, restored: true, repeated: true })
  await saveAndReopenPdf(page, page.locator('.pdf-workbench .pdf-viewport'))
  expect(await evaluateWorkbench(page, ({ officeAPI }) => {
    const target = officeAPI.getActivePdf()!.getPageByIndex(0)!
    const pieces = target.getContentObjects().filter(item => item.kind === 'rectangle')
    return { count: pieces.length, emptyCenter: pieces.every(({ bounds: [l, t, r, b] }) => r <= .200001 || l >= .299999 || b <= .300001 || t >= .399999),
      editable: target.updateContentObject(pieces[1]!.id, { fill: [.5, .25, 0] }) }
  })).toEqual({ count: 4, emptyCenter: true, editable: true })
})

test('PDF author redaction removes hidden and visible records together and retains editable neighbours', async ({ page }) => {
  await openBlankPdf(page, 400, 500)
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    target.addContentObject({ kind: 'text', text: 'PRIVATE', bounds: [.12, .16, .38, .25] })
    target.addContentObject({ kind: 'text', text: 'PUBLIC', bounds: [.6, .7, .9, .82] })
    target.addContentObject({ kind: 'text', text: 'HIDDEN', bounds: [.14, .26, .36, .31], visible: false })
    const texts = () => pdf.getPageByIndex(0)!.getContentObjects().map(item => item.text).filter(Boolean)
    const apply = (width: number) => pdf.applyRedactions([{ pageId: target.getId(), regions: [{ x: .05, y: .08, width, height: .32 }] }])
    const before = pdf.getRevision(), partial = await apply(.18).catch(() => false)
    const stable = before === pdf.getRevision(), full = await apply(.43), kept = texts()
    const undone = pdf.undo(), restored = texts(), redone = pdf.redo(), after = texts()
    return { partial, stable, full, kept, undone, restored, redone, after }
  })
  expect(result).toEqual({ partial: false, stable: true, full: true, kept: ['PUBLIC'], undone: true,
    restored: ['PRIVATE', 'PUBLIC', 'HIDDEN'], redone: true, after: ['PUBLIC'] })
  await saveAndReopenPdf(page, page.locator('.pdf-workbench .pdf-viewport'))
  expect(await evaluateWorkbench(page, ({ officeAPI }) => {
    const target = officeAPI.getActivePdf()!.getPageByIndex(0)!
    const objects = target.getContentObjects().filter(item => item.text)
    return { texts: objects.map(item => item.text), changed: target.updateContentObject(objects[0]!.id, { text: 'Editable' }) }
  })).toEqual({ texts: ['PUBLIC'], changed: true })
})

test('whole-object redaction requires area marks and explicit consent through native reopening', async ({ page }) => {
  await openBlankPdf(page, 400, 500)
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    target.addContentObject({ kind: 'text', text: 'PRIVATE', bounds: [.12, .16, .38, .25] })
    target.addContentObject({ kind: 'text', text: 'PUBLIC', bounds: [.6, .7, .9, .82] })
    const pageId = target.getId(), area = { x: .05, y: .08, width: .18, height: .32 }
    const texts = () => pdf.getPageByIndex(0)!.getContentObjects().map(item => item.text)
    const before = pdf.getRevision()
    const mixed = await pdf.applyRedactions([{ pageId, removeIntersectingObjects: true,
      regions: [area, { ...area, textSelection: true }] }]).catch(() => false)
    const stable = before === pdf.getRevision()
    const applied = await pdf.applyRedactions([{ pageId, regions: [area], removeIntersectingObjects: true }])
    const kept = texts(), undone = pdf.undo(), restored = texts(), redone = pdf.redo()
    return { mixed, stable, applied, kept, undone, restored, redone, after: texts() }
  })
  expect(result).toEqual({ mixed: false, stable: true, applied: true, kept: ['PUBLIC'], undone: true,
    restored: ['PRIVATE', 'PUBLIC'], redone: true, after: ['PUBLIC'] })
  await saveAndReopenPdf(page, page.locator('.pdf-workbench .pdf-viewport'))
  expect(await evaluateWorkbench(page, ({ officeAPI }) =>
    officeAPI.getActivePdf()!.getPageByIndex(0)!.getContentObjects().map(item => item.text))).toEqual(['PUBLIC'])
})

test('PDF redaction keeps marks in draft, removes text next to an unrelated image and reopens through history', async ({ page }) => {
  await openSource(page, singlePagePdfFixture('Public Secret Confidential', true))
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  const paper = viewport.locator(activePaperSelector)
  await openPdfToolTab(workbench, '脱敏')
  await workbench.getByRole('button', { name: '标记区域' }).click()
  await dragPageRegion(page, paper, [.22, .55], [.48, .73])
  await expect(paper).toHaveAttribute('data-pdf-redaction-marks', '1')
  await viewport.press('Escape')
  const marks = workbench.getByRole('complementary', { name: 'PDF 脱敏标记' })
  await marks.getByRole('button', { name: '移除标记' }).click()
  await expect(paper).not.toHaveAttribute('data-pdf-redaction-marks', /.+/)

  await workbench.getByRole('button', { name: '查找文字' }).click()
  const find = workbench.getByRole('search', { name: 'PDF 查找' })
  await find.getByRole('textbox', { name: '在 PDF 中查找' }).fill('Secret')
  await expect(find.getByText('1 / 1', { exact: true })).toBeVisible()
  await workbench.getByRole('button', { name: '标记当前结果' }).click()
  await expect(marks.getByRole('button', { name: '移除标记' }).first()).toBeVisible()
  const apply = workbench.getByRole('button', { name: '应用脱敏' })
  const dialog = page.getByRole('dialog', { name: '应用脱敏' })
  await apply.click()
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(dialog).toBeHidden()
  await expect(viewport).toBeFocused()
  expect(await pdfPagesText(page)).toEqual(['Public Secret Confidential'])

  await apply.click()
  await dialog.getByRole('button', { name: '确认应用' }).click()
  await expect(dialog).toBeHidden()
  await expect(paper).not.toHaveAttribute('data-pdf-redaction-marks', /.+/)
  await expect.poll(async () => (await pdfPagesText(page)).join()).not.toContain('Secret')
  expect((await pdfPagesText(page)).join()).toMatch(/Public.*Confidential/)
  await viewport.press('ControlOrMeta+z')
  await expect.poll(() => pdfPagesText(page)).toEqual(['Public Secret Confidential'])
  await viewport.press('ControlOrMeta+y')
  await expect.poll(async () => (await pdfPagesText(page)).join()).not.toContain('Secret')
  await saveAndReopenPdf(page, viewport)
  const reopened = (await pdfPagesText(page)).join()
  expect(reopened).not.toContain('Secret')
  expect(reopened).toMatch(/Public.*Confidential/)
})

test('area redaction rechecks annotate permission on apply and both directions of history', async ({ page }) => {
  await page.goto('/')
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.createPdf({ width: 400, height: 500 }), target = pdf.getPageByIndex(0)!
    target.addAnnotation({ kind: 'text', bounds: [.15, .15, .25, .25], content: 'SECRET' })
    target.addAnnotation({ kind: 'text', bounds: [.65, .65, .75, .75], content: 'KEEP' })
    const notes = () => pdf.getPageByIndex(0)!.getAnnotations().map(note => note.content)
    const deny = () => officeAPI.registerPdfPermissionProvider(pdf.getId(), ({ operation }) => operation !== 'annotate')
    const apply = (removeCoveredAnnotations: boolean) => pdf.applyRedactions([{ pageId: target.getId(),
      regions: [{ x: .05, y: .05, width: .4, height: .4 }], removeCoveredAnnotations }])
    const before = pdf.getRevision(), guard = deny()
    const denied = await apply(true).catch(() => false).finally(() => guard.dispose())
    const malformed = await apply('true' as unknown as boolean).catch(() => false)
    const unchanged = before === pdf.getRevision(), applied = await apply(true), kept = notes()
    function blocked(direction: 'undo' | 'redo') {
      const lock = deny(), revision = pdf.getRevision()
      try {
        const available = direction === 'undo' ? pdf.canUndo() : pdf.canRedo()
        let changed = false
        try { changed = pdf[direction]() } catch { /* command may reject before dispatch */ }
        return !available && !changed && pdf.getRevision() === revision
      } finally { lock.dispose() }
    }
    const noUndo = blocked('undo'), undone = pdf.undo(), restored = notes()
    const noRedo = blocked('redo'), redone = pdf.redo(), final = notes()
    const copy = await officeAPI.openPdf(await pdf.exportPdf(), { makeCurrent: false })
    try {
      const reopened = copy.getPageByIndex(0)!.getAnnotations().map(note => note.content)
      return { denied, malformed, unchanged, applied, kept, noUndo, undone, restored, noRedo, redone, final, reopened }
    } finally { officeAPI.closePdf(copy.getId()) }
  })
  expect(result).toEqual({ denied: false, malformed: false, unchanged: true, applied: true, kept: ['KEEP'],
    noUndo: true, undone: true, restored: ['SECRET', 'KEEP'], noRedo: true, redone: true, final: ['KEEP'], reopened: ['KEEP'] })
})

test('redaction confirmation forgets annotation removal on cancel and applies an explicit choice', async ({ page }) => {
  await openBlankPdf(page, 400, 500)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    pdf.getPageByIndex(0)!.addAnnotation({ kind: 'text', bounds: [.1, .2, .25, .35], content: 'PRIVATE' })
  })
  const workbench = page.locator('.pdf-workbench')
  await openPdfToolTab(workbench, '脱敏')
  await workbench.getByRole('button', { name: '标记页码范围' }).click()
  await page.getByRole('dialog', { name: '标记页码范围' }).getByRole('button', { name: '标记页面' }).click()
  const apply = workbench.getByRole('button', { name: '应用脱敏' })
  const dialog = page.getByRole('dialog', { name: '应用脱敏' })
  const remove = dialog.getByRole('checkbox', { name: '同时移除完整覆盖的批注' })
  const whole = dialog.getByRole('checkbox', { name: '整件移除相交对象' })
  await apply.click()
  await expect(whole).not.toBeChecked()
  await whole.check()
  await expect(remove).not.toBeChecked()
  await remove.check()
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(dialog).toBeHidden()
  await apply.click()
  await expect(whole).not.toBeChecked()
  await expect(remove).not.toBeChecked()
  await remove.check()
  await dialog.getByRole('button', { name: '确认应用' }).click()
  await expect(dialog).toBeHidden()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getAnnotations())).toEqual([])
})

test('PDF redaction retains page range marks and the original document when native application rejects an overlapping annotation', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await openPdfToolTab(workbench, '脱敏')
  await workbench.getByRole('button', { name: '标记页码范围' }).click()
  const range = page.getByRole('dialog', { name: '标记页码范围' })
  await range.getByRole('textbox', { name: '脱敏页码' }).fill('1-2')
  await range.getByRole('button', { name: '标记页面' }).click()
  await expect(range).toBeHidden()
  const marks = workbench.getByRole('complementary', { name: 'PDF 脱敏标记' })
  await expect(marks.getByRole('button', { name: '移除标记' })).toHaveCount(2)
  await marks.getByRole('button', { name: '第 2 页 · 标记 2' }).click()
  await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 2 页')
  await workbench.getByRole('button', { name: '应用脱敏' }).click()
  const dialog = page.getByRole('dialog', { name: '应用脱敏' })
  await dialog.getByRole('button', { name: '确认应用' }).click()
  await expect(dialog.getByRole('alert').filter({ hasText: /PDF redaction intersects an annotation/i })).toBeVisible()
  expect(await pdfPagesText(page)).toEqual(['Alpha alpha', 'alphabet Alpha'])
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(marks.getByRole('button', { name: '移除标记' })).toHaveCount(2)
  await workbench.getByRole('button', { name: '清除标记' }).click()
  await expect(marks.getByRole('button', { name: '移除标记' })).toHaveCount(0)
})

for (const inForm of [false, true]) for (const masking of ['opaque', 'soft', 'explicit', 'colour-key', 'matte', 'indexed', 'packed-rgb', 'rgb16'] as const) {
test(`PDF partial ${masking} image redaction ${inForm ? 'inside a transformed Form' : 'on the page'} preserves surrounding samples, history and native reopening`, async ({ page }) => {
  const indexed = masking === 'indexed'
  const bits = masking === 'packed-rgb' ? 4 : masking === 'rgb16' ? 16 : 8
  const colourSpace = indexed ? '[/Indexed /DeviceRGB 1 <000000FF0000>] /BitsPerComponent 1' : `/DeviceRGB /BitsPerComponent ${bits}`
  const pixel = 'F'.repeat(bits / 4) + '0'.repeat(bits / 2)
  const image = (indexed ? 'FFC0'.repeat(10) : pixel.repeat(100)) + '>'
  const placement = inForm ? '/Frame Do' : 'q 160 0 0 160 20 20 cm /Photo Do Q'
  const content = indexed ? `${placement} ${placement}` : placement
  const soft = masking === 'soft' || masking === 'matte', explicit = masking === 'explicit'
  const side = masking === 'matte' ? 10 : 5
  const maskData = (explicit ? '00'.repeat(side) : 'FF'.repeat(side * side)) + '>'
  const maskDictionary = explicit ? '/ImageMask true' : `/ColorSpace /DeviceGray /BitsPerComponent 8${masking === 'matte' ? ' /Matte [1 1 1]' : ''}`
  const maskEntry = soft ? '/SMask 6 0 R ' : explicit ? '/Mask 6 0 R ' : masking === 'colour-key' ? '/Mask [0 0 255 255 0 0] ' : ''
  const binding = inForm ? `/Frame ${soft || explicit ? 7 : 6} 0 R` : '/Photo 5 0 R'
  const group = indexed ? '/Group << /S /Transparency /I true /CS /DeviceRGB /K false >> ' : ''
  await openSource(page, encodedPdf([
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 200 200] >>',
    `<< /Type /Page /Parent 2 0 R /Contents 4 0 R /Resources << /XObject << ${binding} >> >> >>`,
    `<< /Length ${content.length} >>\nstream\n${content}\nendstream`,
    `<< /Type /XObject /Subtype /Image /Width 10 /Height 10 /ColorSpace ${colourSpace} ${maskEntry}/Filter /ASCIIHexDecode /Length ${image.length} >>\nstream\n${image}\nendstream`,
    ...(soft || explicit ? [`<< /Type /XObject /Subtype /Image /Width ${side} /Height ${side} ${maskDictionary} /Filter /ASCIIHexDecode /Length ${maskData.length} >>\nstream\n${maskData}\nendstream`] : []),
    ...(inForm ? [`<< /Type /XObject /Subtype /Form /FormType 1 ${group}/BBox [0 0 1 1] /Matrix [160 0 0 160 20 20] /Resources << /XObject << /Photo 5 0 R >> >> /Length 9 >>\nstream\n/Photo Do\nendstream`] : []),
  ]))
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  const paper = viewport.locator(activePaperSelector)
  const samples = () => evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, rendered = await pdf.getPageByIndex(0)!.render({ dpi: 72 })
    const pixel = (x: number, y: number) => Array.from(rendered.pixels.slice((y * rendered.width + x) * 4, (y * rendered.width + x) * 4 + 3))
    return { inside: pixel(80, 80), outside: pixel(30, 30), revision: pdf.getRevision() }
  })
  const before = await samples()
  expect(before).toMatchObject({ inside: [255, 0, 0], outside: [255, 0, 0] })
  await openPdfToolTab(workbench, '脱敏')
  await workbench.getByRole('button', { name: '标记区域' }).click()
  await dragPageRegion(page, paper, [.3, .3], [.5, .5])
  await workbench.getByRole('button', { name: '应用脱敏' }).click()
  const dialog = page.getByRole('dialog', { name: '应用脱敏' })
  await dialog.getByRole('button', { name: '确认应用' }).click()
  await expect(dialog).toBeHidden()
  expect(await samples()).toEqual({ inside: [0, 0, 0], outside: [255, 0, 0], revision: before.revision + 1 })
  await viewport.press('ControlOrMeta+z')
  expect(await samples()).toMatchObject({ inside: [255, 0, 0], outside: [255, 0, 0] })
  await viewport.press('ControlOrMeta+y')
  expect(await samples()).toMatchObject({ inside: [0, 0, 0], outside: [255, 0, 0] })
  await saveAndReopenPdf(page, viewport)
  expect(await samples()).toMatchObject({ inside: [0, 0, 0], outside: [255, 0, 0] })
})
}

async function pdfDownload(download: Download) {
  const path = await download.path()
  if (!path) throw new Error('Expected a native PDF download')
  return { name: download.suggestedFilename(), mimeType: 'application/pdf', buffer: await readFile(path) }
}

async function reopenPdfDownload(page: Page, download: Download, password?: string, wrongFirst = false): Promise<void> {
  const previousId = await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()?.getId())
  await page.locator('.file-picker-host input[type=file]').setInputFiles(await pdfDownload(download))
  if (password !== undefined) {
    const dialog = page.getByRole('dialog', { name: '打开受保护的 PDF' })
    const field = dialog.getByLabel('PDF 打开密码')
    if (wrongFirst) {
      await field.fill('incorrect')
      await dialog.getByRole('button', { name: '打开文件' }).click()
      await expect(dialog.getByText('密码不正确，请重试。')).toBeVisible()
      expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()?.getId())).toBe(previousId)
    }
    await field.fill(password)
    await dialog.getByRole('button', { name: '打开文件' }).click()
    await expect(dialog).toBeHidden()
  }
  await expect.poll(async () => {
    const currentId = await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()?.getId())
    return !!currentId && currentId !== previousId
  }).toBe(true)
  await expect(page.locator('.pdf-workbench .pdf-viewport [data-pdf-current-page="true"] .pdf-page-canvas')).toHaveAttribute('aria-busy', 'false')
}

async function fillPdfProtection(dialog: Locator, opening: string, owner: string): Promise<void> {
  await dialog.getByLabel('打开密码（可留空）', { exact: true }).fill(opening)
  await dialog.getByLabel('确认打开密码', { exact: true }).fill(opening)
  await dialog.getByLabel('所有者密码', { exact: true }).fill(owner)
  await dialog.getByLabel('确认所有者密码', { exact: true }).fill(owner)
}

function pdfPermissions(page: Page) {
  return evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, information = pdf.getInformation().source
    return { permissions: information?.permissions ?? null, readers: information?.readerPermissions ?? null,
      copy: pdf.can('copy'), edit: pdf.can('edit'), save: pdf.can('save') }
  })
}

test('PDF protection opens with reader and owner credentials, retains reader permissions when changing passwords and removes encryption from a copy', async ({ page }) => {
  await openSource(page, singlePagePdfFixture('Protected contents'))
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await openPdfToolTab(workbench, '文件')
  await workbench.getByRole('button', { name: '设置 PDF 保护' }).click()
  const create = page.getByRole('dialog', { name: '设置 PDF 保护' })
  const confirm = create.getByRole('button', { name: '加密并下载' })
  await fillPdfProtection(create, 'Reader-first', 'Owner-first')
  await create.getByRole('checkbox', { name: '复制和导出内容' }).uncheck()
  await create.getByRole('checkbox', { name: '打印', exact: true }).uncheck()
  await expect(create.getByRole('checkbox', { name: '高质量打印' })).toBeDisabled()
  await create.getByLabel('确认所有者密码', { exact: true }).fill('mismatch')
  await confirm.click()
  await expect(create.getByText('两次输入的密码不一致。')).toBeVisible()
  await create.getByLabel('确认所有者密码', { exact: true }).fill('Owner-first')
  const protecting = page.waitForEvent('download')
  await confirm.click()
  const protectedFile = await protecting
  await expect(create).toBeHidden()
  await expect(viewport).toBeFocused()
  expect((await pdfPermissions(page)).permissions).toBeNull()

  await reopenPdfDownload(page, protectedFile, 'Reader-first', true)
  await openPdfToolTab(workbench, '文件')
  await expect(workbench.getByRole('button', { name: '更改 PDF 保护' })).toBeDisabled()
  await expect(workbench.getByRole('button', { name: '解除 PDF 保护' })).toBeDisabled()
  await expect(workbench.getByRole('button', { name: '打印 PDF' })).toBeDisabled()
  await expect(workbench.getByRole('button', { name: '下载内容' })).toBeDisabled()
  await expect(workbench.getByRole('button', { name: '保存 PDF' })).toBeEnabled()
  expect(await pdfPermissions(page)).toMatchObject({ permissions: { owner: false, copy: false, print: false }, copy: false, save: true })

  await reopenPdfDownload(page, protectedFile, 'Owner-first')
  await openPdfToolTab(workbench, '文件')
  await workbench.getByRole('button', { name: '更改 PDF 保护' }).click()
  const change = page.getByRole('dialog', { name: '更改 PDF 保护' })
  await expect(change.getByRole('checkbox', { name: '复制和导出内容' })).not.toBeChecked()
  await expect(change.getByRole('checkbox', { name: '打印', exact: true })).not.toBeChecked()
  await fillPdfProtection(change, 'Reader-next', 'Owner-next')
  const changing = page.waitForEvent('download')
  await change.getByRole('button', { name: '加密并下载' }).click()
  const changed = await changing
  await expect(change).toBeHidden()
  await reopenPdfDownload(page, changed, 'Owner-next')
  expect(await pdfPermissions(page)).toMatchObject({ permissions: { owner: true, copy: true, print: true }, readers: { copy: false, print: false } })
  await openPdfToolTab(workbench, '文件')
  await workbench.getByRole('button', { name: '解除 PDF 保护' }).click()
  const remove = page.getByRole('dialog', { name: '解除 PDF 保护' })
  const removing = page.waitForEvent('download')
  await remove.getByRole('button', { name: '解除并下载' }).click()
  const removed = await removing
  await expect(remove).toBeHidden()
  await reopenPdfDownload(page, removed)
  expect((await pdfPermissions(page)).permissions).toBeNull()
  expect(await pdfPagesText(page)).toEqual(['Protected contents'])
})

test('PDF reader can fill and annotate without content editing or copying, then save a protected PDF with both changes', async ({ page }) => {
  await openSource(page, formPdfFixture())
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await openPdfToolTab(workbench, '文件')
  await workbench.getByRole('button', { name: '设置 PDF 保护' }).click()
  const create = page.getByRole('dialog', { name: '设置 PDF 保护' })
  await fillPdfProtection(create, 'reader', 'owner')
  for (const permission of ['编辑页面内容', '整理页面', '复制和导出内容']) {
    await create.getByRole('checkbox', { name: permission, exact: true }).uncheck()
  }
  const protecting = page.waitForEvent('download')
  await create.getByRole('button', { name: '加密并下载' }).click()
  await reopenPdfDownload(page, await protecting, 'reader')
  expect(await pdfPermissions(page)).toMatchObject({
    permissions: { owner: false, modify: false, assemble: false, annotate: true, fill: true }, edit: false, copy: false, save: true,
  })
  await workbench.getByRole('tab', { name: '插入', exact: true }).click()
  await expect(workbench.getByRole('button', { name: '插入链接', exact: true })).toBeDisabled()
  await expect(workbench.getByRole('button', { name: '表单工具', exact: true })).toBeEnabled()
  await openPdfToolTab(workbench, '表单')
  await expect(workbench.getByRole('button', { name: '设计表单' })).toBeHidden()
  await workbench.getByRole('button', { name: '开始填写' }).click()
  const name = viewport.locator('.pdf-form-editor').getByRole('textbox', { name: 'Name' })
  await name.fill('Reader entered data')
  await workbench.getByRole('button', { name: '结束填写' }).click()
  await expect.poll(() => fieldValues(page)).toMatchObject({ Name: { kind: 'text', text: 'Reader entered data' } })

  await workbench.getByRole('tab', { name: '批注', exact: true }).click()
  await workbench.getByRole('button', { name: '添加便签' }).click()
  await viewport.press('Enter')
  const note = page.getByRole('dialog', { name: '添加便签' })
  await note.getByRole('textbox', { name: '批注内容' }).fill('Reader annotation')
  await note.getByRole('button', { name: /^应\s*用$/ }).click()
  await expect(note).toBeHidden()
  await expect.poll(async () => (await pageAnnotations(page)).map(annotation => annotation.content)).toEqual(['Reader annotation'])
  const saving = page.waitForEvent('download')
  await viewport.press('ControlOrMeta+s')
  await reopenPdfDownload(page, await saving, 'reader')
  expect(await pdfPermissions(page)).toMatchObject({ permissions: { owner: false, copy: false, modify: false }, save: true })
  expect(await fieldValues(page)).toMatchObject({ Name: { kind: 'text', text: 'Reader entered data' } })
  expect((await pageAnnotations(page)).map(annotation => annotation.content)).toEqual(['Reader annotation'])
})

async function scannedPdfFixture(page: Page): Promise<Buffer> {
  const inputs = ['BLUE ENGINE', 'ORANGE HARBOR']
  const width = 1000, height = 440
  const jpegs = await page.evaluate(({ inputs, width, height }) => inputs.map(text => {
    const canvas = document.createElement('canvas')
    canvas.width = width
    canvas.height = height
    const context = canvas.getContext('2d')!
    context.fillStyle = 'white'
    context.fillRect(0, 0, width, height)
    context.fillStyle = 'black'
    context.font = 'bold 72px Arial'
    context.fillText(text, 95, 235)
    return canvas.toDataURL('image/jpeg', .96).split(',')[1]!
  }), { inputs, width, height })
  const image = (base64: string): string => {
    const bytes = Buffer.from(base64, 'base64')
    return `<< /Type /XObject /Subtype /Image /Width ${width} /Height ${height} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${bytes.length} >>\nstream\n${bytes.toString('latin1')}\nendstream`
  }
  const drawing = 'q 360 0 0 158.4 0 0 cm /Scan Do Q'
  return encodedPdf([
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 /MediaBox [0 0 360 158.4] >>',
    '<< /Type /Page /Parent 2 0 R /Resources << /XObject << /Scan 6 0 R >> >> /Contents 5 0 R >>',
    '<< /Type /Page /Parent 2 0 R /Resources << /XObject << /Scan 7 0 R >> >> /Contents 5 0 R >>',
    `<< /Length ${drawing.length} >>\nstream\n${drawing}\nendstream`,
    ...jpegs.map(image),
  ])
}

test('PDF OCR recognizes one image-only page locally and keeps the searchable result through undo and native reopening', async ({ page }) => {
  await openSource(page, await scannedPdfFixture(page))
  expect(await pdfPagesText(page)).toEqual(['', ''])
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await workbench.getByRole('button', { name: '识别文字', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '识别 PDF 文字' })
  await expect(dialog.getByRole('checkbox', { name: '英语' })).toBeChecked()
  await dialog.getByRole('combobox', { name: '识别页码' }).click()
  await page.getByRole('option', { name: '指定页码' }).click()
  const recognize = dialog.getByRole('button', { name: '生成可搜索文字' })
  await recognize.click()
  await expect(dialog.getByRole('alert')).toContainText('请输入要识别的页码范围。')
  await dialog.getByRole('textbox', { name: '页码', exact: true }).fill('2')
  await recognize.click()
  await expect(dialog).toBeHidden({ timeout: 30_000 })
  await expect(viewport).toBeFocused()
  expect(await pdfPagesText(page)).toEqual(['', expect.stringMatching(/ORANGE\s+HARBOR/i)])
  await viewport.press('ControlOrMeta+f')
  const find = workbench.getByRole('search', { name: 'PDF 查找' })
  await find.getByRole('textbox', { name: '在 PDF 中查找' }).fill('HARBOR')
  await expect(find.getByText('1 / 1', { exact: true })).toBeVisible()
  await expect(viewport).toHaveAccessibleName('PDF 第 2 页，共 2 页')
  await viewport.press('ControlOrMeta+z')
  await expect.poll(() => pdfPagesText(page)).toEqual(['', ''])
  await viewport.press('ControlOrMeta+y')
  await expect.poll(() => pdfPagesText(page)).toEqual(['', expect.stringMatching(/ORANGE\s+HARBOR/i)])
  await saveAndReopenPdf(page, viewport)
  expect(await pdfPagesText(page)).toEqual(['', expect.stringMatching(/ORANGE\s+HARBOR/i)])
})

test('PDF OCR isolates each selected raster and applies results in document coordinates', async ({ page }) => {
  await openSource(page)
  const outcome = await evaluateWorkbench(page, async ({ studio, officeAPI }) => {
    const entry = performance.getEntriesByType('resource').find(({ name }) => /\/api\/office-platform-services\.ts(?:\?|$)/.test(name))!
    const { OFFICE_PLATFORM_SERVICES } = await import(entry.name) as typeof import('../../packages/office-studio/src/api/office-platform-services')
    const pdf = officeAPI.getActivePdf()!
    const rotated = pdf.getPageByIndex(1)!.rotate(90)
    const [first, second] = pdf.getPages()
    const before = pdf.getRevision()
    const renderRequests: unknown[] = []
    const progress: number[][] = []
    const rasterSizes: number[][] = []
    const registration = studio.provideService(OFFICE_PLATFORM_SERVICES.pdfOcr, () => ({
      async recognize(png) {
        const image = await createImageBitmap(png)
        rasterSizes.push([image.width, image.height])
        image.close()
        return [{ text: rasterSizes.length === 1 ? 'SECOND SCAN' : 'FIRST SCAN',
          x: .15, y: .2, width: .3, height: .1, line: 0, order: 0 }]
      },
      dispose() {},
    }))
    const send = Worker.prototype.postMessage
    Worker.prototype.postMessage = function (this: Worker, message: unknown, options?: StructuredSerializeOptions | Transferable[]) {
      const input = message as { type?: string; plan: { sourceIndex: number; rotation: number }[]; output: { format: string; pages: { sourceIndex: number; pageNumber: number }[] } }
      if (input?.type === 'download' && input.output.format === 'png') {
        renderRequests.push({ plan: input.plan.map(({ sourceIndex, rotation }) => [sourceIndex, rotation]),
          output: input.output.pages.map(({ sourceIndex, pageNumber }) => [sourceIndex, pageNumber]) })
      }
      Reflect.apply(send, this, options === undefined ? [message] : [message, options])
    }
    try {
      const recognized = await pdf.recognizeText({ pageIds: [second!.id, first!.id], dpi: 72,
        onProgress: (done, total) => progress.push([done, total]) })
      return { rotated, recognized, revisionDelta: pdf.getRevision() - before, renderRequests, rasterSizes, progress }
    } finally {
      Worker.prototype.postMessage = send
      registration.dispose()
    }
  })
  expect(outcome).toEqual({ rotated: true, recognized: true, revisionDelta: 1,
    renderRequests: [{ plan: [[1, 90]], output: [[0, 1]] }, { plan: [[0, 0]], output: [[0, 1]] }],
    rasterSizes: [[300, 360], [240, 320]], progress: [[1, 2], [2, 2]] })
  expect(await pdfPagesText(page)).toEqual([expect.stringMatching(/FIRST\s+SCAN/u), expect.stringMatching(/SECOND\s+SCAN/u)])
})

test('replacing the OCR provider aborts its pending raster recognition without publishing text', async ({ page }) => {
  await openSource(page)
  const outcome = await evaluateWorkbench(page, async ({ studio, officeAPI }) => {
    const entry = performance.getEntriesByType('resource').find(({ name }) => /\/api\/office-platform-services\.ts(?:\?|$)/.test(name))!
    const { OFFICE_PLATFORM_SERVICES } = await import(entry.name) as typeof import('../../packages/office-studio/src/api/office-platform-services')
    const pdf = officeAPI.getActivePdf()!, before = pdf.getRevision()
    let began!: () => void
    const started = new Promise<void>(resolve => { began = resolve })
    let disposed = 0
    const registration = studio.provideService(OFFICE_PLATFORM_SERVICES.pdfOcr, () => ({
      recognize(_png, signal) {
        return new Promise((_, reject) => {
          signal.addEventListener('abort', () => reject(signal.reason), { once: true })
          began()
        })
      },
      dispose() { disposed++ },
    }))
    try {
      const result = pdf.recognizeText({ pageIds: [pdf.getPages()[0]!.id], dpi: 72 }).catch(error => (error as Error).name)
      await Promise.race([started, result.then(() => { throw new Error('OCR finished before the provider received a raster') })])
      const replacement = studio.provideService(OFFICE_PLATFORM_SERVICES.pdfOcr, () => ({ recognize: async () => [], dispose() {} }))
      try { return { result: await result, disposed, revision: pdf.getRevision() - before, available: pdf.canRecognizeText() } }
      finally { replacement.dispose() }
    } finally { registration.dispose() }
  })
  expect(outcome).toEqual({ result: 'AbortError', disposed: 1, revision: 0, available: true })
})

test('PDF OCR passes the selected languages to a registered recognizer and cancels without publishing a partial change', async ({ page }) => {
  await openSource(page, await scannedPdfFixture(page))
  const before = await pdfSanitizeState(page)
  await evaluateWorkbench(page, async ({ studio }) => {
    const entry = performance.getEntriesByType('resource').find(({ name }) => /\/api\/office-platform-services\.ts(?:\?|$)/.test(name))
    if (!entry) throw new Error('Missing the workbench platform service registry')
    const services = await import(entry.name) as typeof import('../../packages/office-studio/src/api/office-platform-services')
    const probe: string[] = []
    Object.assign(window, { pdfOcrProbe: probe })
    studio.provideService(services.OFFICE_PLATFORM_SERVICES.pdfOcr, ({ languages, dpi }) => ({
      recognize(file, signal) {
        probe.push(`${languages.join('+')}:${dpi}:${file.type}`)
        return new Promise((resolve, reject) => {
          const onAbort = () => { probe.push('abort'); reject(signal.reason) }
          if (signal.aborted) onAbort()
          else signal.addEventListener('abort', onAbort, { once: true })
        })
      },
      dispose() { probe.push('dispose') },
    }))
  })
  const progress = () => page.evaluate(() => (window as Window & { pdfOcrProbe?: string[] }).pdfOcrProbe)
  const workbench = page.locator('.pdf-workbench')
  const viewport = workbench.getByRole('region', { name: /^PDF 第/ })
  await workbench.getByRole('button', { name: '识别文字', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '识别 PDF 文字' })
  await dialog.getByRole('checkbox', { name: '简体中文' }).check()
  await dialog.getByRole('combobox', { name: '识别页码' }).click()
  await page.getByRole('option', { name: '全部页面' }).click()
  await dialog.getByRole('button', { name: '生成可搜索文字' }).click()
  await expect(dialog.getByRole('status')).toContainText('已识别 0 / 2 页')
  await expect.poll(progress).toEqual(['eng+chi_sim:200:image/png'])
  await dialog.getByRole('button', { name: '取消识别' }).click()
  await expect(dialog).toBeHidden()
  await expect(viewport).toBeFocused()
  await expect.poll(progress).toEqual(['eng+chi_sim:200:image/png', 'abort', 'dispose'])
  expect(await pdfSanitizeState(page)).toEqual(before)
  // Revoking just one output mode cancels its in-flight recognizer even while
  // the other mode keeps the overall OCR feature available.
  await workbench.getByRole('button', { name: '识别文字', exact: true }).click()
  await dialog.getByRole('button', { name: '生成可搜索文字' }).click()
  await expect.poll(async () => (await progress())?.length).toBe(4)
  const modes = await evaluateWorkbench(page, ({ studio, officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    studio.acquireCommandLock(['pdf.command.recognize-text'], { id: 'editable-only', message: '仅可导出可编辑副本' }, { unitId: pdf.getId() })
    return [pdf.canRecognizeText(), pdf.canExportEditableOcr()]
  })
  expect(modes).toEqual([false, true])
  await expect(dialog).toBeHidden()
  await expect.poll(async () => (await progress())?.slice(-2)).toEqual(['abort', 'dispose'])
  await expect(workbench.getByRole('button', { name: '识别文字', exact: true })).toBeEnabled()
  expect(await pdfSanitizeState(page)).toEqual(before)
  expect(await pdfPagesText(page)).toEqual(['', ''])
})


test('PDF object state survives saving and can be restored through page properties', async ({ page }) => {
  await openSource(page)
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, first = pdf.getPageByIndex(0)!
    first.insertTextBox({ id: 'recover-me', index: 0, text: 'recoverable', width: 110, height: 32 })
    studio.executeCommandSync('pdf.ui.object-properties', { unitId: pdf.getId(), value: 'open' })
  })
  const panel = workbench.getByRole('complementary', { name: 'PDF 对象属性' })
  const visible = panel.getByRole('checkbox', { name: '显示对象' })
  const locked = panel.getByRole('checkbox', { name: '锁定对象' })
  await visible.uncheck()
  await locked.check()
  const state = () => evaluateWorkbench(page, ({ officeAPI }) => {
    const item = officeAPI.getActivePdf()!.getPageByIndex(0)!.getContentObjects().find(item => item.id === 'recover-me')!
    return [item.visible, item.locked, item.text]
  })
  await expect.poll(state).toEqual([false, true, 'recoverable'])
  await panel.getByRole('button', { name: '关闭对象属性' }).click()
  await saveAndReopenPdf(page, viewport)
  await expect.poll(state).toEqual([false, true, 'recoverable'])
  const ordinal = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!
    studio.executeCommandSync('pdf.ui.object-properties', { unitId: pdf.getId(), value: 'open' })
    return pdf.getPageByIndex(0)!.getContentObjects().findIndex(item => item.id === 'recover-me') + 1
  })
  await panel.getByRole('combobox', { name: '本页对象' }).click()
  await page.locator('.ant-select-dropdown:visible').getByText(`${ordinal}. 文本框 · 已隐藏 · 已锁定`, { exact: true }).click()
  await locked.uncheck()
  await visible.check()
  await expect.poll(state).toEqual([true, false, 'recoverable'])
})

test('a hidden locked PDF note can be recovered from the panel after native save and reopen', async ({ page }) => {
  await openSource(page)
  const viewport = page.locator('.pdf-workbench .pdf-viewport')
  const showPanel = () => evaluateWorkbench(page, ({ officeAPI, studio }) =>
    studio.executeCommandSync('pdf.ui.annotation-panel', { unitId: officeAPI.getActivePdf()!.getId(), value: 'open' }))
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.addAnnotation({
    kind: 'text', bounds: [.1, .1, .2, .2], content: 'recoverable-note',
  }))
  await showPanel()
  const article = page.locator('.pdf-annotation-panel article').filter({ hasText: 'recoverable-note' })
  const action = (name: string) => article.getByRole('button', { name, exact: true })
  await action('锁定批注').click()
  await action('隐藏批注').click()
  await expect(action('编辑批注')).toBeDisabled()
  await saveAndReopenPdf(page, viewport)
  await showPanel()
  await expect(action('删除批注')).toBeDisabled()
  await action('显示批注').click()
  await expect(action('回复便签')).toBeDisabled()
  await action('解锁批注').click()
  await expect(action('编辑批注')).toBeEnabled()
  await saveAndReopenPdf(page, viewport)
  await showPanel()
  await expect(action('隐藏批注')).toBeEnabled()
  await expect(action('锁定批注')).toBeEnabled()
})

test('cleaning editable crop pixels is opt-in and preserves the original document and crop', async ({ page }) => {
  await openSource(page)
  expect(await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    const canvas = document.createElement('canvas')
    canvas.width = 4; canvas.height = 1
    const paint = canvas.getContext('2d')!
    paint.fillStyle = '#ff0000'; paint.fillRect(0, 0, 4, 1)
    paint.fillStyle = '#008000'; paint.fillRect(1, 0, 2, 1)
    const input = target.newImage('cropped-copy').setSource(canvas.toDataURL('image/png')).setSize(120, 30)
      .setCrop({ left: 30, top: 0, right: 90, bottom: 30 }).build()
    await target.insertImage(input)
    const revision = pdf.getRevision()
    const copy = await officeAPI.openPdf(await pdf.sanitizePdf({ croppedImagePixels: true }), { makeCurrent: false })
    const ordinary = await officeAPI.openPdf(await pdf.sanitizePdf({ metadata: true }), { makeCurrent: false })
    const read = async (doc: typeof pdf) => {
      const image = doc.getPageByIndex(0)!.getImages().find(item => item.getId() === 'cropped-copy')!
      const bitmap = await createImageBitmap(await image.getSource())
      try {
        paint.clearRect(0, 0, 4, 1); paint.drawImage(bitmap, 0, 0)
        return Array.from(paint.getImageData(0, 0, 4, 1).data)
      } finally { bitmap.close() }
    }
    const original = await read(pdf)
    return { kept: original.join() === (await read(ordinary)).join(), pixels: await read(copy),
      originalLeft: original[0], stable: pdf.getRevision() === revision,
      crop: copy.getPageByIndex(0)!.getImages().find(item => item.getId() === 'cropped-copy')!.getCrop() }
  })).toEqual({ kept: true, stable: true, originalLeft: 255, crop: [.25, 0, .75, 1],
    pixels: [0, 0, 0, 255, 0, 128, 0, 255, 0, 128, 0, 255, 0, 0, 0, 255] })
})

test('a raw base64 image retains its type, pixels and crop after a native PDF round trip', async ({ page }) => {
  await openSource(page)
  const source = (await pngPdfFixture(page, 16, 12)).toString('base64')
  await evaluateWorkbench(page, async ({ officeAPI }, source) => {
    const target = officeAPI.getActivePdf()!.getPageByIndex(0)!
    const info = target.newImage('raw-embedded').setSource(source).setSize(120, 90)
      .setCrop({ left: 30, top: 0, right: 90, bottom: 90 }).build()
    await target.insertImage(info)
  }, source)
  await saveAndReopenPdf(page, page.locator('.pdf-workbench .pdf-viewport'))
  expect(await evaluateWorkbench(page, async ({ officeAPI }) => {
    const image = officeAPI.getActivePdf()!.getPageByIndex(0)!.getImages().find(item => item.getId() === 'raw-embedded')!
    const bitmap = await createImageBitmap(await image.getSource())
    try { return { width: bitmap.width, height: bitmap.height, crop: image.getCrop(), sourceType: image.getImageSourceType() } }
    finally { bitmap.close() }
  })).toEqual({ width: 16, height: 12, crop: [.25, 0, .75, 1], sourceType: 'BASE64' })
})

test('annotation ordering survives a native round trip with a later insertion below imported notes', async ({ page }) => {
  await openSource(page)
  const viewport = page.locator('.pdf-workbench .pdf-viewport')
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    for (const content of ['layer-first', 'layer-last']) target.addAnnotation({ kind: 'text', bounds: [.1, .1, .2, .2], content })
    studio.executeCommandSync('pdf.ui.annotation-panel', { unitId: pdf.getId() })
  })
  const row = page.locator('.pdf-annotation-panel article').filter({ hasText: 'layer-first' })
  await row.getByRole('button', { name: '批注层序' }).click()
  await page.getByRole('menuitem', { name: '置于顶层' }).click()
  const order = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!
    .getAnnotations().map(item => item.content))
  await expect.poll(order).toEqual(['layer-last', 'layer-first'])
  await saveAndReopenPdf(page, viewport)
  await expect.poll(order).toEqual(['layer-last', 'layer-first'])
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const target = officeAPI.getActivePdf()!.getPageByIndex(0)!
    target.addAnnotation({ kind: 'text', bounds: [.1, .1, .2, .2], content: 'layer-new' }, { index: 0 })
  })
  await saveAndReopenPdf(page, viewport)
  await expect.poll(order).toEqual(['layer-new', 'layer-last', 'layer-first'])
})


test('markup panel transforms survive native save, reopen and a second edit', async ({ page }) => {
  await openSource(page)
  const viewport = page.locator('.pdf-workbench .pdf-viewport')
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!
    pdf.getPageByIndex(0)!.insertAnnotation({ id: 'rotating-mark', annotationType: 'highlight', left: 64, top: 64, width: 60, height: 20 })
    studio.executeCommandSync('pdf.ui.annotation-panel', { unitId: pdf.getId(), value: 'open' })
  })
  const button = page.locator('[data-pdf-annotation-id="rotating-mark"]').getByRole('button', { name: '批注旋转与翻转' })
  await button.click()
  await page.getByRole('menuitem', { name: '向右旋转 90°' }).click()
  const transform = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!
    .getElementById('rotating-mark')!.getTransform())
  await expect.poll(async () => (await transform()).rotation).toBe(90)
  await button.click()
  await page.getByRole('menuitem', { name: '水平翻转' }).click()
  await expect.poll(async () => (await transform()).flipX).toBe(true)
  await saveAndReopenPdf(page, viewport)
  const restored = await transform()
  expect(restored).toMatchObject({ rotation: 90, flipX: true, flipY: false })
  expect(restored.width).toBeCloseTo(60)
  expect(restored.height).toBeCloseTo(20)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.getActivePdf()!.getPageByIndex(0)!.getElementById('rotating-mark')!.setRotation(0)
  })
  await saveAndReopenPdf(page, viewport)
  expect(await transform()).toMatchObject({ rotation: 0, flipX: true })
})


test('the annotation style dialog edits an independent dashed outline without changing the fill', async ({ page }) => {
  await openSource(page)
  const viewport = page.locator('.pdf-workbench .pdf-viewport')
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!
    pdf.getPageByIndex(0)!.insertAnnotation({ id: 'outline', annotationType: 'highlight', markup: { color: '#ffff00', opacity: .4 } })
    studio.executeCommandSync('pdf.ui.annotation-panel', { unitId: pdf.getId(), value: 'open' })
  })
  await page.locator('[data-pdf-annotation-id="outline"]').getByRole('button', { name: '编辑批注' }).click()
  const dialog = page.getByRole('dialog', { name: '编辑高亮' })
  await dialog.getByRole('checkbox', { name: '自定义描边' }).check()
  await dialog.getByRole('checkbox', { name: '沿用批注不透明度' }).uncheck()
  await dialog.getByRole('spinbutton', { name: '描边不透明度' }).fill('75')
  await dialog.getByRole('textbox', { name: '虚线长度' }).fill('4 2')
  await dialog.getByRole('button', { name: /^应\s*用$/ }).click()
  await expect(dialog).toBeHidden()
  await saveAndReopenPdf(page, viewport)
  const restored = await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!
    .getAnnotationElements().find(mark => mark.getId() === 'outline')!.getStyle())
  expect(restored).toMatchObject({ fill: { color: '#ffff00' }, stroke: { opacity: .75, dash: [4, 2] } })
  expect(restored.opacity).toBeCloseTo(.4)
})

test('Canvas annotation controls resize once, preserve mirror on nudge and survive undo and reopening', async ({ page }) => {
  await openSource(page)
  const viewport = page.locator('.pdf-workbench .pdf-viewport'), paper = viewport.locator(activePaperSelector)
  expect(await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, first = pdf.getPageByIndex(0)!
    if (!studio.executeCommandSync('pdf.ui.select-text', { unitId: pdf.getId() })) return false
    const mark = first.insertAnnotation({ id: 'canvas-mark', annotationType: 'underline', left: 64, top: 90, width: 72, height: 30 })
    mark.setTransform({ ...mark.getTransform(), flipX: true })
    return studio.executeCommandSync('pdf.ui.select-annotation', { unitId: pdf.getId(), pageId: first.getId(), value: mark.getId(), openPanel: false })
  })).toBe(true)
  const transform = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!
    .getAnnotationElements().find(item => item.getId() === 'canvas-mark')!.getTransform())
  await expect(paper).toHaveAttribute('data-pdf-annotation-controls', /bottom-right/)
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const handle = await paper.evaluate(element => {
    const rect = element.getBoundingClientRect(), controls = JSON.parse(element.getAttribute('data-pdf-annotation-controls')!)
    const right = controls.resize.find((item: { handle: string }) => item.handle === 'right')
    return { x: rect.left + right.x, y: rect.top + right.y }
  })
  await page.mouse.move(handle.x, handle.y); await page.mouse.down()
  await page.mouse.move(handle.x + 25, handle.y, { steps: 4 })
  await expect(paper).toHaveAttribute('data-pdf-annotation-preview', /canvas-mark/)
  expect((await transform()).width).toBeCloseTo(72)
  await page.mouse.up()
  await expect.poll(async () => (await transform()).width).toBeGreaterThan(72)
  await expect(paper).not.toHaveAttribute('data-pdf-annotation-preview', /canvas-mark/)
  const resized = await transform()
  await viewport.focus(); await page.keyboard.press('Shift+ArrowRight')
  await expect.poll(async () => (await transform()).left).toBeGreaterThan(resized.left)
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.undo())
  expect((await transform()).left).toBeCloseTo(resized.left)
  await saveAndReopenPdf(page, viewport)
  const saved = await transform()
  expect(saved.width).toBeCloseTo(resized.width)
  expect(saved.flipX).toBe(true)
})


test('annotation raster preview uses annotate permission and never persists transient geometry', async ({ page }) => {
  await page.goto('/')
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.createPdf({ width: 320, height: 480 }), target = pdf.getPageByIndex(0)!
    try {
      const mark = target.insertAnnotation({ id: 'draft-ink-mark', annotationType: 'underline', left: 32, top: 80, width: 70, height: 24 })
      const before = mark.getTransform(), revision = pdf.getRevision(), lineWidth = mark.getData().lineWidth
      const originalQuad = mark.getMarkup()!.quadPoints![0]!
      const annotationPreview = { annotationId: mark.getId(), bounds: [.5, .4, .8, .5] as const, angle: 15 }
      const original = await target.render({ dpi: 72 })
      const edit = officeAPI.registerPdfPermissionProvider(pdf.getId(), ({ operation }) => operation !== 'edit')
      const temporary = await target.render({ dpi: 72, annotationPreview }).finally(() => edit.dispose())
      const changed = temporary.pixels.some((value, index) => value !== original.pixels[index])
      const guard = officeAPI.registerPdfPermissionProvider(pdf.getId(), ({ operation }) => operation !== 'annotate')
      const denied = await target.render({ dpi: 36, annotationPreview }).then(() => false, () => true).finally(() => guard.dispose())
      const hidden = await target.render({ annotationPreview, includeAnnotations: false }).then(() => false, () => true)
      const unchanged = JSON.stringify(mark.getTransform()) === JSON.stringify(before) && pdf.getRevision() === revision
      const copy = await officeAPI.openPdf(await pdf.exportPdf(), { makeCurrent: false })
      try {
        const reopened = copy.getPageByIndex(0)!.getAnnotationElements()[0]!
        const saved = reopened.getTransform(), savedQuad = reopened.getMarkup()!.quadPoints![0]!
        const undone = pdf.undo()
        return { changed, denied, hidden, unchanged, before, saved, originalQuad, savedQuad, lineWidth,
          undone, count: target.getAnnotationElements().length }
      } finally { officeAPI.closePdf(copy.getId()) }
    } finally { officeAPI.closePdf(pdf.getId()) }
  })
  expect(result).toMatchObject({ changed: true, denied: true, hidden: true, unchanged: true, undone: true, count: 0 })
  // Native underline Rect includes the half-stroke around the authored QuadPoints.
  expect(result.saved.left).toBeCloseTo(result.before.left - result.lineWidth / 2)
  expect(result.saved.width).toBeCloseTo(result.before.width + result.lineWidth)
  for (const [index, point] of result.originalQuad.entries()) {
    expect(result.savedQuad[index]![0]).toBeCloseTo(point[0])
    expect(result.savedQuad[index]![1]).toBeCloseTo(point[1])
  }
  expect(result.saved.rotation).toBeCloseTo(result.before.rotation)
})


test('a note can rotate from the panel and a reply stays attached after native reopen', async ({ page }) => {
  await openSource(page)
  const viewport = page.locator('.pdf-workbench .pdf-viewport')
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    target.addAnnotation({ kind: 'text', bounds: [.3, .3, .4, .35], content: 'Parent' }, { id: 'root-note' })
    target.addAnnotation({ kind: 'text', bounds: [.3, .3, .4, .35], content: 'Child', parentId: 'root-note' }, { id: 'child-note' })
    studio.executeCommandSync('pdf.ui.annotation-panel', { unitId: pdf.getId(), value: 'open' })
  })
  await page.locator('[data-pdf-annotation-id="root-note"]').getByRole('button', { name: '批注旋转与翻转' }).click()
  await page.getByRole('menuitem', { name: '向右旋转 90°' }).click()
  await saveAndReopenPdf(page, viewport)
  const annotations = await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getAnnotations())
  expect(annotations.find(a => a.id === 'root-note')).toMatchObject({ frame: { angle: 90 }, content: 'Parent' })
  expect(annotations.find(a => a.id === 'child-note')).toMatchObject({ parentId: 'root-note', content: 'Child' })
})


test('annotation panel reorders across page objects, native reopen retains order and hiding leaves content visible', async ({ page }) => {
  await openBlankPdf(page, 320, 480)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const target = officeAPI.getActivePdf()!.getPageByIndex(0)!
    target.insertTextBox({ id: 'stack-text', text: 'Stack order', left: 32, top: 65, width: 130, height: 30 })
    target.insertAnnotation({ id: 'stack-highlight', annotationType: 'highlight', left: 32, top: 65, width: 180, height: 30,
      markup: { color: '#ff0000', opacity: .75 } })
  })
  const viewport = page.locator('.pdf-workbench .pdf-viewport')
  await expect(viewport.locator(activePaperSelector)).toHaveAttribute('aria-busy', 'false')
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    studio.executeCommandSync('pdf.ui.annotation-panel', { unitId: officeAPI.getActivePdf()!.getId(), value: 'open' })
  })
  const order = () => evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getPageByIndex(0)!.getElementOrder().map(slot => slot.layer))
  expect(await order()).toEqual(['content', 'annotation'])
  await page.locator('[data-pdf-annotation-id="stack-highlight"]').getByRole('button', { name: '批注层序' }).click()
  await page.getByRole('menuitem', { name: '下移一层', exact: true }).click()
  await expect.poll(order).toEqual(['annotation', 'content'])
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.undo())
  expect(await order()).toEqual(['content', 'annotation'])
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.redo())
  await saveAndReopenPdf(page, viewport)
  expect(await order()).toEqual(['annotation', 'content'])
  const rendered = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    const shown = await target.render({ dpi: 72 }), hidden = await target.render({ dpi: 72, includeAnnotations: false })
    const removed = target.removeAnnotation(target.getAnnotations()[0]!.id)
    const layers = target.getElementOrder().map(slot => slot.layer)
    const after = await target.render({ dpi: 72 })
    return { removed, layers, different: shown.pixels.some((v, i) => v !== hidden.pixels[i]),
      textVisible: hidden.pixels.some(v => v < 128), same: after.pixels.every((v, i) => v === hidden.pixels[i]), undone: pdf.undo() }
  })
  expect(rendered).toEqual({ removed: true, layers: ['content'], different: true, textVisible: true, same: true, undone: true })
  expect(await order()).toEqual(['annotation', 'content'])
})


test('PDF painted bounds retain fractional authored edges independently of raster resolution', async ({ page }) => {
  await page.goto('/')
  const bounds = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.createPdf({ width: 400, height: 600 }), target = pdf.getPageByIndex(0)!
    target.addContentObject({ kind: 'rectangle', fill: [1, 1, 1], stroke: null, bounds: [.11123, .22341, .51135, .60023] })
    target.insertAnnotation({ annotationType: 'highlight', left: 5, top: 10, width: 50, height: 30 })
    return target.getPaintedBounds()
  })
  for (const [index, edge] of [.11123, .22341, .51135, .60023].entries()) expect(bounds![index]).toBeCloseTo(edge, 8)
})

test('PDF painted destinations measure visible content independently of annotation appearance and retain the native link', async ({ page }) => {
  await openBlankPdf(page, 400, 600)
  const measured = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(0)!
    const empty = await target.getPaintedBounds()
    target.insertTextBox({ text: 'Fit to ink', left: 100, top: 180, width: 130, height: 50 })
    const before = await target.getPaintedBounds()
    target.insertAnnotation({ annotationType: 'highlight', left: 10, top: 20, width: 100, height: 30 })
    const id = pdf.getPages()[0]!.id
    pdf.addLink(id, { x: .04, y: .04, width: .1, height: .08 }, { kind: 'page', pageId: id, destination: { kind: 'fit-bounds' } })
    return { empty, before, after: await target.getPaintedBounds() }
  })
  expect(measured.empty).toBeNull()
  expect(measured.before).toEqual(measured.after)
  expect(measured.before![0]).toBeGreaterThan(.2)
  expect(measured.before![1]).toBeGreaterThan(.25)
  const viewport = page.locator('.pdf-workbench .pdf-viewport')
  await saveAndReopenPdf(page, viewport)
  const paper = viewport.locator(activePaperSelector)
  const initial = (await paper.boundingBox())!.width
  const destination = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, id = pdf.getPages()[0]!.id
    const target = pdf.getLinks(id)[0]!.target
    if (target.kind !== 'page') throw new Error('Expected local link')
    studio.executeCommandSync('pdf.ui.go-to-page', { unitId: pdf.getId(), pageId: id, destination: target.destination })
    return target.destination
  })
  expect(destination).toEqual({ kind: 'fit-bounds' })
  await expect.poll(async () => (await paper.boundingBox())!.width).toBeGreaterThan(initial)
})
