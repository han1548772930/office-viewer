import { expect, test, type Page } from '@playwright/test'
import type { DocumentModel } from '../../packages/office-studio/src/domain/model'
import type { DocumentLayout } from '../../packages/office-studio/src/features/document/layout/document-layout'
import type { DocumentScrollbarGeometry } from '../../packages/office-studio/src/features/document/controllers/document-scrollbar'
import { evaluateWorkbench } from './helpers/workbench-runtime'

// Deferred production Workbench drafts; all execution belongs to the final queue.
const footer = (page: Page) => page.locator('.document-statusbar')
const scroller = (page: Page) => page.locator('.document-scroll').first()
const input = (page: Page) => page.getByRole('textbox', { name: '文档文字输入', exact: true })

async function seed(page: Page, variant: 'classic' | 'grid', flavor = 1) {
  await evaluateWorkbench(page, ({ officeAPI }, { variant, flavor }) => {
    officeAPI.setRibbonType(variant)
    const source = officeAPI.getActiveDocument()!.saveModel(), first = source.blocks[0]!
    const paragraph = (index: number) => ({ ...first, id: `footer-paragraph-${index}`, type: 'paragraph' as const,
      runs: [{ ...first.runs[0]!, id: `footer-run-${index}`, text: `Page ${index} public words` }], metadata: {} })
    const pageBreak = (index: number) => ({ ...first, id: `footer-break-${index}`, type: 'pageBreak' as const, runs: [], metadata: {} })
    const document = officeAPI.createDocument({ ...source, id: `footer-${variant}-${flavor}`,
      blocks: [paragraph(1), pageBreak(1), paragraph(2), pageBreak(2), paragraph(3)],
      metadata: { ...source.metadata, documentFlavor: flavor, documentZoomRatio: 1 } })
    const point = { blockId: document.getModel().blocks[0]!.id, offset: 0 }
    document.setInputSelection({ anchor: point, focus: point })
  }, { variant, flavor })
  await expect(footer(page)).toBeVisible()
  if (flavor === 1) await expect(footer(page).locator('.page-status')).toHaveText('第 1 页，共 3 页')
}

function geometry(page: Page) {
  return scroller(page).evaluate(element => {
    let component = element.__vueParentComponent
    while (component && component.type?.__name !== 'DocumentWorkbench') component = component.parent
    const state = component?.setupState as { model?: DocumentModel; zoom?: number;
      footerLayoutPublication?: { source: DocumentModel; complete: boolean; layout?: DocumentLayout } } | undefined
    const model = state?.model, publication = state?.footerLayoutPublication
    if (!model || !publication?.complete || publication.source !== model || !publication.layout) return null
    return { id: model.id, zoom: state?.zoom ?? 100, scrollTop: element.scrollTop, height: element.clientHeight,
      pages: publication.layout.pages.map(({ index, y, height }) => ({ index, y, height })) }
  })
}

async function scrollToPhysicalPage(page: Page, index: number) {
  const current = await geometry(page), physical = current?.pages[index]
  if (!current || !physical) throw new Error('Expected a current, materialized physical page')
  const top = (physical.y + physical.height / 2) * current.zoom / 100 - current.height / 2
  await scroller(page).evaluate((element, top) => { element.scrollTop = top }, top)
}

function canvasScrollbars(page: Page) {
  return scroller(page).evaluate(element => {
    let component = element.__vueParentComponent
    while (component && component.type?.__name !== 'DocumentCanvasViewport') component = component.parent
    const state = component?.setupState as { documentScrollbars?: { geometry: () => DocumentScrollbarGeometry } } | undefined
    const rect = element.getBoundingClientRect()
    return { bars: state?.documentScrollbars?.geometry(), left: rect.left, top: rect.top,
      scrollHeight: element.scrollHeight, height: element.clientHeight }
  })
}

async function beginPageDrag(page: Page, index: number) {
  const physical = await geometry(page), scrollbar = await canvasScrollbars(page), bar = scrollbar.bars?.vertical
  const target = physical?.pages[index]
  if (!physical || !target || !bar?.thumb) throw new Error('Expected the current materialized page and actual Canvas scrollbar')
  const x = scrollbar.left + bar.thumb.x + bar.thumb.width / 2
  const y = scrollbar.top + bar.thumb.y + bar.thumb.height / 2
  const top = (target.y + target.height / 2) * physical.zoom / 100 - physical.height / 2
  const limit = scrollbar.scrollHeight - scrollbar.height
  const destination = scrollbar.top + Math.max(0, Math.min(1, top / limit)) * bar.travel + bar.thumb.height / 2
  await page.mouse.move(x, y); await page.mouse.down()
  await page.mouse.move(x, destination, { steps: 8 })
}

function contentState(page: Page) {
  return evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const document = officeAPI.getActiveDocument()!, unit = studio.editor.history.units[document.id]
    const state = document.getInputState()
    return JSON.parse(JSON.stringify({ blocks: document.getModel().blocks, revision: document.getModelRevision(),
      undo: unit?.undo.length ?? 0, redo: unit?.redo.length ?? 0, dirty: studio.editor.history.isDirty(document.id), location: state?.location }))
  })
}

test.beforeEach(async ({ page }) => {
  await page.setViewportSize({ width: 1800, height: 1000 })
  page.on('pageerror', error => console.error(error.stack ?? error.message))
  await page.goto('/')
  await page.getByRole('tab', { name: '文档', exact: true }).click()
  await expect(page.getByRole('region', { name: '文档画布编辑区', exact: true })).toBeVisible()
})

for (const variant of ['classic', 'grid'] as const) {
  test(`${variant} real Canvas thumb dragging shows the physical page and settles Footer only after release`, async ({ page }) => {
    await seed(page, variant)
    const title = page.getByRole('button', { name: '重命名当前文件', exact: true })
    await title.focus()
    const before = await contentState(page)
    await beginPageDrag(page, 1)
    const hint = page.getByRole('tooltip').filter({ hasText: /^第 2 页$/u })
    await expect(hint).toBeVisible()
    await expect(footer(page).locator('.page-status')).toHaveText('第 1 页，共 3 页')
    await expect(title).toBeFocused()
    await page.mouse.up()
    await expect(footer(page).locator('.page-status')).toHaveText('第 2 页，共 3 页')
    await expect(hint).toBeHidden({ timeout: 3000 })
    await expect(title).toBeFocused()
    expect(await contentState(page)).toEqual(before)
  })

  test(`${variant} native scroll and Footer page navigation share the physical page without changing selection/history`, async ({ page }) => {
    await seed(page, variant)
    const previous = footer(page).getByRole('button', { name: '上一页', exact: true })
    const next = footer(page).getByRole('button', { name: '下一页', exact: true })
    const before = await contentState(page)
    await expect(previous).toBeDisabled(); await expect(next).toBeEnabled()
    await scrollToPhysicalPage(page, 1)
    await expect(footer(page).locator('.page-status')).toHaveText('第 2 页，共 3 页')
    await next.click()
    await expect(footer(page).locator('.page-status')).toHaveText('第 3 页，共 3 页')
    await expect(next).toBeDisabled()
    await previous.click()
    await expect(footer(page).locator('.page-status')).toHaveText('第 2 页，共 3 页')
    await previous.click()
    await expect(footer(page).locator('.page-status')).toHaveText('第 1 页，共 3 页')
    await expect(previous).toBeDisabled()
    expect(await contentState(page)).toEqual(before)
  })

  test(`${variant} Footer zoom preserves the viewport center and its physical page and persists in the public snapshot`, async ({ page }) => {
    await seed(page, variant)
    await scrollToPhysicalPage(page, 1)
    await expect(footer(page).locator('.page-status')).toHaveText('第 2 页，共 3 页')
    const before = await geometry(page), content = await contentState(page)
    if (!before) throw new Error('Expected the current document geometry')
    const center = (before.scrollTop + before.height / 2) / (before.zoom / 100)
    const zoom = footer(page).getByRole('textbox', { name: '文档缩放', exact: true })
    await zoom.focus(); await zoom.fill('150%'); await zoom.press('Enter')
    await expect(zoom).toHaveValue('150%')
    await expect(footer(page).locator('.page-status')).toHaveText('第 2 页，共 3 页')
    await expect.poll(async () => {
      const current = await geometry(page)
      return current ? Math.abs((current.scrollTop + current.height / 2) / (current.zoom / 100) - center) : Infinity
    }).toBeLessThan(2)
    expect(await contentState(page)).toEqual(content)
    expect(await evaluateWorkbench(page, ({ officeAPI }) => {
      const source = officeAPI.getActiveDocument()!, ratio = source.getZoomRatio()
      const document = officeAPI.createDocument({ ...source.saveModel(), id: 'footer-snapshot-zoom' })
      return { ratio, restored: document.getZoomRatio(), blocks: document.getModel().blocks }
    })).toEqual({ ratio: 1.5, restored: 1.5, blocks: content.blocks })
    await expect(footer(page).getByRole('textbox', { name: '文档缩放', exact: true })).toHaveValue('150%')
  })

  test(`${variant} IME keeps the known current page, hides an unsettled total and blocks Footer view actions`, async ({ page }) => {
    await seed(page, variant)
    const before = await contentState(page)
    await input(page).focus()
    await input(page).dispatchEvent('compositionstart', { data: '' })
    await expect(footer(page).locator('.page-status')).toHaveText('第 1 页')
    await expect(footer(page).getByRole('button', { name: '下一页', exact: true })).toBeDisabled()
    await expect(footer(page).getByRole('textbox', { name: '文档缩放', exact: true })).toBeDisabled()
    await expect(footer(page).getByRole('slider', { name: '缩放比例', exact: true })).toHaveAttribute('aria-disabled', 'true')
    await input(page).dispatchEvent('compositionend', { data: '' })
    await expect(footer(page).locator('.page-status')).toHaveText('第 1 页，共 3 页')
    await expect(footer(page).getByRole('button', { name: '下一页', exact: true })).toBeEnabled()
    expect(await contentState(page)).toEqual(before)
  })
}

test('a replacement document cancels a captured Canvas thumb and its page hint', async ({ page }) => {
  await seed(page, 'grid'); await beginPageDrag(page, 1)
  await expect(page.getByRole('tooltip').filter({ hasText: /^第 2 页$/u })).toBeVisible()
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const source = officeAPI.getActiveDocument()!.saveModel()
    officeAPI.createDocument({ ...source, id: 'footer-replaced-during-drag', blocks: source.blocks.slice(0, 1) })
  })
  const title = page.getByRole('button', { name: '重命名当前文件', exact: true })
  await title.focus(); await page.mouse.up()
  await expect(footer(page).locator('.page-status')).toHaveText('第 1 页，共 1 页')
  await expect(page.getByRole('tooltip').filter({ hasText: /^第 2 页$/u })).toBeHidden()
  await expect(title).toBeFocused()
  expect(await scroller(page).evaluate(element => element.hasPointerCapture(1))).toBe(false)
})

test('independent note inspection suppresses physical page controls and returning to body restores them', async ({ page }) => {
  await seed(page, 'grid')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const source = officeAPI.getActiveDocument()!.saveModel(), paragraph = source.blocks[0]!
    const document = officeAPI.createDocument({ ...source, id: 'footer-inspection', footnotes: {
      orphan: { id: 'orphan', text: 'Independent note', referenceBlockId: '', referenceRunId: '',
        content: { blocks: [{ ...paragraph, id: 'footer-orphan-paragraph', runs: [{ ...paragraph.runs[0]!, id: 'footer-orphan-run', text: 'Independent note' }] }] } },
    } })
    const point = { blockId: paragraph.id, offset: 0 }
    document.setInputSelection({ anchor: point, focus: point })
  })
  await expect(footer(page).locator('.page-status')).toHaveText('第 1 页，共 3 页')
  const before = await contentState(page)
  await page.getByRole('tab', { name: /^引\s*用$/u }).click()
  await page.getByRole('button', { name: '管理脚注和尾注', exact: true }).click()
  await page.getByRole('dialog', { name: '脚注和尾注', exact: true }).locator('[data-document-note-edit="footnote:orphan"]').click()
  const inspection = page.locator('[data-document-content-inspection]')
  await expect(inspection).toBeVisible()
  await expect(footer(page).locator('.page-status')).toHaveCount(0)
  await expect(footer(page).getByRole('button', { name: '下一页', exact: true })).toBeDisabled()
  await inspection.getByRole('button', { name: '返回正文', exact: true }).click()
  await expect(inspection).toBeHidden()
  await expect(footer(page).locator('.page-status')).toHaveText('第 1 页，共 3 页')
  await expect(footer(page).getByRole('button', { name: '下一页', exact: true })).toBeEnabled()
  expect(await contentState(page)).toEqual(before)
})

test('revoking document view closes the real statistics popup and suppresses Footer until permission returns', async ({ page }) => {
  await seed(page, 'grid')
  await footer(page).getByRole('button', { name: '查看文档统计', exact: true }).click()
  await expect(page.getByLabel('文档统计', { exact: true }).filter({ has: page.locator('dt') })).toBeVisible()
  await evaluateWorkbench(page, ({ officeAPI, studio }) => officeAPI.getActiveDocument()!.setPermissionRules([
    { id: 'footer-deny-document-view', scope: 'document', action: 'view', effect: 'deny', userIds: [studio.currentUserId] },
  ]))
  await expect(footer(page)).toBeHidden()
  await expect(page.locator('.document-statistics-rows')).toBeHidden()
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.setPermissionRules([]))
  await expect(footer(page)).toBeVisible()
  await expect(footer(page).locator('.page-status')).toHaveText('第 1 页，共 3 页')
  await expect(page.locator('.document-statistics-rows')).toBeHidden()
})

test('a document replacement cancels the prior scroll page publication and preserves the new title focus', async ({ page }) => {
  await seed(page, 'grid')
  const before = await geometry(page)
  if (!before) throw new Error('Expected the current document geometry')
  await evaluateWorkbench(page, ({ officeAPI }, before) => {
    const element = document.querySelector<HTMLElement>('.document-scroll')!
    element.scrollTop = before.pages[1]!.y
    const source = officeAPI.getActiveDocument()!.saveModel()
    officeAPI.createDocument({ ...source, id: 'footer-new-owner', blocks: source.blocks.slice(0, 1) })
  }, before)
  const title = page.getByRole('button', { name: '重命名当前文件', exact: true })
  await title.focus()
  await expect(footer(page).locator('.page-status')).toHaveText('第 1 页，共 1 页')
  await expect.poll(async () => (await geometry(page))?.id).toBe('footer-new-owner')
  await expect(title).toBeFocused()
})

test('modern Docs retain text statistics and zoom while physical page controls stay absent', async ({ page }) => {
  await seed(page, 'grid', 2)
  await expect(footer(page).locator('.page-status')).toHaveCount(0)
  await expect(footer(page).getByRole('button', { name: '上一页', exact: true })).toHaveCount(0)
  await expect(footer(page).getByRole('button', { name: '下一页', exact: true })).toHaveCount(0)
  await expect(footer(page).getByRole('button', { name: '查看文档统计', exact: true })).toBeVisible()
  await expect(footer(page).getByRole('textbox', { name: '文档缩放', exact: true })).toHaveValue('100%')
})

test('Footer uses the fixed English labels and an independently configured German number region', async ({ page }) => {
  await seed(page, 'grid')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.setLocale('en-US')
    officeAPI.setRegion('de-DE')
    const source = officeAPI.getActiveDocument()!.saveModel(), paragraph = source.blocks[0]!
    officeAPI.createDocument({ ...source, id: 'footer-region', blocks: [{ ...paragraph,
      runs: [{ ...paragraph.runs[0]!, text: 'word '.repeat(1001) }] }] })
  })
  await expect(footer(page).locator('.statistics-label')).toHaveText('1.001 words')
  await footer(page).getByRole('button', { name: 'View document statistics', exact: true }).click()
  const statistics = page.getByLabel('Document statistics', { exact: true }).filter({ has: page.locator('dt') })
  await expect(statistics).toBeVisible()
  await expect(statistics.locator('.document-statistics-row').filter({ has: page.getByText('Words', { exact: true }) }).locator('dd')).toHaveText('1.001')
  await expect(statistics.locator('.document-statistics-group')).toHaveCount(4)
  await expect(statistics.getByText('Characters (no spaces)', { exact: true })).toBeVisible()
})
