import { fileURLToPath } from 'node:url'
import { expect, test, type Page } from '@playwright/test'
import type { DocumentFitToWidthOptions } from '../../packages/office-studio/src/features/document/layout/document-view-scale'

// Deferred actual Canvas and public Workbench prop drafts. Reuse the final
// Workbench service; this file does not create another Vite server.
const url = '/@fs/' + fileURLToPath(new URL('../../packages/office-studio/tests/fixtures/document-page-presentation.html', import.meta.url)).replaceAll('\\', '/')
type Presentation = { pageLayoutType?: 'vertical' | 'horizontal'; pageMarginLeft?: number; pageMarginTop?: number; fitToWidth?: DocumentFitToWidthOptions; container?: string }
type State = { ready: boolean; owner?: number; generation?: number; fontVersion?: number; layoutType?: string;
  pages: Array<{ index: number; x: number; y: number; width: number; height: number }>; zoom: number;
  viewZoom: number; pageAlign?: 'center' | 'start'; pagePaddingX?: number; horizontalScrollbar: boolean; verticalScrollbar: boolean;
  scrollLeft: number; scrollTop: number; width: number; height: number; scrollWidth: number; activeOutlineId?: string;
  content: { model: unknown; revision: number; selection: unknown; undo: number; redo: number; dirty: boolean } }
declare global { interface Window { documentPagePresentationFixture: {
  state(): State; configure(options?: Presentation, variant?: 'classic' | 'grid'): Promise<State>;
  configureFit(options?: DocumentFitToWidthOptions, width?: number, kind?: 'selector' | 'id' | 'element'): Promise<State>;
  setContainerWidth(width: number): Promise<State>;
  appearance(locale?: string, direction?: 'ltr' | 'rtl', dark?: boolean, region?: string): Promise<State>;
  select(index?: number, offset?: number): Promise<State>; point(index?: number, offset?: number): { x: number; y: number };
  insertFitDrawing(): Promise<State>; drawingState(): { selected: boolean; geometry: unknown };
  drawingPoint(kind?: 'center' | 'e'): { x: number; y: number; width?: number; height?: number; gapX?: number };
  toggleDrawingToolbar(): Promise<State>;
  setViewAllowed(allowed: boolean, options?: Presentation): Promise<State>; refreshLayout(): Promise<State>;
  remountCanvas(): Promise<State>; publishRetired(): State; undo(): Promise<State>; redo(): Promise<State>;
  dispose(): Promise<void>;
} } }
const state = (page: Page) => page.evaluate(() => window.documentPagePresentationFixture.state())
const pageTexts = async (page: Page) => {
  const { blocks } = (await state(page)).content.model as { blocks: { id: string; runs: { text: string }[] }[] }
  return blocks.filter(block => block.id.startsWith('presentation-body-')).map(block => block.runs.map(run => run.text).join(''))
}
const footer = (page: Page) => page.locator('.document-statusbar')
const scroller = (page: Page) => page.locator('.document-scroll')
async function ready(page: Page) { await expect.poll(async () => (await state(page)).ready).toBe(true) }
async function mount(page: Page, backend: 'canvas2d' | 'default' = 'canvas2d') {
  page.on('pageerror', error => console.error(error.stack ?? error.message))
  if (backend === 'canvas2d') await page.addInitScript(() => Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined }))
  await page.setViewportSize({ width: 1024, height: 760 }); await page.goto(url); await ready(page)
  await expect(footer(page).locator('.page-status')).toHaveText('第 1 页，共 3 页')
  expect((await state(page)).content.undo).toBe(0)
}
test.afterEach(async ({ page }) => { await page.evaluate(() => window.documentPagePresentationFixture?.dispose()) })

for (const backend of ['canvas2d', 'default'] as const) for (const variant of ['classic', 'grid'] as const) {
  test(`${backend} ${variant} horizontal physical pages navigate, zoom, hit and edit through the current Canvas`, async ({ page }) => {
    await mount(page, backend)
    await page.evaluate(variant => window.documentPagePresentationFixture.configure({ pageLayoutType: 'horizontal' }, variant), variant)
    await ready(page)
    const before = await state(page)
    expect(before.layoutType).toBe('horizontal')
    expect(before.pages.map(({ x, y }) => ({ x, y }))).toEqual([{ x: 20, y: 20 }, { x: 560, y: 20 }, { x: 1100, y: 20 }])
    await footer(page).getByRole('button', { name: '下一页', exact: true }).click()
    await expect(footer(page).locator('.page-status')).toHaveText('第 2 页，共 3 页')
    // The Footer publishes page 2 while smooth scrolling is still in progress.
    await expect.poll(async () => {
      const current = await state(page)
      const destination = Math.min(current.scrollWidth - current.width, current.pages[1]!.x * current.zoom / 100 - 16)
      return current.scrollLeft > 0 ? Math.abs(current.scrollLeft - destination) : Infinity
    }).toBeLessThan(2)
    expect((await state(page)).content).toEqual(before.content)
    const center = (await state(page)), physicalCenterX = (center.scrollLeft + center.width / 2) / (center.zoom / 100)
    await footer(page).getByRole('textbox', { name: '文档缩放', exact: true }).focus()
    await footer(page).getByRole('textbox', { name: '文档缩放', exact: true }).fill('150%')
    await footer(page).getByRole('textbox', { name: '文档缩放', exact: true }).press('Enter')
    await expect.poll(async () => (await state(page)).zoom).toBe(150)
    await expect(footer(page).locator('.page-status')).toHaveText('第 2 页，共 3 页')
    await expect.poll(async () => { const current = await state(page); return Math.abs((current.scrollLeft + current.width / 2) / (current.zoom / 100) - physicalCenterX) }).toBeLessThan(2)
    expect((await state(page)).content).toEqual(before.content)
    await scroller(page).evaluate(element => { element.scrollTop = 0 })
    const point = await page.evaluate(() => window.documentPagePresentationFixture.point(1))
    console.log('page 2 target', point, await page.evaluate(({ x, y }) => document.elementFromPoint(x,y)?.outerHTML.slice(0, 150), point))
    await page.mouse.click(point.x, point.y)
    await expect.poll(async () => (await state(page)).content.selection).toMatchObject({ kind: 'body', selection: { focus: { blockId: 'presentation-body-1' } } })
    const input = page.getByRole('textbox', { name: '文档文字输入', exact: true })
    await expect(input).toBeFocused(); await input.press('End'); await input.pressSequentially('!')
    await expect.poll(async () => (await state(page)).content.undo).toBe(before.content.undo + 1)
    expect(await pageTexts(page)).toEqual(['Page 1 public words', 'Page 2 public words!', 'Page 3 public words'])
    await page.evaluate(() => window.documentPagePresentationFixture.undo())
    expect((await state(page)).content.model).toEqual(before.content.model)
    await page.evaluate(() => window.documentPagePresentationFixture.redo())
    expect(await pageTexts(page)).toEqual(['Page 1 public words', 'Page 2 public words!', 'Page 3 public words'])
  })
}

test('presentation updates retain the same physical page while changing axis and custom margins without author history', async ({ page }) => {
  await mount(page)
  await footer(page).getByRole('button', { name: '下一页', exact: true }).click()
  await expect(footer(page).locator('.page-status')).toHaveText('第 2 页，共 3 页')
  const before = await state(page)
  await page.evaluate(() => window.documentPagePresentationFixture.configure({ pageLayoutType: 'horizontal', pageMarginLeft: 12, pageMarginTop: 16 }))
  await expect(footer(page).locator('.page-status')).toHaveText('第 2 页，共 3 页')
  expect((await state(page)).pages.map(({ x, y }) => ({ x, y }))).toEqual([{ x: 12, y: 16 }, { x: 544, y: 16 }, { x: 1076, y: 16 }])
  expect((await state(page)).content).toEqual(before.content)
  await page.evaluate(() => window.documentPagePresentationFixture.configure({ pageLayoutType: 'vertical' }))
  await expect(footer(page).locator('.page-status')).toHaveText('第 2 页，共 3 页')
  expect((await state(page)).content).toEqual(before.content)
})

test('a truly replaced Canvas accepts its lower generations and rejects all retired-instance publications for the same model', async ({ page }) => {
  await mount(page)
  for (let index = 0; index < 5; index++) { await page.evaluate(() => window.documentPagePresentationFixture.refreshLayout()); await ready(page) }
  const before = await state(page)
  await page.evaluate(() => window.documentPagePresentationFixture.remountCanvas()); await ready(page)
  const current = await state(page)
  expect(current.owner).not.toBe(before.owner)
  expect(current.generation).toBeLessThan(before.generation!)
  expect(current.content).toEqual(before.content)
  await page.evaluate(() => window.documentPagePresentationFixture.publishRetired())
  await page.waitForTimeout(160) // The retired scroll would otherwise publish at the real 120ms Footer debounce.
  const after = await state(page)
  expect(after.owner).toBe(current.owner); expect(after.generation).toBe(current.generation); expect(after.fontVersion).toBe(current.fontVersion)
  expect(after.content).toEqual(before.content)
  await expect(footer(page).locator('.page-status')).toHaveText('第 1 页，共 3 页')
  await footer(page).getByRole('button', { name: '下一页', exact: true }).click()
  await expect(footer(page).locator('.page-status')).toHaveText('第 2 页，共 3 页')
})

test('view revocation during a presentation update suppresses Footer and old view restoration until permission returns', async ({ page }) => {
  await mount(page)
  await footer(page).getByRole('button', { name: '下一页', exact: true }).click()
  await expect(footer(page).locator('.page-status')).toHaveText('第 2 页，共 3 页')
  await page.evaluate(() => window.documentPagePresentationFixture.setViewAllowed(false, { pageLayoutType: 'horizontal' }))
  await expect(footer(page)).toBeHidden()
  const denied = await scroller(page).evaluate(element => ({ left: element.scrollLeft, top: element.scrollTop }))
  await page.waitForTimeout(160)
  expect(await scroller(page).evaluate(element => ({ left: element.scrollLeft, top: element.scrollTop }))).toEqual(denied)
  await page.evaluate(() => window.documentPagePresentationFixture.setViewAllowed(true)); await ready(page)
  await expect(footer(page)).toBeVisible()
  await expect(footer(page).getByRole('button', { name: '下一页', exact: true })).toBeEnabled()
})

for (const dark of [false, true]) test(`${dark ? 'dark' : 'light'} RTL Footer aligns its 320px statistics popup to the logical start and localizes reset`, async ({ page }) => {
  await mount(page)
  await page.evaluate(dark => window.documentPagePresentationFixture.appearance('en-US', 'rtl', dark), dark)
  await expect(footer(page)).toHaveAttribute('dir', 'rtl')
  const trigger = footer(page).getByRole('button', { name: 'View document statistics', exact: true })
  await trigger.click()
  const popup = page.locator('.document-statistics-popover:visible'), dialog = popup.getByRole('dialog', { name: 'Document statistics', exact: true })
  await expect(dialog).toHaveAttribute('dir', 'rtl')
  await expect.poll(async () => (await popup.boundingBox())?.width).toBeCloseTo(320, 0)
  const bounds = await popup.boundingBox(), anchor = await trigger.boundingBox()
  expect(bounds?.width).toBeCloseTo(320, 0)
  expect(Math.abs(bounds!.x + bounds!.width - anchor!.x - anchor!.width)).toBeLessThan(3)
  await trigger.click()
  await expect(popup).toBeHidden()
  await expect(footer(page).getByRole('button', { name: 'Reset zoom to 100%', exact: true })).toHaveCount(1)
  await expect(footer(page).getByRole('button', { name: 'Previous page', exact: true }).locator('svg')).toHaveClass(/lucide-chevron-right/u)
  await expect(footer(page).getByRole('button', { name: 'Next page', exact: true }).locator('svg')).toHaveClass(/lucide-chevron-left/u)
})

test('the statistics popup fits a narrow viewport and its rows retain the fixed spacing', async ({ page }) => {
  await mount(page)
  await page.setViewportSize({ width: 340, height: 760 })
  await footer(page).getByRole('button', { name: '查看文档统计', exact: true }).click()
  const popup = page.locator('.document-statistics-popover:visible')
  await expect(popup).toBeVisible()
  const bounds = await popup.boundingBox()
  expect(bounds!.width).toBeLessThanOrEqual(324)
  expect(bounds!.x).toBeGreaterThanOrEqual(0); expect(bounds!.x + bounds!.width).toBeLessThanOrEqual(340)
  const row = popup.locator('.document-statistics-row').first()
  expect(await row.evaluate(element => { const style = getComputedStyle(element); return { gap: style.gap, padding: style.padding, font: style.fontSize, line: style.lineHeight } }))
    .toEqual({ gap: '16px', padding: '4px 8px', font: '14px', line: '20px' })
})

for (const kind of ['selector', 'id', 'element'] as const) test(`fit start resolves its ${kind} container and preserves the independent user preference and author history`, async ({ page }) => {
  await mount(page)
  const before = await state(page)
  await page.evaluate(kind => window.documentPagePresentationFixture.configureFit({ mode: 'fit-width', target: 'container', align: 'start', paddingX: '10%', minScale: 0 }, 420, kind), kind)
  await ready(page)
  let current = await state(page)
  expect(current.viewZoom).toBeCloseTo(336 / 520 * 100, 8)
  expect(current.pageAlign).toBe('start'); expect(current.pagePaddingX).toBe(42)
  expect(current.horizontalScrollbar).toBe(false); expect(current.verticalScrollbar).toBe(true)
  expect(current.zoom).toBe(100); expect(current.content).toEqual(before.content)
  await footer(page).getByRole('textbox', { name: '文档缩放', exact: true }).focus()
  await footer(page).getByRole('textbox', { name: '文档缩放', exact: true }).fill('150%')
  await footer(page).getByRole('textbox', { name: '文档缩放', exact: true }).press('Enter')
  await expect.poll(async () => (await state(page)).zoom).toBe(150)
  current = await state(page)
  expect(current.viewZoom).toBeCloseTo(504 / 520 * 100, 8)
  expect(current.pagePaddingX).toBe(42); expect(current.content).toEqual(before.content)
  await scroller(page).evaluate(element => { element.scrollTop = 0 })
  const point = await page.evaluate(() => window.documentPagePresentationFixture.point(0))
  await page.mouse.click(point.x, point.y)
  const input = page.getByRole('textbox', { name: '文档文字输入', exact: true })
  await expect(input).toBeFocused(); await input.press('End'); await input.pressSequentially('!')
  await expect.poll(async () => (await state(page)).content.undo).toBe(before.content.undo + 1)
  expect(await pageTexts(page)).toEqual(['Page 1 public words!', 'Page 2 public words', 'Page 3 public words'])
  await page.evaluate(() => window.documentPagePresentationFixture.undo())
  expect((await state(page)).content.model).toEqual(before.content.model)
})

test('all fit/target/alignment combinations use the fixed horizontal-axis policy', async ({ page }) => {
  await mount(page)
  const before = await state(page)
  for (const mode of ['none', 'fit-width'] as const) for (const target of ['viewport', 'container'] as const) for (const align of ['center', 'start'] as const) {
    await page.evaluate(options => window.documentPagePresentationFixture.configureFit(options, 640), { mode, target, align, minScale: 0 })
    const current = await state(page)
    expect(current.horizontalScrollbar).toBe(!(mode === 'fit-width' && target === 'container' && align === 'start'))
    expect(current.content).toEqual(before.content)
  }
})

test('container resize resets the fit horizontal viewport and a zero-width target falls back to the Canvas host', async ({ page }) => {
  await mount(page)
  const before = await state(page)
  await page.evaluate(() => window.documentPagePresentationFixture.configureFit({ mode: 'fit-width', target: 'container', align: 'start', paddingX: '10%', minScale: 0 }, 980))
  await scroller(page).evaluate(element => { element.scrollLeft = 100 })
  await expect.poll(async () => (await state(page)).scrollLeft).toBeGreaterThan(0)
  await page.evaluate(() => window.documentPagePresentationFixture.setContainerWidth(420))
  await expect.poll(async () => (await state(page)).scrollLeft).toBe(0)
  let current = await state(page)
  expect(current.viewZoom).toBeCloseTo(336 / 520 * 100, 8); expect(current.pagePaddingX).toBe(42)
  await page.evaluate(() => window.documentPagePresentationFixture.setContainerWidth(0))
  await expect.poll(async () => { const value = await state(page); return Math.abs(value.viewZoom - value.width * .8 / 520 * 100) }).toBeLessThan(1e-8)
  current = await state(page)
  expect(current.pagePaddingX).toBeCloseTo(current.width * .1, 8)
  expect(current.zoom).toBe(100); expect(current.content).toEqual(before.content)
})

test('fit viewport uses its current host width across narrow resize while the Footer shows the saved user zoom', async ({ page }) => {
  await mount(page)
  const before = await state(page)
  await page.evaluate(() => window.documentPagePresentationFixture.configure({ fitToWidth: { mode: 'fit-width', target: 'viewport', align: 'center', minScale: 0, maxScale: 1 } }))
  for (const width of [440, 780]) {
    await page.setViewportSize({ width, height: 760 })
    await expect.poll(async () => { const value = await state(page); return Math.abs(value.viewZoom - Math.min(1, Math.max(0, value.width - 40) / 520) * 100) }).toBeLessThan(1e-8)
    expect((await state(page)).zoom).toBe(100)
    expect((await state(page)).horizontalScrollbar).toBe(true)
    expect((await state(page)).content).toEqual(before.content)
  }
  await expect(footer(page).getByRole('textbox', { name: '文档缩放', exact: true })).toHaveValue('100%')
})

test('a rebuilt Canvas resumes current fit geometry and ignores its retired owner after container resize', async ({ page }) => {
  await mount(page)
  await page.evaluate(() => window.documentPagePresentationFixture.configureFit({ mode: 'fit-width', target: 'container', align: 'start', minScale: 0 }, 420))
  const before = await state(page)
  await page.evaluate(() => window.documentPagePresentationFixture.remountCanvas()); await ready(page)
  await page.evaluate(() => window.documentPagePresentationFixture.setContainerWidth(360))
  await expect.poll(async () => Math.abs((await state(page)).viewZoom - 320 / 520 * 100)).toBeLessThan(1e-8)
  const current = await state(page)
  expect(current.owner).not.toBe(before.owner); expect(current.horizontalScrollbar).toBe(false)
  await page.evaluate(() => window.documentPagePresentationFixture.publishRetired())
  await page.waitForTimeout(160)
  const after = await state(page)
  expect(after.owner).toBe(current.owner); expect(after.viewZoom).toBe(current.viewZoom)
  expect(after.content).toEqual(before.content)
})

test('a denied fit viewer cannot receive old resize scrolling, and permission restoration reads the current container', async ({ page }) => {
  await mount(page)
  await page.evaluate(() => window.documentPagePresentationFixture.configureFit({ mode: 'fit-width', target: 'container', align: 'start', paddingX: '10%', minScale: 0 }, 980))
  await scroller(page).evaluate(element => { element.scrollLeft = 100 })
  await page.evaluate(() => window.documentPagePresentationFixture.setViewAllowed(false))
  await expect(footer(page)).toBeHidden()
  const denied = await scroller(page).evaluate(element => ({ left: element.scrollLeft, top: element.scrollTop }))
  await page.evaluate(() => window.documentPagePresentationFixture.setContainerWidth(420))
  expect(await scroller(page).evaluate(element => ({ left: element.scrollLeft, top: element.scrollTop }))).toEqual(denied)
  await page.evaluate(() => window.documentPagePresentationFixture.setViewAllowed(true)); await ready(page)
  await expect.poll(async () => Math.abs((await state(page)).viewZoom - 336 / 520 * 100)).toBeLessThan(1e-8)
  expect((await state(page)).pagePaddingX).toBe(42)
  await expect(footer(page)).toBeVisible()
})

test('changing only fit padding invalidates a pressed heading control at the same user and view zoom', async ({ page }) => {
  await mount(page)
  await page.evaluate(() => window.documentPagePresentationFixture.configureFit({ mode: 'fit-width', target: 'container', align: 'start', paddingX: 20, minScale: 1, maxScale: 1 }, 980))
  await scroller(page).evaluate(element => { element.scrollTop = 0 })
  const button = page.locator('[data-heading-collapse="presentation-heading-0"]')
  console.log('heading overlay', await page.evaluate(() => {
    const overlay = document.querySelector('.document-heading-collapse-overlay') as any
    const setup = overlay?.__vueParentComponent?.setupState
    return { hasOverlay: !!overlay, entries: setup?.entries?.map((item: any) => item.section.paragraphId),
      viewport: overlay?.__vueParentComponent?.props.viewport, sections: setup?.visibility?.sections.map((item: any) => item.paragraphId) }
  }))
  await expect(button).toHaveAttribute('aria-expanded', 'true')
  const before = await state(page)
  await button.dispatchEvent('pointerdown', { button: 0, pointerId: 9, pointerType: 'mouse' })
  await page.evaluate(() => window.documentPagePresentationFixture.configureFit({ mode: 'fit-width', target: 'container', align: 'start', paddingX: 80, minScale: 1, maxScale: 1 }, 980))
  const after = await state(page)
  expect(after.zoom).toBe(before.zoom); expect(after.viewZoom).toBe(before.viewZoom)
  expect(after.pagePaddingX).toBe(80)
  await button.dispatchEvent('click', { detail: 1, button: 0 })
  await expect(button).toHaveAttribute('aria-expanded', 'true')
  expect((await state(page)).content).toEqual(before.content)
})

test('a five-percent fit view retains actual Canvas drawing controls and one resize history transaction', async ({ page }) => {
  await mount(page)
  await page.evaluate(() => window.documentPagePresentationFixture.insertFitDrawing())
  await page.evaluate(() => window.documentPagePresentationFixture.configureFit({ mode: 'fit-width', target: 'container', align: 'start', paddingX: 0, minScale: 0 }, 260))
  await ready(page)
  expect((await state(page)).zoom).toBe(10); expect((await state(page)).viewZoom).toBe(5)
  await scroller(page).evaluate(element => { element.scrollTop = 0 })
  const center = await page.evaluate(() => window.documentPagePresentationFixture.drawingPoint())
  console.log('shape target', center, await page.evaluate(({ x, y }) => document.elementFromPoint(x,y)?.outerHTML.slice(0, 180), center))
  await page.mouse.click(center.x, center.y)
  await expect.poll(() => page.evaluate(() => window.documentPagePresentationFixture.drawingState().selected)).toBe(true)
  // The stock UI operation hides the real toolbar so the small drawing's
  // prepared Canvas handle remains accessible to an actual mouse gesture.
  await page.evaluate(() => window.documentPagePresentationFixture.toggleDrawingToolbar())
  await expect(page.getByRole('toolbar', { name: '形状浮动工具栏', exact: true })).toBeHidden()
  const east = await page.evaluate(() => window.documentPagePresentationFixture.drawingPoint('e'))
  expect(east.width).toBeCloseTo(5, 8); expect(east.height).toBeCloseTo(16, 8); expect(east.gapX).toBeCloseTo(2.25, 8)
  const before = await state(page), geometry = await page.evaluate(() => window.documentPagePresentationFixture.drawingState().geometry)
  await page.mouse.move(east.x, east.y); await page.mouse.down()
  await page.mouse.move(east.x + 8, east.y, { steps: 4 }); await page.mouse.up()
  await ready(page)
  const after = await state(page)
  expect(after.content.revision).toBe(before.content.revision + 1); expect(after.content.undo).toBe(before.content.undo + 1)
  expect(await page.evaluate(() => window.documentPagePresentationFixture.drawingState().geometry)).not.toEqual(geometry)
  expect(after.zoom).toBe(10); expect(after.viewZoom).toBe(5)
  await page.evaluate(() => window.documentPagePresentationFixture.undo()); await ready(page)
  expect((await state(page)).content.model).toEqual(before.content.model)
})
