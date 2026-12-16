import { expect, test, type Page } from '@playwright/test'
import { readFile } from 'node:fs/promises'
import { evaluateWorkbench } from './helpers/workbench-runtime'
import type { FPdf } from '../../packages/office-studio/src/api/pdf-facade.ts'

// The native fixture is imported through the file
// chooser; rendering and layout use production Workers. These are interaction
// checks, not end-to-end performance measurements.
declare global {
  interface Window {
    pdfNativeInputLayoutHold?: {
      release(): void
      restore(): void
      read(): { requests: number; aborted: boolean[] }
    }
  }
}

async function nativeInput(page: Page, pageIndex: number, zoom: number) {
  test.setTimeout(120_000)
  const errors: string[] = []
  page.on('pageerror', error => errors.push(error.message))
  const buffer = await readFile(new URL('../fixtures/pdf-native-import-editing/native-import.pdf', import.meta.url))
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台', exact: true }).getByRole('tab', { name: '文档', exact: true }).click()
  const picker = page.waitForEvent('filechooser')
  await page.locator('#document-workspace .document-workbench').getByRole('textbox', { name: '文档文字输入', exact: true }).press('Control+o')
  await (await picker).setFiles({ name: 'native-import.pdf', mimeType: 'application/pdf', buffer })
  const workbench = page.locator('#pdf-workspace .pdf-workbench')
  await expect(workbench).toBeVisible()
  await workbench.getByRole('complementary', { name: '页面缩略图', exact: true })
    .getByRole('button', { name: `第 ${pageIndex + 1} 页`, exact: true }).click()
  const initial = await evaluateWorkbench(page, ({ officeAPI, studio }, { pageIndex, zoom }) => {
    const pdf = officeAPI.getActivePdf()!, target = pdf.getPageByIndex(pageIndex)!
    studio.executeCommandSync('pdf.ui.set-zoom', { unitId: pdf.getId(), zoom: zoom * 100 })
    const object = target.getContentObjects().find(object => object.kind === 'text' && object.text === `Native Tj page ${pageIndex + 1}`)
    if (!object) throw new Error('Ordinary native PDF text has no editable target')
    return { object, page: target.getGeometry(), revision: pdf.getRevision() }
  }, { pageIndex, zoom })
  await expect(workbench.getByRole('textbox', { name: 'PDF 缩放百分比', exact: true })).toHaveValue(`${zoom * 100}%`)
  await expect(workbench.getByRole('spinbutton', { name: '跳转页码' })).toHaveValue(String(pageIndex + 1))
  const paper = workbench.locator('[data-pdf-current-page="true"] .pdf-page-canvas')
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const box = (await paper.boundingBox())!, object = initial.object
  await paper.dblclick({ position: { x: (object.bounds[0] + object.bounds[2]) / 2 * box.width,
    y: (object.bounds[1] + object.bounds[3]) / 2 * box.height } })
  const input = paper.getByRole('textbox', { name: '编辑页内文字', exact: true }), editor = paper.locator('.pdf-inline-text')
  await expect(input).toBeFocused()
  await expect(input).toHaveValue(object.text)
  await expect(editor).toHaveAttribute('data-pdf-layout-current', 'true')
  await expect(editor).toHaveClass(/pdf-inline-canvas/)
  return { initial, paper, input, editor, viewport: workbench.locator('.pdf-viewport'), errors }
}

test('measure native text pointer and font response', async ({ page }) => {
  const { initial, paper, input, editor, errors } = await nativeInput(page, 0, 1)
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  await input.press('Control+a')
  const stats = await evaluateWorkbench(page, async ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, proto = Object.getPrototypeOf(pdf) as FPdf
    const render = proto.renderPage, layout = proto.getContentLayout
    const start = performance.now()
    let renders = 0, layouts = 0, bytes = 0, longTasks = 0
    const observer = new PerformanceObserver(entries => { longTasks += entries.getEntries().length })
    observer.observe({type:'longtask'})
    proto.renderPage = async function(...args) {
      renders++
      const image = await render.apply(this,args)
      bytes += image.pixels.byteLength
      return image
    }
    proto.getContentLayout = function(...args) { layouts++; return layout.apply(this,args) }
    const page = document.querySelector('[data-pdf-current-page="true"] .pdf-page-canvas')!
    const times: number[] = []
    let frame = 0, moved = 0, matched = 0, previous = '', last = 0
    const collect = (now: number) => {
      if (last) times.push(now - last)
      last = now
      const controls = page.getAttribute('data-pdf-object-controls')
      if (controls && previous && controls !== previous) {
        moved++
        const preview = JSON.parse(page.getAttribute('data-pdf-object-preview') ?? 'null')
        const { outline, width } = JSON.parse(controls)
        if (preview && Math.abs(outline[0].x + 3 - preview.bounds[0] * width) < .2) matched++
      }
      previous = controls ?? ''
      frame = requestAnimationFrame(collect)
    }
    frame = requestAnimationFrame(collect)
    const result = () => {
      const sorted = [...times].sort((a,b)=>a-b)
      return { renders, layouts, bytes, longTasks, moved, matched, ms: performance.now()-start, frames: times.length,
        p50: sorted[Math.floor(times.length*.5)], p95: sorted[Math.floor(times.length*.95)],
        heap: (performance as any).memory?.usedJSHeapSize, backend: page.querySelector('[data-render-backend]')?.getAttribute('data-render-backend') }
    }
    ;(window as any).measureDone = () => {
      cancelAnimationFrame(frame)
      observer.disconnect()
      proto.renderPage = render
      proto.getContentLayout = layout
      return result()
    }
    const accepted = []
    let ready = 0
    for (const value of [17,16,15,14,15,16,17,16,15,14,15,16]) {
      accepted.push(studio.executeCommandSync('pdf.ui.text-size', { unitId: pdf.getId(), value }))
      await new Promise(r => setTimeout(r, 65))
      if (page.querySelector('.pdf-inline-text[data-pdf-layout-current="true"]')) ready++
    }
    return { ...result(), ready, accepted }
  })
  await expect(editor).toHaveAttribute('data-pdf-layout-current','true')
  console.log('FONT', JSON.stringify(stats))
  await input.press('Escape')
  await expect(editor).toBeHidden()
  await expect(paper).toHaveAttribute('aria-busy', 'false')
  const box = (await paper.boundingBox())!, {bounds} = initial.object
  const x = box.x + (bounds[0]+bounds[2])*box.width/2, y = box.y + (bounds[1]+bounds[3])*box.height/2
  await page.mouse.move(x,y)
  await page.mouse.down()
  await page.mouse.move(x+120,y+24,{steps:48})
  const end = await page.evaluate(() => (window as any).measureDone())
  console.log('TOTAL', JSON.stringify({ ...end, browser: page.context().browser()?.version(), bounds, box, object: initial.object }))
  await page.mouse.up()
  expect(errors).toEqual([])
})

for (const pageIndex of [0, 1]) for (const zoom of [.5, 1, 2]) {
  test(`native 18 pt input uses the displayed page scale once: page ${pageIndex + 1}, zoom ${zoom}`, async ({ page }) => {
    const { initial, paper, input, editor, errors } = await nativeInput(page, pageIndex, zoom)
    const box = (await paper.boundingBox())!, geometry = initial.page
    const scale = box.width / (geometry.rotation % 180 ? geometry.height : geometry.width)
    expect(initial.object.fontSize).toBe(18)
    const before = await input.evaluate(element => {
      const style = getComputedStyle(element)
      return { size: Number.parseFloat(style.fontSize), lineHeight: Number.parseFloat(style.lineHeight),
        overflow: style.overflow, scrollbarWidth: style.scrollbarWidth }
    })
    expect(before.size).toBeCloseTo(18 * scale, 3)
    expect(before.lineHeight).toBeCloseTo(21.6 * scale, 3)
    expect(before.overflow).toBe('hidden')
    expect(before.scrollbarWidth).toBe('none')
    await input.dispatchEvent('compositionstart')
    await expect(editor).not.toHaveClass(/pdf-inline-canvas/)
    expect(await input.evaluate(element => Number.parseFloat(getComputedStyle(element).fontSize))).toBeCloseTo(before.size, 3)
    await input.dispatchEvent('compositionend')
    await input.press('Escape')
    expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getRevision())).toBe(initial.revision)
    await expect(page.locator('.file-context-status')).toHaveText('无未保存更改')
    expect(errors).toEqual([])
  })
}

test('typing stays visible and native arrows work while one layout is pending, then commit creates one history', async ({ page }) => {
  const { initial, paper, input, editor, viewport, errors } = await nativeInput(page, 0, 1)
  const pageBox = (await paper.boundingBox())!, geometry = initial.page
  const scale = pageBox.width / (geometry.rotation % 180 ? geometry.height : geometry.width)
  await evaluateWorkbench(page, ({ officeAPI }, targetId) => {
    const pdf = officeAPI.getActivePdf()!, unitId = pdf.getId()
    const prototype = Object.getPrototypeOf(pdf) as FPdf
    const descriptor = Object.getOwnPropertyDescriptor(prototype, 'getContentLayout')
    if (!descriptor || typeof descriptor.value !== 'function') throw new Error('The native layout Facade method cannot be held for this test')
    const original = prototype.getContentLayout, signals: (AbortSignal | undefined)[] = []
    let release!: () => void
    const gate = new Promise<void>(resolve => { release = resolve })
    const held: FPdf['getContentLayout'] = function (this: FPdf, pageId, objectId, options) {
      const result = original.call(this, pageId, objectId, options)
      if (this.getId() !== unitId || objectId !== targetId) return result
      signals.push(options?.signal)
      return signals.length === 1 ? result.then(async records => { await gate; return records }) : result
    }
    prototype.getContentLayout = held
    window.pdfNativeInputLayoutHold = { release,
      restore() { release(); if (prototype.getContentLayout === held) Object.defineProperty(prototype, 'getContentLayout', descriptor) },
      read: () => ({ requests: signals.length, aborted: signals.map(signal => signal?.aborted ?? false) }),
    }
  }, initial.object.id)
  const requests = () => page.evaluate(() => window.pdfNativeInputLayoutHold!.read())
  try {
    await input.fill('First draft')
    await expect.poll(requests).toEqual({ requests: 1, aborted: [false] })
    await input.pressSequentially('abc')
    await expect(input).toHaveValue('First draftabc')
    await expect(editor).toHaveAttribute('data-pdf-layout-current', 'false')
    await expect(editor).not.toHaveClass(/pdf-inline-canvas/)
    const feedback = await input.evaluate(element => {
      const target = element as HTMLTextAreaElement, style = getComputedStyle(target)
      return { readonly: target.readOnly, color: style.color, size: Number.parseFloat(style.fontSize) }
    })
    expect(feedback.readonly).toBe(false)
    expect(feedback.color).not.toMatch(/transparent|rgba\([^)]*,\s*0\)/)
    expect(feedback.size).toBeCloseTo(initial.object.fontSize * scale, 3)
    await input.press('ArrowLeft')
    await expect.poll(() => input.evaluate(element => (element as HTMLTextAreaElement).selectionStart)).toBe('First draftabc'.length - 1)
    await page.waitForTimeout(150)
    expect(await requests()).toEqual({ requests: 1, aborted: [false] })
    await page.evaluate(() => window.pdfNativeInputLayoutHold!.release())
    await expect.poll(requests).toEqual({ requests: 2, aborted: [false, false] })
    await expect(editor).toHaveAttribute('data-pdf-layout-current', 'true')
    await expect(editor).toHaveClass(/pdf-inline-canvas/)
    await expect(input).toBeFocused()
    await expect(input).toHaveValue('First draftabc')
    await input.press('ControlOrMeta+Enter')
    await expect(input).toBeHidden()
    const edited = await evaluateWorkbench(page, ({ officeAPI }, id) => {
      const pdf = officeAPI.getActivePdf()!
      return { revision: pdf.getRevision(), value: pdf.getPageByIndex(0)!.getContentObjects().find(object => object.id === id)?.text }
    }, initial.object.id)
    expect(edited).toEqual({ revision: initial.revision + 1, value: 'First draftabc' })
    await viewport.press('ControlOrMeta+z')
    expect(await evaluateWorkbench(page, ({ officeAPI }, id) => {
      const pdf = officeAPI.getActivePdf()!
      return { value: pdf.getPageByIndex(0)!.getContentObjects().find(object => object.id === id)?.text, canUndo: pdf.canUndo() }
    }, initial.object.id)).toEqual({ value: initial.object.text, canUndo: false })
    await viewport.press('ControlOrMeta+y')
    const text = await evaluateWorkbench(page, async ({ officeAPI }) => {
      const restored = await officeAPI.openPdf(await officeAPI.getActivePdf()!.exportPdf(), { makeCurrent: false })
      try { return (await restored.getPageByIndex(0)!.getTextSpans()).map(span => span.text).join(' ') }
      finally { officeAPI.closePdf(restored.getId()) }
    })
    expect(text.split('First draftabc').length - 1).toBe(1)
    expect(text).not.toContain(initial.object.text)
    expect(errors).toEqual([])
  } finally {
    await page.evaluate(() => { window.pdfNativeInputLayoutHold?.restore(); delete window.pdfNativeInputLayoutHold })
  }
})
