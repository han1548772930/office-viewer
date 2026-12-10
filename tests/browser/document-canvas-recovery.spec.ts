import { expect, test } from '@playwright/test'

// ONLYOFFICE sdkjs 9d213886: DrawingDocument.js TargetStart/TargetEnd and
// CheckTargetDraw retain the cursor independently and recompute zoom geometry.
// These cases exercise our Canvas implementation's observable editing contract.
declare global {
  interface Window {
    documentCanvasFixture: {
      ready(): boolean; select(id?: string, offset?: number): void; selection(): unknown
      history(): { undo: number; redo: number }; snapshot(): unknown; text(): string
      zoom(ratio: number): void; dark(value: boolean): void; active(value: boolean): Promise<void>
      lock(value: boolean, native?: boolean): Promise<void>; undo(): boolean; redo(): boolean; reopen(): Promise<unknown>
      point(offset?: number): { x: number; y: number }; notices(): string[]
    }
    docsCanvasProbe: { draws: number; text: number; devices: GPUDevice[] }
  }
}

for (const backend of ['canvas2d', 'webgpu'] as const) test(`${backend}: retained cursor survives zoom, permission, activation and same-size backend recovery`, async ({ page }) => {
  const errors: string[] = []
  page.on('pageerror', error => errors.push(error.message))
  await page.addInitScript(mode => {
    const probe = window.docsCanvasProbe = { draws: 0, text: 0, devices: [] as GPUDevice[] }
    document.addEventListener('office-canvas-rendered', () => probe.draws++)
    const fillText = CanvasRenderingContext2D.prototype.fillText
    CanvasRenderingContext2D.prototype.fillText = function (...args: Parameters<typeof fillText>) { probe.text++; return fillText.apply(this, args) }
    if (mode === 'canvas2d') Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined })
    else if (typeof GPUAdapter !== 'undefined') {
      const request = GPUAdapter.prototype.requestDevice
      GPUAdapter.prototype.requestDevice = async function (...args) { const device = await request.apply(this, args); probe.devices.push(device); return device }
    }
  }, backend)
  await page.goto('/packages/office-studio/tests/fixtures/document-canvas-recovery.html', { waitUntil: 'commit' })
  await page.waitForFunction(() => window.documentCanvasFixture?.ready(), undefined, { timeout: 60_000 })
  const canvas = page.locator('.document-surface canvas'), input = page.getByRole('textbox', { name: '文档文字输入', exact: true })
  await expect(canvas).toHaveAttribute('data-render-backend', backend)
  await page.evaluate(() => window.documentCanvasFixture.select())
  await input.focus()
  await page.evaluate(async () => { await document.fonts.ready; await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))) })
  const before = await page.evaluate(() => ({ snapshot: window.documentCanvasFixture.snapshot(), history: window.documentCanvasFixture.history(), selection: window.documentCanvasFixture.selection(), draws: window.docsCanvasProbe.draws, text: window.docsCanvasProbe.text }))
  await expect.poll(() => page.evaluate(() => window.docsCanvasProbe.draws)).toBeGreaterThan(before.draws + 1)
  expect(await page.evaluate(() => window.docsCanvasProbe.text)).toBe(before.text)
  expect(await page.evaluate(() => window.documentCanvasFixture.history())).toEqual(before.history)
  const oldCanvas = await canvas.elementHandle()
  const size = await canvas.evaluate(element => ({ width: element.width, height: element.height }))
  if (backend === 'webgpu') {
    await page.evaluate(() => { const devices = window.docsCanvasProbe.devices; if (!devices.length) throw new Error('Real editor GPU device missing'); devices.forEach(device => device.destroy()) })
    await expect(canvas).toHaveAttribute('data-render-backend', 'canvas2d')
    expect(await oldCanvas!.evaluate(element => element.isConnected)).toBe(false)
    expect(await canvas.evaluate(element => ({ width: element.width, height: element.height }))).toEqual(size)
  }
  await page.evaluate(() => window.documentCanvasFixture.active(false))
  await expect(canvas).toHaveCount(0)
  await page.evaluate(() => window.documentCanvasFixture.active(true))
  await expect(canvas).toHaveCount(1)
  await page.waitForFunction(() => window.documentCanvasFixture.ready())
  expect(await canvas.evaluate(element => ({ width: element.width, height: element.height }))).toEqual(size)
  expect(await page.evaluate(() => window.documentCanvasFixture.selection())).toEqual(before.selection)
  await page.evaluate(() => window.documentCanvasFixture.zoom(1.5))
  await expect(page.getByRole('textbox', { name: '文档缩放', exact: true })).toHaveValue('150%')
  // Zoom preserves the reading anchor, so reveal the first paragraph before
  // exercising pointer hit testing; its old point may now be above the viewport.
  await page.evaluate(() => window.documentCanvasFixture.select('body', 0))
  await page.evaluate(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))))
  const point = await page.evaluate(() => window.documentCanvasFixture.point(2))
  await page.mouse.click(point.x, point.y)
  await expect(input).toBeFocused()
  await page.keyboard.insertText('Ω')
  await expect.poll(() => page.evaluate(() => window.documentCanvasFixture.text())).toBe('CaΩnvas recovery')
  expect(await page.evaluate(() => window.documentCanvasFixture.history())).toEqual({ undo: before.history.undo + 1, redo: 0 })
  expect(await page.evaluate(() => window.documentCanvasFixture.undo())).toBe(true)
  await expect.poll(() => page.evaluate(() => window.documentCanvasFixture.text())).toBe('Canvas recovery')
  expect(await page.evaluate(() => window.documentCanvasFixture.redo())).toBe(true)
  await page.evaluate(() => window.documentCanvasFixture.lock(true))
  const locked = await page.evaluate(() => ({ snapshot: window.documentCanvasFixture.snapshot(), history: window.documentCanvasFixture.history() }))
  await input.focus(); await page.keyboard.insertText('Forbidden')
  expect(await page.evaluate(() => ({ snapshot: window.documentCanvasFixture.snapshot(), history: window.documentCanvasFixture.history() }))).toEqual(locked)
  await page.evaluate(() => window.documentCanvasFixture.lock(false))
  await page.evaluate(() => window.documentCanvasFixture.dark(true))
  await page.evaluate(() => window.documentCanvasFixture.reopen())
  await page.waitForFunction(() => window.documentCanvasFixture.ready())
  expect(await page.evaluate(() => window.documentCanvasFixture.text())).toBe('CaΩnvas recovery')
  await expect(page.getByRole('textbox', { name: '文档缩放', exact: true })).toHaveValue('150%')
  expect(errors).toEqual([])
})

for (const native of [false, true]) test(`${native ? 'native readOnly' : 'view restriction'} keeps a steady caret and resumes blinking after permission returns`, async ({ page }) => {
  await page.addInitScript(() => {
    Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined })
    window.docsCanvasProbe = { draws: 0, text: 0, devices: [] }
    document.addEventListener('office-canvas-rendered', () => window.docsCanvasProbe.draws++)
  })
  await page.goto('/packages/office-studio/tests/fixtures/document-canvas-recovery.html', { waitUntil: 'commit' })
  await page.waitForFunction(() => window.documentCanvasFixture?.ready(), undefined, { timeout: 60_000 })
  const input = page.getByRole('textbox', { name: '文档文字输入', exact: true })
  await page.evaluate(() => window.documentCanvasFixture.select())
  await input.focus()
  await page.waitForFunction(() => (document.querySelector('.document-canvas-viewport') as any)?.__vueParentComponent.setupState.caretVisible === false)
  await page.evaluate(native => window.documentCanvasFixture.lock(true, native), native)
  await page.waitForFunction(() => window.documentCanvasFixture.ready())
  await page.evaluate(async () => { await document.fonts.ready; await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))) })
  const locked = await page.evaluate(() => ({ snapshot: window.documentCanvasFixture.snapshot(), history: window.documentCanvasFixture.history() }))
  const idle = await page.locator('.document-canvas-viewport').evaluate(async element => {
    const state = (element as any).__vueParentComponent.setupState, before = window.docsCanvasProbe.draws
    const initiallyVisible = state.caretVisible
    await new Promise(resolve => setTimeout(resolve, 1150))
    return { initiallyVisible, visible: state.caretVisible, draws: window.docsCanvasProbe.draws - before }
  })
  expect(idle).toEqual({ initiallyVisible: true, visible: true, draws: 0 })
  await expect(input).toBeFocused()
  expect(await page.evaluate(() => ({ snapshot: window.documentCanvasFixture.snapshot(), history: window.documentCanvasFixture.history() }))).toEqual(locked)
  await page.evaluate(native => window.documentCanvasFixture.lock(false, native), native)
  await page.waitForFunction(() => window.documentCanvasFixture.ready())
  const resumed = await page.evaluate(() => window.docsCanvasProbe.draws)
  await expect.poll(() => page.evaluate(() => window.docsCanvasProbe.draws)).toBeGreaterThan(resumed + 1)
  await expect(input).toBeFocused()
  await page.keyboard.insertText('Ω')
  await expect.poll(() => page.evaluate(() => window.documentCanvasFixture.text())).toBe('CΩanvas recovery')
})
