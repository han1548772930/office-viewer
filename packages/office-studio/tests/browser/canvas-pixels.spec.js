import assert from 'node:assert/strict'
import { existsSync } from 'node:fs'
import { mkdir, writeFile } from 'node:fs/promises'
import { resolve } from 'node:path'
import { chromium, expect } from '@playwright/test'
import { createServer } from 'vite'
import { afterAll, beforeAll, test } from 'vitest'
import { installCanvasFrameProbe, readCanvasFrame } from '../canvas-frame-probe'

let server, browser, baseURL
const artifactDirectory = resolve('test-results/canvas-contracts')

beforeAll(async () => {
  server = await createServer({
    configFile: resolve('examples/workbench/vite.config.ts'),
    root: resolve('examples/workbench'),
    server: { host: '127.0.0.1', port: 0, hmr: false },
    logLevel: 'error',
  })
  await server.listen()
  const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('Vite did not allocate an HTTP port')
  baseURL = `http://127.0.0.1:${address.port}`
  const executablePath = [
    'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe',
    'C:/Program Files/Microsoft/Edge/Application/msedge.exe',
    'C:/Program Files/Google/Chrome/Application/chrome.exe',
  ].find(candidate => existsSync(candidate))
  browser = await chromium.launch({ ...(executablePath ? { executablePath } : {}), headless: true })
})

afterAll(async () => {
  try { await browser?.close() } finally { await server?.close() }
})

test('Sheets startup canvas exposes its actual backend and renders visible grid pixels', async ({ onTestFinished }) => {
  const page = await browser.newPage({ viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1 })
  onTestFinished(() => page.close())
  const pageErrors = []
  page.on('pageerror', (error) => pageErrors.push(error.message))
  await page.addInitScript(installCanvasFrameProbe, '.canvas-surface canvas')

  await page.goto(baseURL, { waitUntil: 'networkidle' })
  const grid = page.locator('[role="grid"][aria-label="工作表画布"]')
  await grid.waitFor({ state: 'visible' })
  const canvas = page.locator('canvas[data-render-surface="true"]')
  await canvas.waitFor({ state: 'attached' })
  await page.waitForFunction(() => {
    const target = document.querySelector('canvas[data-render-surface="true"]')
    return target instanceof HTMLCanvasElement && target.width > 0 && target.height > 0 && Boolean(target.dataset.renderBackend)
  })

  const surface = await canvas.evaluate((target) => ({
    backend: target.dataset.renderBackend,
    fallbackReason: target.dataset.renderBackendReason ?? null,
    width: target.width,
    height: target.height,
    cssWidth: target.getBoundingClientRect().width,
    cssHeight: target.getBoundingClientRect().height,
  }))
  const gpu = await page.evaluate(async () => {
    if (!navigator.gpu) return { available: false, adapter: false }
    const adapter = await navigator.gpu.requestAdapter({ powerPreference: 'low-power' })
    return { available: true, adapter: Boolean(adapter) }
  })
  assert.ok(surface.width >= surface.cssWidth)
  assert.ok(surface.height >= surface.cssHeight)
  assert.ok(['webgpu', 'canvas2d'].includes(surface.backend))

  const pixels = await readCanvasFrame(canvas)

  assert.ok(pixels.nonWhitePixels > 1_000, `expected visible grid pixels, got ${pixels.nonWhitePixels}`)
  assert.ok(pixels.distinctColors > 5, `expected grid lines and selection colors, got ${pixels.distinctColors}`)

  const nameBox = page.getByRole('textbox', { name: '名称框', exact: true })
  const address = await nameBox.inputValue()
  await grid.focus()
  await page.keyboard.press('9')
  const editor = page.locator('.canvas-cell-input input, .canvas-cell-input textarea')
  await editor.waitFor({ state: 'visible' })
  assert.equal(await editor.inputValue(), '9')
  await page.keyboard.press('Enter')
  await editor.waitFor({ state: 'hidden' })
  // Enter can move the selection. Compare the same cell before and after editing.
  await nameBox.fill(address)
  await nameBox.press('Enter')
  await expect(page.getByRole('textbox', { name: '公式编辑', exact: true })).toHaveValue('9')
  const editedPixels = await readCanvasFrame(canvas)
  assert.ok(editedPixels.nonWhitePixels > 1_000 && editedPixels.distinctColors > 5)
  assert.notEqual(editedPixels.digest, pixels.digest, 'editing a cell should change the Canvas pixels')

  await mkdir(artifactDirectory, { recursive: true })
  await writeFile(resolve(artifactDirectory, 'sheets-canvas-render-report.json'), JSON.stringify({
    backend: surface.backend, fallbackReason: surface.fallbackReason, gpu, surface, pixels, editedPixels, pageErrors,
  }, null, 2))
  assert.deepEqual(pageErrors, [])
})

for (const preferredBackend of ['canvas2d', 'webgpu']) {
  test(`${preferredBackend}: fractional selection corners, pane seams and zero-width strokes`, async ({ onTestFinished, skip }) => {
    const page = await browser.newPage({ viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1.5 })
    onTestFinished(() => page.close())
    await page.addInitScript(() => performance.setResourceTimingBufferSize(4096))
    await page.goto(baseURL)
    await page.locator('[role="grid"][aria-rowcount]').waitFor({ state: 'visible' })
    if (preferredBackend === 'webgpu' && !await page.evaluate(async () => Boolean(await navigator.gpu?.requestAdapter({ powerPreference: 'low-power' })))) {
      skip('This browser does not expose a WebGPU adapter; Canvas2D is reported separately')
    }
    // Vitest rewrites dynamic imports in callbacks to its Node-only SSR helper.
    // Resolve the same Vite URLs in the browser's own module loader instead.
    await page.evaluate('window.loadCanvasModule = url => import(url)')
    const result = await page.evaluate(async (preferredBackend) => {
      const moduleURL = suffix => {
        const entry = performance.getEntriesByType('resource').find(entry => new URL(entry.name).pathname.endsWith(suffix))
        if (!entry) throw new Error(`Vite did not load ${suffix}`)
        return entry.name
      }
      const { createRenderSurface } = await window.loadCanvasModule(moduleURL('/rendering/createRenderSurface.ts'))
      const { SpreadsheetGeometry } = await window.loadCanvasModule(moduleURL('/rendering/spreadsheet/layout.ts'))
      const { createSpreadsheetScene } = await window.loadCanvasModule(moduleURL('/rendering/spreadsheet/scene.ts'))
      const host = document.createElement('div')
      Object.assign(host.style, { position: 'fixed', left: '1400px', top: '0' })
      document.body.append(host)
      const geometry = new SpreadsheetGeometry({ id: 'edge-test', name: 'Edge test', cells: {}, rowCount: 20,
        columnCount: 10, defaultColumnWidth: 83, defaultRowHeight: 23 })
      const width = 601.25, height = 403.5, dpr = window.devicePixelRatio
      const surface = await createRenderSurface(host, { preferredBackend }), samples = []
      try {
        surface.resize(width, height, dpr)
        const reader = document.createElement('canvas')
        reader.width = surface.canvas.width; reader.height = surface.canvas.height
        const context = reader.getContext('2d')
        if (!context) throw new Error('Canvas2D readback is unavailable')
        const sx = reader.width / width, sy = reader.height / height
        const capture = () => {
          context.drawImage(surface.canvas, 0, 0)
          const { data } = context.getImageData(0, 0, reader.width, reader.height)
          return (x, y) => { const start = (y * reader.width + x) * 4; return Array.from(data.subarray(start, start + 3)).join(',') }
        }
        for (const zoom of [0.8, 1.17, 1.4]) {
          const viewport = { width, height, scrollLeft: 17.3, scrollTop: 11.7, zoom }
          surface.render(createSpreadsheetScene(geometry, viewport, {
            activeCell: 'B3', selectedCells: [], suppressFillHandle: true, interactionTheme: { primary: '#cd3179' },
          }))
          const pixel = capture(), highlight = (x, y) => pixel(x, y) === '205,49,121'
          const rect = geometry.cellRect(2, 1, viewport)
          const midX = Math.round((rect.x + rect.width / 2) * sx), midY = Math.round((rect.y + rect.height / 2) * sy)
          // Selection width is 2 CSS pixels. Placement uses the rounded backing dimensions.
          const stroke = Math.round(2 * dpr)
          const outerStart = (edge, scale) => Math.round((edge + .5) * scale - stroke / 2)
          const left = outerStart(rect.x, sx), right = outerStart(rect.x + rect.width, sx) + stroke - 1
          const top = outerStart(rect.y, sy), bottom = outerStart(rect.y + rect.height, sy) + stroke - 1
          const band = (center, isHighlight) => {
            let count = 0
            for (let pixel = Math.round(center) - 3; pixel <= Math.round(center) + 3; pixel++) if (isHighlight(pixel)) count++
            return count
          }
          samples.push({ zoom, corners: [highlight(left, top), highlight(right, top), highlight(left, bottom), highlight(right, bottom)], thickness: [
            band(rect.y * sy, y => highlight(midX, y)), band((rect.y + rect.height) * sy, y => highlight(midX, y)),
            band(rect.x * sx, x => highlight(x, midY)), band((rect.x + rect.width) * sx, x => highlight(x, midY)),
          ] })
        }
        const split = 43.62, y = 40.31, stroke = { kind: 'line', x1: 4, y1: y, x2: 90, y2: y, width: 1,
          color: 'rgba(34,80,144,0.5)', pixelSnap: true }
        surface.render({ width, height, commands: [
          { ...stroke, clip: { x: 0, y: 0, width: split, height } },
          { ...stroke, clip: { x: split, y: 0, width: width - split, height } },
          { kind: 'line', x1: 20, y1: 70, x2: 70, y2: 70, color: '#ff0000', width: 0 },
          { kind: 'rect', x: 25, y: 90, width: 40, height: 20, fill: 'transparent', stroke: '#ff0000', strokeWidth: 0 },
        ] })
        const pixel = capture(), cross = Math.round(y * sy - 1), seam = Math.round(split * sx), sampleX = Math.round(37 * sx)
        const seamInk = [-2, -1, 0, 1, 2].map(offset => pixel(seam + offset, cross))
        const invisibleInk = [70, 90].flatMap(y => [-1, 0, 1].map(offset => pixel(sampleX, Math.round(y * sy) + offset)))
        return { dpr, backend: surface.backend, reason: surface.canvas.dataset.renderBackendReason, samples, seamInk, invisibleInk }
      } finally { surface.dispose(); host.remove() }
    }, preferredBackend)
    assert.equal(result.backend, preferredBackend, result.reason)
    assert.equal(result.dpr, 1.5)
    for (const sample of result.samples) {
      assert.deepEqual(sample.thickness, [3, 3, 3, 3], `sheet zoom ${sample.zoom}`)
      assert.deepEqual(sample.corners, [true, true, true, true], `sheet zoom ${sample.zoom}`)
    }
    assert.notEqual(result.seamInk[0], '255,255,255')
    assert.equal(new Set(result.seamInk).size, 1, 'no gap or double compositing at the seam')
    assert.ok(result.invisibleInk.every(color => color === '255,255,255'), 'width zero leaves no canvas stroke')
  })
}
