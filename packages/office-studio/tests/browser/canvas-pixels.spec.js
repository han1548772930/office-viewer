import assert from 'node:assert/strict'
import { existsSync } from 'node:fs'
import { mkdir, writeFile } from 'node:fs/promises'
import { resolve } from 'node:path'
import { chromium } from '@playwright/test'
import { createServer } from 'vite'
import { afterAll, beforeAll, test } from 'vitest'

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

  const screenshot = await canvas.screenshot()
  const pixels = await page.evaluate(async (base64) => {
    const image = new Image()
    image.src = `data:image/png;base64,${base64}`
    await image.decode()
    const reader = document.createElement('canvas')
    reader.width = image.width
    reader.height = image.height
    const context = reader.getContext('2d')
    if (!context) throw new Error('Canvas2D is unavailable for screenshot pixel inspection')
    context.drawImage(image, 0, 0)
    const data = context.getImageData(0, 0, reader.width, reader.height).data
    let nonWhitePixels = 0
    const colors = new Set()
    for (let offset = 0; offset < data.length; offset += 4) {
      const color = `${data[offset]},${data[offset + 1]},${data[offset + 2]}`
      if (color !== '255,255,255') nonWhitePixels += 1
      if (colors.size < 512) colors.add(color)
    }
    return { width: reader.width, height: reader.height, nonWhitePixels, distinctColors: colors.size }
  }, screenshot.toString('base64'))

  assert.ok(pixels.nonWhitePixels > 1_000, `expected visible grid pixels, got ${pixels.nonWhitePixels}`)
  assert.ok(pixels.distinctColors > 5, `expected grid lines and selection colors, got ${pixels.distinctColors}`)

  await grid.focus()
  await page.keyboard.press('9')
  const editor = page.locator('.canvas-cell-input')
  await editor.waitFor({ state: 'visible' })
  assert.equal(await editor.inputValue(), '9')
  await page.keyboard.press('Enter')
  await page.waitForFunction(() => document.querySelector('.formula-input')?.value === '9')
  await page.waitForTimeout(50)
  const editedScreenshot = await canvas.screenshot()
  assert.notDeepEqual(editedScreenshot, screenshot, 'editing a cell should change the Canvas pixels')

  await mkdir(artifactDirectory, { recursive: true })
  await Promise.all([
    writeFile(resolve(artifactDirectory, 'sheets-canvas-render-report.json'), JSON.stringify({ backend: surface.backend, fallbackReason: surface.fallbackReason, gpu, surface, pixels, pageErrors }, null, 2)),
    writeFile(resolve(artifactDirectory, 'sheets-canvas.png'), screenshot),
    writeFile(resolve(artifactDirectory, 'sheets-canvas-after-edit.png'), editedScreenshot),
  ])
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
    const result = await page.evaluate(async (preferredBackend) => {
      const moduleURL = suffix => {
        const entry = performance.getEntriesByType('resource').find(entry => new URL(entry.name).pathname.endsWith(suffix))
        if (!entry) throw new Error(`Vite did not load ${suffix}`)
        return entry.name
      }
      const { createRenderSurface } = await import(moduleURL('/rendering/createRenderSurface.ts'))
      const { SpreadsheetGeometry } = await import(moduleURL('/rendering/spreadsheet/layout.ts'))
      const { createSpreadsheetScene } = await import(moduleURL('/rendering/spreadsheet/scene.ts'))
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
          const left = Math.round((rect.x + .5) * sx - 1), right = Math.round((rect.x + rect.width + .5) * sx - 1)
          const top = Math.round((rect.y + .5) * sy - 1), bottom = Math.round((rect.y + rect.height + .5) * sy - 1)
          const band = (center, isHighlight) => {
            let count = 0
            for (let pixel = Math.round(center) - 3; pixel <= Math.round(center) + 3; pixel++) if (isHighlight(pixel)) count++
            return count
          }
          samples.push({ zoom, corners: [highlight(left, top), highlight(right + 1, top), highlight(left, bottom + 1), highlight(right + 1, bottom + 1)], thickness: [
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
        return { backend: surface.backend, reason: surface.canvas.dataset.renderBackendReason, samples, seamInk, invisibleInk }
      } finally { surface.dispose(); host.remove() }
    }, preferredBackend)
    assert.equal(result.backend, preferredBackend, result.reason)
    for (const sample of result.samples) {
      assert.deepEqual(sample.thickness, [2, 2, 2, 2], `sheet zoom ${sample.zoom}`)
      assert.deepEqual(sample.corners, [true, true, true, true], `sheet zoom ${sample.zoom}`)
    }
    assert.notEqual(result.seamInk[0], '255,255,255')
    assert.equal(new Set(result.seamInk).size, 1, 'no gap or double compositing at the seam')
    assert.ok(result.invisibleInk.every(color => color === '255,255,255'), 'width zero leaves no canvas stroke')
  })
}
