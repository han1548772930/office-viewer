import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'
import { installCanvasFrameProbe } from './canvas-frame-probe'

const route = '/__sheet-default-style__', fixture = readFileSync(new URL('./fixtures/sheet-default-style.html', import.meta.url), 'utf8')
let server, browser, page, baseURL, errors
beforeAll(async () => {
  server = await createServer({ cacheDir: 'test-results/vite-cache/sheet-default-style', configFile: false, root: process.cwd(), plugins: [vue(), {
    name: 'sheet-default-style-fixture', configureServer(vite) {
      vite.middlewares.use(route, async (_req, res, next) => {
        try { res.setHeader('Content-Type', 'text/html; charset=utf-8'); res.end(await vite.transformIndexHtml(route, fixture)) }
        catch (error) { next(error) }
      })
    },
  }], server: { host: '127.0.0.1', port: 0, watch: null, hmr: false }, logLevel: 'error' })
  await server.listen(); baseURL = `http://127.0.0.1:${server.httpServer.address().port}${route}`
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => {
  errors = []; page = await browser.newPage({ viewport: { width: 1440, height: 900 } })
  page.setDefaultTimeout(10_000); page.setDefaultNavigationTimeout(75_000); page.on('pageerror', error => errors.push(error.message))
  await page.addInitScript(() => Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined }))
  await page.goto(baseURL); await expect(grid()).toBeVisible({ timeout: 20_000 })
}, 110_000)
afterEach(async () => { try { assert.deepEqual(errors, []) } finally { await page?.close() } })
const grid = () => page.getByRole('grid', { name: '工作表画布', exact: true })
const editor = () => page.locator('.canvas-cell-input input, .canvas-cell-input textarea')
const nameBox = () => page.getByRole('textbox', { name: '名称框', exact: true })
const snapshot = () => page.evaluate(() => window.styleFixture.snapshot())
async function edit(address) {
  await nameBox().fill(address); await nameBox().press('Enter'); await grid().press('F2'); await expect(editor()).toBeFocused()
}

test('blank cells use their column font in the Ant input bridge without creating content', async () => {
  const before = await snapshot(); await edit('A2')
  const font = await editor().evaluate(element => getComputedStyle(element).fontFamily)
  assert.ok(font.includes('Courier New')); assert.deepEqual(await snapshot(), before)
  await editor().press('Escape'); assert.equal((await snapshot()).sheets[0].cells['1:0'], undefined)
})

test('a row-font update during a blank edit preserves the input and remains inherited after commit', async () => {
  await edit('B2'); await editor().fill('new text')
  await page.evaluate(() => window.styleFixture.row(1, { ff: 'Inter', fs: 20 }))
  await expect(editor()).toHaveValue('new text')
  assert.ok((await editor().evaluate(element => getComputedStyle(element).fontFamily)).includes('Inter'))
  await editor().press('Enter')
  const cell = (await snapshot()).sheets[0].cells['1:1']
  assert.equal(cell.value, 'new text'); assert.equal(cell.style.font.family, 'Inter'); assert.equal(cell.authoredStyle.font, undefined)
})

test('resetting direct and rich-run font formatting restores row and column defaults', async () => {
  await page.evaluate(() => window.styleFixture.clearFont('A1'))
  const cell = (await snapshot()).sheets[0].cells['0:0']
  assert.equal(cell.style.font.family, 'Georgia'); assert.equal(cell.style.font.size, 16)
  assert.equal(cell.richText[0].font?.family, undefined); assert.equal(cell.richText[0].font?.size, undefined)
  assert.equal(cell.richText[1].vendor.keep, 1)
  await edit('A1'); await expect(editor()).toHaveValue('abc'); await editor().press('Escape')
})

test('inherited percentage formatting controls a blank-cell input and survives snapshot reopening', async () => {
  await edit('D2'); await editor().fill('25%'); await editor().press('Enter')
  const before = await snapshot(), cell = before.sheets[0].cells['1:3']
  assert.equal(cell.value, 0.25); assert.equal(cell.style.font.family, 'Arial')
  await page.evaluate(() => window.styleFixture.reopen())
  await expect(grid()).toBeVisible({ timeout: 20_000 })
  const reopened = await snapshot(); assert.equal(reopened.sheets[0].cells['1:3'].value, 0.25)
  assert.deepEqual(reopened.sheets[0].columnStyles, before.sheets[0].columnStyles)
})

test('theme and Ribbon layout changes keep inherited content and the Ant-owned input host', async () => {
  await edit('A2'); const before = await snapshot()
  await page.evaluate(() => window.styleFixture.appearance(true, 'grid'))
  await expect(editor()).toBeVisible()
  assert.ok((await editor().evaluate(element => element.className)).includes('ant-'))
  assert.deepEqual(await snapshot(), before)
  await page.evaluate(() => window.styleFixture.appearance(false, 'classic'))
  await expect(editor()).toHaveValue(''); assert.deepEqual(await snapshot(), before)
})

for (const address of ['A1', 'A2']) test(`imported ${address} retains font, decorations and fill in its input bridge`, async () => {
  await page.evaluate(() => window.styleFixture.loadImported())
  const before = await snapshot()
  await edit(address)
  const styles = await editor().evaluate(element => {
    const css = getComputedStyle(element), root = getComputedStyle(element.closest('.canvas-cell-input'))
    return { font: css.fontFamily, size: css.fontSize, weight: css.fontWeight, italic: css.fontStyle,
      color: css.color, decoration: css.textDecorationLine, align: css.textAlign, background: root.backgroundColor }
  })
  assert.ok(styles.font.includes('Georgia'), JSON.stringify(styles))
  assert.equal(styles.size, '32px', JSON.stringify(styles))
  assert.equal(styles.weight, '600', JSON.stringify(styles))
  assert.equal(styles.italic, 'italic', JSON.stringify(styles))
  assert.equal(styles.color, 'rgb(176, 32, 64)', JSON.stringify(styles))
  assert.equal(styles.align, 'center', JSON.stringify(styles))
  assert.ok(styles.decoration.includes('underline'), JSON.stringify(styles))
  assert.ok(styles.decoration.includes('line-through'), JSON.stringify(styles))
  assert.equal(styles.background, 'rgb(255, 242, 204)', JSON.stringify(styles))
  await editor().press('Escape')
  assert.deepEqual(await snapshot(), before)
})

test('large imported font grows a short-row editor and keeps the geometry stroke at every zoom', async () => {
  await page.evaluate(() => window.styleFixture.loadImported())
  const before = await snapshot()
  for (const zoom of [0.5, 1, 2]) {
    await page.evaluate(value => window.styleFixture.zoom(value), zoom)
    await edit('A3')
    const metrics = await editor().evaluate(element => {
      const root = element.closest('.canvas-cell-input'), css = getComputedStyle(root)
      return { font: parseFloat(getComputedStyle(element).fontSize), height: root.getBoundingClientRect().height,
        stroke: parseFloat(css.borderLeftWidth), padding: parseFloat(css.paddingLeft), boxSizing: css.boxSizing }
    })
    assert.equal(metrics.font, 32 * zoom)
    assert.equal(metrics.stroke, 2)
    assert.equal(metrics.boxSizing, 'border-box')
    assert.equal(metrics.padding + metrics.stroke / 2, 6 * zoom)
    assert.ok(metrics.height >= 38.4 * zoom + 6 * zoom + 2 - 0.1, JSON.stringify(metrics))
    await editor().press('Escape')
  }
  assert.deepEqual((await snapshot()).sheets[0].cells, before.sheets[0].cells)
})

test('imported edit commit, undo, redo and reopening retain authored styles in both themes', async () => {
  await page.evaluate(() => window.styleFixture.loadImported())
  const initial = await snapshot(), original = initial.sheets[0].cells['0:0']
  for (const dark of [false, true]) {
    await page.evaluate(value => window.styleFixture.appearance(value), dark)
    await edit('A1'); await editor().fill('Changed text'); await editor().press('Enter')
    let saved = (await snapshot()).sheets[0].cells['0:0']
    assert.equal(saved.value, 'Changed text'); assert.deepEqual(saved.style, original.style)
    await page.evaluate(() => window.styleFixture.undo())
    assert.deepEqual((await snapshot()).sheets[0].cells['0:0'], original)
    await page.evaluate(() => window.styleFixture.redo())
    assert.deepEqual((await snapshot()).sheets[0].cells['0:0'], saved)
    await page.evaluate(() => window.styleFixture.undo())
  }
  await page.evaluate(() => window.styleFixture.reopen())
  assert.deepEqual((await snapshot()).sheets[0].cells['0:0'].style, original.style)
})

async function canvasColors(locator) {
  return locator.evaluate(async element => {
    await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))
    const canvas = element.__officeFrameProbe
    if (!canvas || canvas.width !== element.width || canvas.height !== element.height) throw new Error('Missing imported sheet frame')
    const context = canvas.getContext('2d')
    const data = context.getImageData(0, 0, canvas.width, canvas.height).data
    let ink = 0, fill = 0, border = 0
    for (let at = 0; at < data.length; at += 4) {
      if (data[at] === 176 && data[at + 1] === 32 && data[at + 2] === 64) ink++
      if (data[at] === 255 && data[at + 1] === 242 && data[at + 2] === 204) fill++
      // Thin, antialiased green strokes can blend with the background.
      if (data[at + 1] >= 80 && data[at + 1] > data[at] + 35 && data[at + 1] > data[at + 2] + 35) border++
    }
    return { ink, fill, border }
  })
}

test('Canvas colors and the native editor retain imported styles across themes and cancel', async () => {
  await page.evaluate(installCanvasFrameProbe, '.canvas-surface canvas')
  await page.evaluate(() => window.styleFixture.loadImported())
  const canvas = page.locator('.canvas-surface canvas'), before = await snapshot()
  await expect(canvas).toHaveAttribute('data-render-backend', 'canvas2d')
  for (const dark of [false, true]) {
    await page.evaluate(value => window.styleFixture.appearance(value), dark)
    await page.evaluate(() => document.fonts.ready.then(() => undefined))
    const resting = await canvasColors(canvas)
    assert.ok(resting.ink > 50 && resting.fill > 1000 && resting.border > 50, JSON.stringify(resting))
    await edit('A1')
    await expect(editor()).toBeVisible()
    await expect(editor()).toHaveValue('Styled text')
    await expect(editor()).toHaveCSS('color', 'rgb(176, 32, 64)')
    await expect(editor()).toHaveCSS('-webkit-text-fill-color', 'rgb(176, 32, 64)')
    await expect(page.locator('.canvas-cell-input')).toHaveCSS('background-color', 'rgb(255, 242, 204)')
    const editing = await editor().evaluate(input => {
      const root = input.closest('.canvas-cell-input'), box = input.getBoundingClientRect()
      const css = getComputedStyle(input)
      const context = document.createElement('canvas').getContext('2d')
      context.font = css.font
      const text = context.measureText(input.value)
      return { hit: root.contains(document.elementFromPoint(box.x + box.width / 2, box.y + box.height / 2)),
        visible: input.checkVisibility({ checkOpacity: true, checkVisibilityCSS: true }),
        fits: text.width > 0 && text.width <= box.width && text.actualBoundingBoxAscent + text.actualBoundingBoxDescent <= box.height,
        fillArea: root.clientWidth * root.clientHeight }
    })
    assert.ok(editing.hit && editing.visible && editing.fits && editing.fillArea > 1000, JSON.stringify(editing))
    await editor().press('Escape')
    await expect(editor()).toBeHidden()
    const restored = await canvasColors(canvas)
    assert.deepEqual(restored, resting)
  }
  assert.deepEqual(await snapshot(), before)
})

test('high-DPI Canvas and the available backend keep imported author colors during editing', async () => {
  await page.close()
  page = await browser.newPage({ viewport: { width: 1440, height: 900 }, deviceScaleFactor: 2 })
  page.on('pageerror', error => errors.push(error.message))
  await page.addInitScript(installCanvasFrameProbe, '.canvas-surface canvas')
  await page.goto(baseURL); await expect(grid()).toBeVisible({ timeout: 20_000 })
  await page.evaluate(() => window.styleFixture.loadImported())
  await page.evaluate(() => document.fonts.ready.then(() => undefined))
  const canvas = page.locator('.canvas-surface canvas')
  await expect(canvas).toHaveAttribute('data-render-backend', /^(canvas2d|webgpu)$/)
  const geometry = await canvas.evaluate(element => ({ width: element.width, cssWidth: element.clientWidth, dpr: devicePixelRatio }))
  assert.ok(Math.abs(geometry.dpr - 2) < 1e-6); assert.ok(geometry.width >= geometry.cssWidth * 2 - 1)
  const ink = await canvasColors(canvas)
  assert.ok(ink.ink > 50 && ink.fill > 1000 && ink.border > 50, JSON.stringify(ink))
  await edit('A1'); await expect(editor()).toHaveCSS('font-size', '32px')
  await expect(editor()).toHaveCSS('text-decoration-line', 'underline line-through')
  await editor().press('Escape')
})
