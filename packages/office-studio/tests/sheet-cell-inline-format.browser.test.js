import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

// Draft only: library-owned text/IME hosts and the real workbench; not run.
const route = '/__sheet-cell-inline-format__'
const fixture = readFileSync(new URL('./fixtures/sheet-rich-text-input.html', import.meta.url), 'utf8')
let server, browser, page, baseURL, errors
beforeAll(async () => {
  server = await createServer({ cacheDir: 'test-results/vite-cache/sheet-cell-inline-format', configFile: false, root: process.cwd(), plugins: [vue(), {
    name: 'sheet-inline-format-fixture', configureServer(vite) {
      vite.middlewares.use(route, async (_req, res, next) => {
        try { res.setHeader('Content-Type', 'text/html; charset=utf-8'); res.end(await vite.transformIndexHtml(route, fixture)) }
        catch (error) { next(error) }
      })
    },
  }], server: { host: '127.0.0.1', port: 0, watch: null, hmr: false }, logLevel: 'error' })
  await server.listen()
  const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('Vite did not allocate an HTTP port')
  baseURL = 'http://127.0.0.1:' + address.port + route
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => {
  errors = []; page = await browser.newPage({ viewport: { width: 1440, height: 900 } })
  page.setDefaultTimeout(10_000); page.setDefaultNavigationTimeout(30_000); page.on('pageerror', error => errors.push(error.message))
  await page.addInitScript(() => Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined }))
  await page.goto(baseURL); await expect(grid()).toBeVisible()
}, 60_000)
afterEach(async () => { try { assert.deepEqual(errors, []) } finally { await page?.close() } })
const grid = () => page.getByRole('grid', { name: '工作表画布', exact: true })
const editor = () => page.locator('.canvas-cell-input input, .canvas-cell-input textarea')
const formula = () => page.getByRole('textbox', { name: '公式编辑', exact: true })
const nameBox = () => page.getByRole('textbox', { name: '名称框', exact: true })
const ribbon = id => page.locator('[data-ribbon-item="' + id + '"]:visible').first()
const button = id => ribbon(id).getByRole('button').first()
const snapshot = () => page.evaluate(() => window.richInputFixture.snapshot())
const history = () => page.evaluate(() => window.richInputFixture.history())
async function edit(address = 'A1') {
  await nameBox().fill(address); await nameBox().press('Enter'); await expect(grid()).toBeFocused()
  await grid().press('F2'); await expect(editor()).toBeFocused()
  return editor()
}
async function select(input, start, end = start) {
  await input.evaluate((element, value) => {
    element.focus(); element.setSelectionRange(value.start, value.end)
    element.dispatchEvent(new Event('select', { bubbles: true }))
  }, { start, end })
}
const selection = input => input.evaluate(element => ({ start: element.selectionStart, end: element.selectionEnd }))

async function scriptMenu(label) {
  await button('sheet.menu.font-script').click()
  await page.locator('.ribbon-command-menu:visible').getByRole('menuitem', { name: label, exact: true }).click()
}

test('cell script menu uses the common command and keeps Canvas, content, history and snapshot reopen', async () => {
  await nameBox().fill('A1'); await nameBox().press('Enter')
  const before = await snapshot(), canvas = page.locator('.canvas-surface canvas')
  await canvas.evaluate(element => { element.dataset.scriptMount = 'original' })
  await scriptMenu('上标')
  const after = await snapshot(), cell = after.sheets[0].cells['0:0']
  assert.equal(cell.style.font.script, 'superscript'); assert.equal(cell.value, before.sheets[0].cells['0:0'].value)
  assert.equal(cell.style.font.size, before.sheets[0].cells['0:0'].style.font.size)
  assert.equal(cell.richText.find(run => run.id === 'three').hyperlink, 'https://example.test')
  assert.equal((await history()).undo, 1)
  await expect(canvas).toHaveAttribute('data-script-mount', 'original'); await expect(grid()).toBeFocused()
  await grid().press('Control+z'); assert.deepEqual((await snapshot()).sheets[0].cells['0:0'], before.sheets[0].cells['0:0'])
  await grid().press('Control+y'); assert.deepEqual((await snapshot()).sheets[0].cells['0:0'], cell)
  await page.evaluate(value => window.richInputFixture.reopen(value), after)
  assert.deepEqual((await snapshot()).sheets[0].cells['0:0'], cell)
})

test('script formatting retains an emoji UTF-16 selection and commits one rich-text history record', async () => {
  const input = await edit('D1'), before = await snapshot()
  await select(input, 1, 3); const selected = await selection(input)
  await scriptMenu('上标')
  await expect(input).toBeFocused(); assert.deepEqual(await selection(input), selected)
  assert.deepEqual(await snapshot(), before); assert.equal((await history()).undo, 0)
  await input.press('Enter')
  const saved = await snapshot(), cell = saved.sheets[0].cells['0:3']
  assert.equal(cell.value, 'A🙂B')
  assert.equal(cell.richText.filter(run => run.font?.script === 'superscript').map(run => run.text).join(''), '🙂')
  assert.equal(cell.richText.find(run => run.text === '🙂').font.italic, true)
  assert.equal((await history()).undo, 1)
  await grid().press('Control+z'); assert.deepEqual((await snapshot()).sheets[0].cells['0:3'], before.sheets[0].cells['0:3'])
  await grid().press('Control+y'); assert.deepEqual((await snapshot()).sheets[0].cells['0:3'], cell)
})

test('collapsed baseline typing overrides inherited cell superscript without changing its authored size', async () => {
  await page.evaluate(() => window.richInputFixture.fontScript('superscript', 'D1'))
  const input = await edit('D1'), before = await snapshot(), size = before.sheets[0].cells['0:3'].style.font.size
  await select(input, 4); await scriptMenu('普通基线'); await input.pressSequentially('X')
  assert.deepEqual(await snapshot(), before)
  await input.press('Enter')
  const cell = (await snapshot()).sheets[0].cells['0:3']
  assert.equal(cell.value, 'A🙂BX'); assert.equal(cell.style.font.script, 'superscript'); assert.equal(cell.style.font.size, size)
  assert.equal(cell.richText.filter(run => run.font?.script === 'baseline').map(run => run.text).join(''), 'X')
  assert.equal((await history()).undo, 2); await expect(grid()).toBeFocused()
})

test('fixed editor-only script aliases reject nonediting and composing input, then format the retained draft', async () => {
  const before = await snapshot()
  for (const id of ['sheet.command.set-range-subscript', 'sheet.command.set-range-superscript']) {
    assert.equal(await page.evaluate(value => window.richInputFixture.command(value), id), false)
  }
  assert.deepEqual(await snapshot(), before); assert.equal((await history()).undo, 0)
  const input = await edit('D1'); await select(input, 1, 3)
  await input.evaluate(element => element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true })))
  await page.getByTestId('workbench-ribbon').evaluate(element => element.__vueParentComponent.emit('execute', 'sheet.command.set-range-superscript'))
  assert.deepEqual(await snapshot(), before); assert.equal((await history()).undo, 0)
  await input.evaluate(element => element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true })))
  await select(input, 1, 3)
  await page.getByTestId('workbench-ribbon').evaluate(element => element.__vueParentComponent.emit('execute', 'sheet.command.set-range-subscript'))
  assert.deepEqual(await snapshot(), before)
  await input.press('Enter')
  assert.equal((await snapshot()).sheets[0].cells['0:3'].richText.filter(run => run.font?.script === 'subscript').map(run => run.text).join(''), '🙂')
  assert.equal((await history()).undo, 1)
})

test('rapid plain-text input and unchanged native selection traffic keep the draft without exporting its journal', async () => {
  await edit('I2'); const before = await snapshot()
  await page.evaluate(() => window.richInputFixture.inputTraceReads(true))
  const expected = await editor().evaluate(element => {
    const text = 'abcdefghijklmnopqrstuvwxyz0123456789'.repeat(5)
    element.setSelectionRange(element.value.length, element.value.length)
    for (const char of text) {
      element.dispatchEvent(new InputEvent('beforeinput', { bubbles: true, inputType: 'insertText', data: char }))
      element.value += char
      element.setSelectionRange(element.value.length, element.value.length)
      element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: char }))
      element.dispatchEvent(new Event('select', { bubbles: true }))
      element.dispatchEvent(new KeyboardEvent('keyup', { bubbles: true, key: char }))
    }
    for (let index = 0; index < 30; index++) {
      element.dispatchEvent(new Event('select', { bubbles: true }))
      element.dispatchEvent(new InputEvent('beforeinput', { bubbles: true, inputType: 'insertText', data: '' }))
    }
    return text
  })
  await expect(editor()).toHaveValue(expected); await expect(formula()).toHaveValue(expected)
  assert.equal(await page.evaluate(() => window.richInputFixture.inputTraceReads()), 0)
  assert.deepEqual(await snapshot(), before); assert.equal((await history()).undo, 0)
  await editor().press('Enter'); await expect(editor()).toHaveCount(0)
  const saved = await snapshot(); assert.equal(saved.sheets[0].cells['1:8'].value, expected)
  assert.equal((await history()).undo, 1)
  await grid().press('Control+z'); assert.deepEqual((await snapshot()).sheets[0].cells['1:8'], before.sheets[0].cells['1:8'])
  await grid().press('Control+y'); assert.equal((await snapshot()).sheets[0].cells['1:8'].value, expected)
})

test('plain native input still groups IME candidates and supports draft undo redo before one content commit', async () => {
  await edit('I2')
  await editor().pressSequentially('prefix')
  await editor().evaluate(element => {
    element.setSelectionRange(6, 6)
    element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' }))
    for (const value of ['中', '中文']) {
      element.dispatchEvent(new InputEvent('beforeinput', { bubbles: true, inputType: 'insertCompositionText', data: value, isComposing: true }))
      element.value = 'prefix' + value; element.setSelectionRange(element.value.length, element.value.length)
      element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertCompositionText', data: value, isComposing: true }))
    }
    element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '中文' }))
    element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertFromComposition', data: '中文' }))
  })
  await expect(editor()).toHaveValue('prefix中文'); await expect(formula()).toHaveValue('prefix中文')
  assert.equal((await history()).undo, 0)
  await editor().press('Control+z'); await expect(editor()).toHaveValue('prefix')
  await editor().press('Control+y'); await expect(editor()).toHaveValue('prefix中文')
  await editor().press('Enter'); await expect(editor()).toHaveCount(0)
  assert.equal((await snapshot()).sheets[0].cells['1:8'].value, 'prefix中文')
  assert.equal((await history()).undo, 1)
})

test('rapid source rich-text input keeps run identities and never exports a preview journal on native events', async () => {
  await edit('A1'); const before = await snapshot()
  await page.evaluate(() => window.richInputFixture.inputTraceReads(true))
  await editor().evaluate(element => {
    element.setSelectionRange(2, 2)
    for (let index = 0; index < 80; index++) {
      const at = element.selectionStart
      element.dispatchEvent(new InputEvent('beforeinput', { bubbles: true, inputType: 'insertText', data: 'X' }))
      element.value = element.value.slice(0, at) + 'X' + element.value.slice(at)
      element.setSelectionRange(at + 1, at + 1)
      element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: 'X' }))
      element.dispatchEvent(new Event('select', { bubbles: true }))
    }
  })
  const text = 'ab' + 'X'.repeat(80) + 'abab'
  await expect(editor()).toHaveValue(text); await expect(formula()).toHaveValue(text)
  assert.equal(await page.evaluate(() => window.richInputFixture.inputTraceReads()), 0)
  assert.deepEqual(await snapshot(), before); assert.equal((await history()).undo, 0)
  await editor().press('Enter'); await expect(editor()).toHaveCount(0)
  const saved = (await snapshot()).sheets[0].cells['0:0']
  assert.equal(saved.value, text)
  assert.equal(saved.richText.find(run => run.id === 'one').text, 'ab' + 'X'.repeat(80))
  assert.equal(saved.richText.find(run => run.id === 'two').font.italic, true)
  assert.equal(saved.richText.find(run => run.id === 'three').hyperlink, 'https://example.test')
  assert.equal((await history()).undo, 1)
})

test('Ribbon formats selected cell text, restores native offsets and commits one undoable transaction', async () => {
  const input = await edit(), before = await snapshot()
  await select(input, 2, 4); await button('sheet.command.toggle-bold').click()
  await expect(editor()).toBeFocused(); assert.deepEqual(await selection(editor()), { start: 2, end: 4 })
  assert.equal((await history()).undo, 0); assert.deepEqual(await snapshot(), before)
  await editor().press('Enter'); await expect(editor()).toHaveCount(0)
  const saved = await snapshot(), cell = saved.sheets[0].cells['0:0']
  assert.equal(cell.richText.find(run => run.id === 'two').font.bold, true)
  assert.equal(cell.richText.find(run => run.id === 'two').font.italic, true)
  assert.equal(cell.richText.find(run => run.id === 'three').hyperlink, 'https://example.test')
  assert.equal((await history()).undo, 1)
  await grid().press('Control+z'); assert.deepEqual((await snapshot()).sheets[0].cells['0:0'], before.sheets[0].cells['0:0'])
  await grid().press('Control+y'); assert.deepEqual((await snapshot()).sheets[0].cells['0:0'], cell)
  await page.evaluate(value => window.richInputFixture.reopen(value), saved)
  await edit(); await expect(editor()).toHaveValue('ababab'); await editor().press('Escape')
})

test('formula-bar formatting and style undo/redo share the same draft and one final content history', async () => {
  await edit(); await formula().focus(); await select(formula(), 2, 4)
  await formula().press('Control+u'); assert.equal((await history()).undo, 0)
  await formula().press('Control+z'); await formula().press('Control+y')
  await expect(formula()).toBeFocused(); assert.deepEqual(await selection(formula()), { start: 2, end: 4 })
  await formula().press('Enter')
  const cell = (await snapshot()).sheets[0].cells['0:0']
  assert.equal(cell.richText.find(run => run.id === 'two').font.underline, true); assert.equal((await history()).undo, 1)
})

test('font-family and size popup inputs keep the cell session alive and apply to its stored text range', async () => {
  await edit(); await select(editor(), 1, 3)
  const family = ribbon('sheet.command.set-font-family').locator('input')
  await family.fill('Arial'); await family.press('Enter')
  await expect(editor()).toBeFocused(); assert.deepEqual(await selection(editor()), { start: 1, end: 3 })
  const size = ribbon('sheet.command.set-font-size').locator('input')
  await size.fill('18'); await size.press('Enter')
  await expect(editor()).toBeFocused(); assert.deepEqual(await selection(editor()), { start: 1, end: 3 })
  assert.equal((await history()).undo, 0)
  await editor().press('Enter')
  const runs = (await snapshot()).sheets[0].cells['0:0'].richText, styled = runs.filter(run => run.font?.family === 'Arial')
  assert.equal(styled.map(run => run.text).join(''), 'ba'); assert.ok(styled.every(run => run.font.size === 18))
})

for (const variant of ['classic', 'grid']) test(`${variant} font step buttons preserve the editing range and commit one rich-text history entry`, async () => {
  await page.evaluate(value => window.richInputFixture.appearance(false, value), variant)
  await edit('E1'); const before = await snapshot()
  const size = ribbon('sheet.command.set-font-size').locator('input')
  await select(editor(), 3, 5); await expect(size).toHaveValue('18')
  await button('sheet.command.increase-font-size').click(); await expect(size).toHaveValue('19')
  await expect(editor()).toBeFocused(); assert.deepEqual(await selection(editor()), { start: 3, end: 5 })
  await button('sheet.command.decrease-font-size').click(); await expect(size).toHaveValue('18')
  await select(editor(), 0, 5)
  await button('sheet.command.increase-font-size').click(); await expect(size).toHaveValue('11')
  await button('sheet.command.decrease-font-size').click(); await expect(size).toHaveValue('11')
  await expect(editor()).toBeFocused(); assert.deepEqual(await selection(editor()), { start: 0, end: 5 })
  assert.equal((await history()).undo, 0); assert.deepEqual(await snapshot(), before)
  await editor().press('Enter'); await expect(editor()).toHaveCount(0)
  const cell = (await snapshot()).sheets[0].cells['0:4']
  assert.equal(cell.value, 'A🙂BC'); assert.ok(cell.richText.every(run => run.font.size === 11))
  assert.deepEqual(cell.style.font, before.sheets[0].cells['0:4'].style.font)
  assert.equal((await history()).undo, 1)
  await grid().press('Control+z'); assert.deepEqual((await snapshot()).sheets[0].cells['0:4'], before.sheets[0].cells['0:4'])
  await grid().press('Control+y'); assert.deepEqual((await snapshot()).sheets[0].cells['0:4'], cell)
})

test('Canvas pointer drag selects rich text through the library-owned input and cancellation leaves source content intact', async () => {
  await edit('E1'); const bounds = await editor().boundingBox(), before = await snapshot()
  await page.mouse.move(bounds.x + 3, bounds.y + 8); await page.mouse.down()
  await page.mouse.move(bounds.x + bounds.width - 5, bounds.y + 8, { steps: 6 }); await page.mouse.up()
  assert.deepEqual(await selection(editor()), { start: 0, end: 5 })
  await button('sheet.command.toggle-italic').click(); await expect(editor()).toBeFocused()
  await editor().press('Escape'); assert.deepEqual(await snapshot(), before); assert.equal((await history()).undo, 0)
})

test('Home, End and vertical navigation use the rich font visual lines rather than native uniform-font wrapping', async () => {
  await edit('F1')
  await editor().press('Home'); assert.deepEqual(await selection(editor()), { start: 3, end: 3 })
  await editor().press('ArrowUp'); assert.deepEqual(await selection(editor()), { start: 0, end: 0 })
  await editor().press('End'); assert.deepEqual(await selection(editor()), { start: 2, end: 2 })
  await editor().press('ArrowDown'); const next = await selection(editor())
  assert.ok(next.start >= 3 && next.start <= 5); assert.equal(next.start, next.end)
  await editor().press('Escape'); assert.equal((await history()).undo, 0)
})

test('numeric-looking text can receive a partial font without changing General format or becoming a number', async () => {
  await edit('E2'); await select(editor(), 1, 2)
  await button('sheet.command.toggle-italic').click(); await expect(editor()).toBeFocused(); await editor().press('Enter')
  const cell = (await snapshot()).sheets[0].cells['1:4']
  assert.equal(cell.value, '123'); assert.equal(cell.dataType, 'text'); assert.equal(cell.style.numberFormat, 'General')
  assert.equal(cell.richText.filter(run => run.font?.italic).map(run => run.text).join(''), '2')
  assert.equal((await history()).undo, 1)
})

test('theme/grid changes keep the rich input bridge themed and stale controls cannot publish formatting to a replacement studio', async () => {
  await edit(); await select(editor(), 2, 4)
  await page.evaluate(() => window.richInputFixture.appearance(true, 'grid'))
  await expect(page.locator('.rich-text-editor-active')).toBeVisible()
  assert.equal(await editor().evaluate(element => getComputedStyle(element).color), 'rgba(0, 0, 0, 0)')
  await button('sheet.command.toggle-bold').click(); await expect(editor()).toBeFocused()
  await page.evaluate(() => window.richInputFixture.remember())
  await page.evaluate(() => window.richInputFixture.replaceHost('late input'))
  assert.equal((await history()).undo, 0)
  const cell = (await snapshot()).sheets[0].cells['0:0']
  assert.equal(cell.value, 'ababab'); assert.equal(cell.richText.find(run => run.id === 'two').font.bold, undefined)
})

test('a stationary captured pointer beyond the rich editor keeps scrolling and extending selection without new moves', async () => {
  await edit('G1'); await editor().press('Home')
  const bounds = await editor().boundingBox(), before = await snapshot()
  await page.mouse.move(bounds.x + 6, bounds.y + 10); await page.mouse.down()
  await page.mouse.move(bounds.x + bounds.width + 40, bounds.y + 10)
  const initial = await selection(editor())
  await expect.poll(async () => (await selection(editor())).end).toBeGreaterThan(initial.end + 2)
  const moving = await selection(editor()); assert.equal(moving.start, initial.start)
  await page.mouse.up()
  const released = await selection(editor())
  await page.evaluate(() => new Promise(resolve => { let remaining = 8; const tick = () => --remaining ? requestAnimationFrame(tick) : resolve(); requestAnimationFrame(tick) }))
  assert.deepEqual(await selection(editor()), released)
  await editor().press('Escape'); assert.deepEqual(await snapshot(), before); assert.equal((await history()).undo, 0)
})

test('pointer cancellation stops rich drag scrolling and a replacement gesture can select again without publishing content', async () => {
  await edit('G1'); await editor().press('Home')
  const bounds = await editor().boundingBox(), before = await snapshot()
  await grid().evaluate(element => element.addEventListener('pointerdown', event => { element.dataset.testPointerId = String(event.pointerId) }, { capture: true, once: true }))
  await page.mouse.move(bounds.x + 6, bounds.y + 10); await page.mouse.down()
  await page.mouse.move(bounds.x + bounds.width + 40, bounds.y + 10)
  const initial = await selection(editor())
  await expect.poll(async () => (await selection(editor())).end).toBeGreaterThan(initial.end + 2)
  await grid().evaluate(element => element.dispatchEvent(new PointerEvent('pointercancel', { bubbles: true, pointerId: Number(element.dataset.testPointerId) })))
  const canceled = await selection(editor())
  await page.evaluate(() => new Promise(resolve => { let remaining = 8; const tick = () => --remaining ? requestAnimationFrame(tick) : resolve(); requestAnimationFrame(tick) }))
  assert.deepEqual(await selection(editor()), canceled)
  await page.mouse.up(); await editor().press('Home')
  await page.mouse.move(bounds.x + 6, bounds.y + 10); await page.mouse.down()
  await page.mouse.move(bounds.x + 60, bounds.y + 10); await page.mouse.up()
  assert.ok((await selection(editor())).end > 0)
  await editor().press('Escape'); assert.deepEqual(await snapshot(), before); assert.equal((await history()).undo, 0)
})

test('End on a wrapped rich visual line retains that line through repeated End and Home without changing content', async () => {
  await edit('H1'); const before = await snapshot()
  await editor().press('Home'); await editor().press('ArrowUp'); await editor().press('Home')
  const start = await selection(editor())
  await editor().press('End'); const end = await selection(editor())
  assert.ok(end.end > start.start); assert.equal(end.start, end.end)
  await editor().press('End'); assert.deepEqual(await selection(editor()), end)
  await editor().press('Home'); assert.deepEqual(await selection(editor()), start)
  await editor().press('Escape'); assert.deepEqual(await snapshot(), before); assert.equal((await history()).undo, 0)
})


