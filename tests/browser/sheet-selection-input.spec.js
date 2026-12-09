import assert from 'node:assert/strict'
import { installSheetCanvasFrameClock, sheetCanvasFrames } from '../../packages/office-studio/tests/canvas-browser-helpers.js'
import { fileURLToPath } from 'node:url'
import { test, expect } from '@playwright/test'

const fixturePath = fileURLToPath(new URL('../../packages/office-studio/tests/fixtures/sheet-selection-input.html', import.meta.url))
const baseURL = '/@fs/' + fixturePath.replaceAll('\\', '/')
let page, errors
test.use({ viewport: { width: 1440, height: 900 } })
test.beforeEach(async ({ page: testPage }) => {
  page = testPage
  errors = []; 
  page.setDefaultTimeout(10_000); page.setDefaultNavigationTimeout(30_000); page.on('pageerror', error => errors.push(error.message))
  await page.addInitScript(() => Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined }))
  await page.goto(baseURL); await expect(grid()).toBeVisible()
})
test.afterEach(() => assert.deepEqual(errors, []))

const grid = () => page.getByRole('grid', { name: '工作表画布', exact: true })
const editor = () => page.locator('.canvas-cell-input input, .canvas-cell-input textarea')
const formula = () => page.getByRole('textbox', { name: '公式编辑', exact: true })
const nameBox = () => page.getByRole('textbox', { name: '名称框', exact: true })
const snapshot = id => page.evaluate(value => window.selectionInputFixture.snapshot(value), id)
const selection = () => page.evaluate(() => window.selectionInputFixture.selection())
const history = id => page.evaluate(value => window.selectionInputFixture.history(value), id)
const rangeCoordinates = state => state.ranges.map(({ startRow, endRow, startColumn, endColumn }) => [startRow, endRow, startColumn, endColumn])
async function select(address) {
  await nameBox().fill(address); await nameBox().press('Enter'); await expect(grid()).toBeFocused()
}
async function edit(address) {
  await select(address); await grid().press('F2'); await expect(editor()).toBeFocused()
  return editor()
}
async function selectMultiple() {
  await page.evaluate(() => window.selectionInputFixture.select(['A1:C2', 'F6:G7'],
    { activeRangeIndex: 0, primary: { row: 0, column: 1 } }))
  await grid().focus()
  await expect(formula()).toHaveValue('4')
}
async function point(row, column, axis) {
  const rect = await page.evaluate(({ row, column }) => window.selectionInputFixture.rect(row, column, false), { row, column })
  const bounds = await grid().boundingBox()
  return { x: axis === 'row' ? bounds.x + 20 : rect.x + rect.width / 2,
    y: axis === 'column' ? bounds.y + 13 : rect.y + rect.height / 2 }
}

test('ordinary clicks paint the selected cell at its target on the first frame', async () => {
  await installSheetCanvasFrameClock(page)
  await page.evaluate(() => window.selectionInputFixture.seed({ freeze: { rows: 2, columns: 2 } }))
  await select('C3')
  await page.locator('.canvas-scroll').evaluate(element => { element.scrollTop = 26; element.scrollLeft = 40 })
  await page.clock.runFor(64)
  const before = await history(), gridBox = await grid().boundingBox()

  for (const [row, column] of [[4, 4], [3, 3], [0, 0]]) {
    const target = await page.evaluate(([r, c]) => window.selectionInputFixture.rect(r, c), [row, column])
    await page.mouse.move(target.x + target.width / 2, target.y + target.height / 2)
    await page.clock.runFor(32)
    await page.evaluate(() => { window.sheetCanvasFrameLog = [] })
    await page.mouse.down()
    assert.deepEqual((await selection()).primary, { row, column })
    await page.clock.runFor(32)
    const [first] = await sheetCanvasFrames(page)
    const edges = first.rects.filter(rect => rect.color.toLowerCase() === '#3064c7')
    const x = target.x - gridBox.x, y = target.y - gridBox.y
    const middleX = x + target.width / 2, middleY = y + target.height / 2
    assert.ok(edges.some(rect => rect.width === 2 && Math.abs(rect.x - x) <= 1
      && rect.y <= middleY && rect.y + rect.height > middleY))
    assert.ok(edges.some(rect => rect.height === 2 && Math.abs(rect.y - y) <= 1
      && rect.x <= middleX && rect.x + rect.width > middleX))
    await page.mouse.up()
  }
  assert.deepEqual(await history(), before)
})

test('wheel input commits its offsets immediately and paints the latest frozen viewport once', async () => {
  await installSheetCanvasFrameClock(page)
  await page.evaluate(() => window.selectionInputFixture.seed({ freeze: { rows: 2, columns: 2 } }))
  await select('C3'); await page.clock.runFor(64)
  const before = await history(), frozen = await point(0, 0)
  const wheel = await page.evaluate(() => {
    const scroll = document.querySelector('.canvas-scroll')
    const { scrollLeft, scrollTop } = scroll
    window.sheetCanvasFrameLog = []
    const dispatch = options => !scroll.dispatchEvent(new WheelEvent('wheel', { bubbles: true, cancelable: true, ...options }))
    const handled = [dispatch({ deltaY: .5 }), dispatch({ deltaY: .5 }), dispatch({ deltaY: 51 }), dispatch({ deltaX: -3, deltaY: 14, shiftKey: true })]
    return { handled, left: scroll.scrollLeft - scrollLeft, top: scroll.scrollTop - scrollTop }
  })
  assert.deepEqual(wheel, { handled: [true, true, true, true], left: 42, top: 52 })
  await page.clock.runFor(64)
  assert.equal((await sheetCanvasFrames(page)).length, 1)
  assert.deepEqual(await point(0, 0), frozen)
  const target = await point(6, 5)
  await page.mouse.click(target.x, target.y)
  assert.deepEqual((await selection()).primary, { row: 6, column: 5 })
  assert.deepEqual(await history(), before)
})

async function assertFractionalWheel() {
  await page.evaluate(() => window.selectionInputFixture.seed({ freeze: { rows: 2, columns: 2 } }))
  await select('C3')
  const before = await history()
  const result = await page.evaluate(() => {
    const scroll = document.querySelector('.canvas-scroll')
    const dispatch = deltaY => scroll.dispatchEvent(new WheelEvent('wheel', { bubbles: true, cancelable: true, deltaY }))
    const start = scroll.scrollTop
    for (let index = 0; index < 16; index++) dispatch(.25)
    const forward = scroll.scrollTop - start
    for (let index = 0; index < 16; index++) dispatch(-.25)
    const reversed = scroll.scrollTop - start
    dispatch(-1e9); dispatch(-1e9)
    const top = scroll.scrollTop
    dispatch(8)
    const fromTop = scroll.scrollTop
    dispatch(1e9); dispatch(1e9)
    const bottom = scroll.scrollTop
    dispatch(-8)
    return { forward, reversed, top, fromTop, fromBottom: bottom - scroll.scrollTop, pixel: 1 / devicePixelRatio }
  })
  assert.ok(Math.abs(result.forward - 4) < .01)
  // Native scroll offsets are quantized; a retained subpixel remainder is
  // acceptable, while repeated gestures must not lose whole physical pixels.
  assert.ok(Math.abs(result.reversed) <= result.pixel + .00001, JSON.stringify(result))
  assert.equal(result.top, 0); assert.ok(Math.abs(result.fromTop - 8) < .01)
  assert.ok(Math.abs(result.fromBottom - 8) < .01)
  assert.deepEqual(await history(), before)
}

test('fractional wheel deltas accumulate and reversing at either scroll edge has no hidden backlog', assertFractionalWheel)
for (const dpr of [1.25, 1.5, 2]) test.describe(`fractional wheel DPR ${dpr}`, () => {
  test.use({ deviceScaleFactor: dpr })
  test('accumulation and scroll-edge reversal preserve physical pixel remainders', assertFractionalWheel)
})

test('copy source marks advance until disabled, reduced motion or hidden-page lifecycle stops their Canvas frames', async () => {
  await installSheetCanvasFrameClock(page)
  await select('A1:B2'); await grid().press('Control+c'); await page.clock.runFor(160)
  let count = (await sheetCanvasFrames(page)).length
  await page.clock.runFor(160); assert.ok((await sheetCanvasFrames(page)).length > count + 5)
  await page.evaluate(() => { Object.defineProperty(document, 'hidden', { configurable: true, value: true }); document.dispatchEvent(new Event('visibilitychange')) })
  count = (await sheetCanvasFrames(page)).length
  await page.clock.runFor(1100); assert.equal((await sheetCanvasFrames(page)).length, count)
  await page.evaluate(() => { delete document.hidden; document.dispatchEvent(new Event('visibilitychange')) })
  await page.clock.runFor(64); assert.ok((await sheetCanvasFrames(page)).length > count)
  const before = await selection()
  await page.evaluate(() => window.selectionInputFixture.active(false)); await page.clock.runFor(64)
  count = (await sheetCanvasFrames(page)).length
  await page.clock.runFor(1100); assert.equal((await sheetCanvasFrames(page)).length, count)
  await page.evaluate(() => window.selectionInputFixture.active(true)); await page.clock.runFor(128)
  assert.ok((await sheetCanvasFrames(page)).length > count); assert.deepEqual(await selection(), before)
  await page.emulateMedia({ reducedMotion: 'reduce' }); await page.clock.runFor(64)
  count = (await sheetCanvasFrames(page)).length
  await page.clock.runFor(1100); assert.equal((await sheetCanvasFrames(page)).length, count)
  await grid().press('Escape'); await page.clock.runFor(64)
  count = (await sheetCanvasFrames(page)).length
  await page.clock.runFor(1100); assert.equal((await sheetCanvasFrames(page)).length, count)
})

test('a captured pointer keeps extending at the edge and stops scheduling Canvas frames at the native scroll bound', async () => {
  await installSheetCanvasFrameClock(page)
  await select('C3'); await page.clock.runFor(64)
  const start = await point(2, 2), bounds = await grid().boundingBox()
  await page.mouse.move(start.x, start.y); await page.mouse.down()
  await page.mouse.move(bounds.x + bounds.width - 20, bounds.y + bounds.height - 5); await page.clock.runFor(64)
  const scroll = () => grid().locator('.canvas-scroll').evaluate(element => ({ left: element.scrollLeft, top: element.scrollTop }))
  const first = await scroll(), selected = await selection()
  assert.ok(first.left > 0 && first.top > 0)
  await page.clock.runFor(64)
  const second = await scroll()
  assert.ok(second.left > first.left && second.top > first.top)
  assert.ok((await selection()).ranges[0].endRow >= selected.ranges[0].endRow)
  await grid().locator('.canvas-scroll').evaluate(element => { element.scrollLeft = element.scrollWidth; element.scrollTop = element.scrollHeight })
  await page.clock.runFor(64)
  const count = (await sheetCanvasFrames(page)).length
  await page.clock.runFor(500); assert.equal((await sheetCanvasFrames(page)).length, count)
  await page.mouse.up(); assert.equal((await history()).undo, 0)
})

test('API multiple selections project into the Canvas and Enter/Tab traverse them without content history', async () => {
  await selectMultiple()
  const before = await selection(), depth = await history()
  assert.deepEqual(rangeCoordinates(before), [[0, 1, 0, 2], [5, 6, 5, 6]])
  await grid().press('Tab')
  assert.deepEqual((await selection()).primary, { row: 0, column: 2 })
  await grid().press('Enter')
  assert.deepEqual((await selection()).primary, { row: 1, column: 2 })
  await grid().press('Shift+Tab'); await grid().press('Shift+Enter')
  assert.deepEqual((await selection()).primary, { row: 0, column: 1 })
  assert.deepEqual((await selection()).ranges, before.ranges)
  assert.deepEqual(await history(), depth); await expect(editor()).toHaveCount(0)
})

test('a primary cell edit commits once, preserves multiple selections in history and reopens its typed value', async () => {
  await selectMultiple()
  const before = await selection()
  await grid().press('F2'); await editor().fill('12.5%'); await editor().press('Tab')
  await expect(editor()).toHaveCount(0); await expect(grid()).toBeFocused()
  const saved = await snapshot()
  assert.equal(saved.sheets[0].cells['0:1'].value, .125)
  assert.deepEqual((await selection()).ranges, before.ranges); assert.deepEqual((await selection()).primary, { row: 0, column: 2 })
  assert.equal((await history()).undo, 1); assert.equal((await history()).emits, 1)
  const commands = await page.evaluate(() => window.selectionInputFixture.commands())
  assert.ok(commands.some(command => command.id === 'sheet.command.commit-cell-input'))
  await grid().press('Control+z')
  assert.equal((await snapshot()).sheets[0].cells['0:1'].value, 4); assert.deepEqual(await selection(), before)
  await grid().press('Control+y'); assert.equal((await snapshot()).sheets[0].cells['0:1'].value, .125)
  assert.deepEqual(await selection(), before)
  await page.evaluate(value => window.selectionInputFixture.reopen(value), saved)
  const input = await edit('B1'); await expect(input).toHaveValue('12.5%'); await input.press('Escape')
})

test('rejected and canceled input keeps its draft, selection and Tab origin until Escape', async () => {
  await page.evaluate(() => window.selectionInputFixture.seed({ entries: [{ value: 5 }] }))
  await page.evaluate(() => window.selectionInputFixture.validation('stop'))
  let input = await edit('A1')
  const before = await selection(), depth = await history()
  await input.fill('30'); await input.press('Enter'); await input.press('Tab')
  await expect(input).toHaveValue('30'); await expect(input).toBeFocused()
  assert.deepEqual(await selection(), before); assert.deepEqual(await history(), depth)
  assert.equal((await snapshot()).sheets[0].cells['0:0'].value, 5)
  await input.press('Escape'); await expect(grid()).toBeFocused(); await expect(formula()).toHaveValue('5')
  await select('B2'); await grid().press('Tab')
  const origin = await page.evaluate(() => window.selectionInputFixture.tabOrigin())
  input = editor(); await grid().press('F2'); await input.fill('99')
  await page.evaluate(() => window.selectionInputFixture.cancel(true))
  await input.press('Enter'); await expect(input).toHaveValue('99')
  assert.deepEqual(await page.evaluate(() => window.selectionInputFixture.tabOrigin()), origin)
  assert.deepEqual((await selection()).primary, { row: 1, column: 2 })
  assert.equal((await history()).undo, 0)
  await input.press('Escape'); await expect(grid()).toBeFocused()
})

test('warning validation commits the typed input with the actual warning and one content entry', async () => {
  await page.evaluate(() => window.selectionInputFixture.seed({ entries: [{ value: 5 }] }))
  await page.evaluate(() => window.selectionInputFixture.validation('warning'))
  const input = await edit('A1'); await input.fill('30'); await input.press('Tab')
  await expect(editor()).toHaveCount(0)
  assert.equal((await snapshot()).sheets[0].cells['0:0'].value, 30); assert.equal((await history()).undo, 1)
  const notices = await page.evaluate(() => window.selectionInputFixture.notifications())
  assert.ok(notices.some(item => item.type === 'warning' && item.message.includes('整数范围')))
  assert.deepEqual((await selection()).primary, { row: 0, column: 1 })
})

test('composition in either Ant Input bridge does not commit until composition ends', async () => {
  await page.evaluate(() => window.selectionInputFixture.seed({ entries: [{ value: '甲' }] }))
  let input = await edit('A1')
  await input.dispatchEvent('compositionstart', { data: '中' }); await input.fill('中文')
  await input.press('Enter'); assert.equal((await history()).undo, 0); await expect(input).toHaveValue('中文')
  await input.dispatchEvent('compositionend', { data: '中文' }); await input.press('Enter')
  assert.equal((await snapshot()).sheets[0].cells['0:0'].value, '中文'); assert.equal((await history()).undo, 1)
  await select('A1'); input = formula(); await input.focus(); await input.fill('组合文本')
  await input.dispatchEvent('compositionstart', { data: '文本' })
  await expect(page.getByRole('button', { name: '确认编辑', exact: true })).toBeDisabled()
  await input.press('Enter'); assert.equal((await history()).undo, 1)
  await input.dispatchEvent('compositionend', { data: '组合文本' })
  await input.press('Enter'); assert.equal((await snapshot()).sheets[0].cells['0:0'].value, '组合文本')
  assert.equal((await history()).undo, 2)
})

test('editing a visible representative of a hidden merge owner updates only its persisted main cell', async () => {
  await page.evaluate(() => window.selectionInputFixture.seed({
    entries: [{ value: 'owner' }], merges: [{ startRow: 0, endRow: 1, startCol: 0, endCol: 1 }],
    rowHiddenSpans: [{ start: 0, end: 0, value: true }], columnHiddenSpans: [{ start: 0, end: 0, value: true }],
  }))
  const input = await edit('B2')
  await expect(input).toHaveValue('owner'); await expect(formula()).toHaveValue('owner')
  const before = await selection()
  assert.deepEqual(before.primary, { row: 1, column: 1 })
  await input.fill('owner-new'); await input.press('Tab')
  assert.equal((await snapshot()).sheets[0].cells['0:0'].value, 'owner-new')
  assert.equal((await snapshot()).sheets[0].cells['1:1'], undefined)
  const next = await selection(); assert.ok(next.primary.row >= 1 && next.primary.column >= 2)
  await grid().press('Control+z'); assert.equal((await snapshot()).sheets[0].cells['0:0'].value, 'owner')
  assert.deepEqual(await selection(), before)
})

test('pointer selection covers the full imported merge and refreshes its cached bounds after same-sheet replacement', async () => {
  const seed = (endRow, endCol) => page.evaluate(({ endRow, endCol }) => window.selectionInputFixture.seed({
    entries: [{ row: 1, column: 1, value: 'Imported merge owner' }],
    merges: [{ startRow: 1, endRow, startCol: 1, endCol }],
  }), { endRow, endCol })
  await seed(3, 3)
  const before = await snapshot(), depth = await history(), target = await point(3, 3)
  await page.mouse.click(target.x, target.y)
  assert.deepEqual(rangeCoordinates(await selection()), [[1, 3, 1, 3]])
  assert.deepEqual((await selection()).primary, { row: 1, column: 1 })
  await expect(formula()).toHaveValue('Imported merge owner')
  assert.deepEqual(await history(), depth); assert.deepEqual(await snapshot(), before)
  await seed(4, 4)
  const replacement = await snapshot(), replacementDepth = await history(), inside = await point(4, 4)
  await page.mouse.click(inside.x, inside.y)
  assert.deepEqual(rangeCoordinates(await selection()), [[1, 4, 1, 4]])
  assert.deepEqual(await history(), replacementDepth); assert.deepEqual(await snapshot(), replacement)
})

test('drag extension retains the press cell through forward, reverse and return-to-origin movements', async () => {
  await page.evaluate(() => window.selectionInputFixture.seed({ entries: [
    { row: 2, column: 2, value: 'press origin' }, { row: 5, column: 5, value: 'drag endpoint' },
  ] }))
  const depth = await history(), start = await point(2, 2)
  await page.mouse.move(start.x, start.y); await page.mouse.down()
  for (const [row, column, range] of [
    [5, 5, [2, 5, 2, 5]], [0, 0, [0, 2, 0, 2]], [2, 2, [2, 2, 2, 2]], [5, 5, [2, 5, 2, 5]],
  ]) {
    const end = await point(row, column)
    await page.mouse.move(end.x, end.y, { steps: 4 })
    assert.deepEqual((await selection()).primary, { row: 2, column: 2 })
    assert.deepEqual(rangeCoordinates(await selection()), [range])
    await expect(formula()).toHaveValue('press origin')
  }
  await page.mouse.up()
  const released = await selection(), outside = await point(7, 7)
  await page.mouse.move(outside.x, outside.y)
  assert.deepEqual(await selection(), released); assert.deepEqual(await history(), depth)
  await grid().press('F2'); await expect(editor()).toHaveValue('press origin')
  await editor().fill('edited origin'); await editor().press('Enter')
  assert.equal((await snapshot()).sheets[0].cells['2:2'].value, 'edited origin')
  assert.equal((await snapshot()).sheets[0].cells['5:5'].value, 'drag endpoint')
})

test('Ctrl-added drag keeps its new primary while Shift-click keeps the existing anchor', async () => {
  await select('A1:B2')
  const depth = await history(), start = await point(4, 4), end = await point(6, 6)
  await page.keyboard.down('Control'); await page.mouse.move(start.x, start.y); await page.mouse.down()
  await page.mouse.move(end.x, end.y, { steps: 4 }); await page.mouse.up(); await page.keyboard.up('Control')
  assert.deepEqual((await selection()).primary, { row: 4, column: 4 })
  assert.deepEqual(rangeCoordinates(await selection()), [[0, 1, 0, 1], [4, 6, 4, 6]])
  await select('E5')
  const reverse = await point(2, 2)
  await page.keyboard.down('Shift'); await page.mouse.click(reverse.x, reverse.y); await page.keyboard.up('Shift')
  assert.deepEqual((await selection()).primary, { row: 4, column: 4 })
  assert.deepEqual(rangeCoordinates(await selection()), [[2, 4, 2, 4]])
  assert.deepEqual(await history(), depth)
})

test('Shift and pointer drag close over all intersecting imported merges instead of stopping at the clicked cell', async () => {
  await page.evaluate(() => window.selectionInputFixture.seed({ merges: [
    { startRow: 1, endRow: 2, startCol: 1, endCol: 3 },
    { startRow: 3, endRow: 4, startCol: 2, endCol: 4 },
  ] }))
  const before = await snapshot(), depth = await history()
  await select('A1')
  const end = await point(3, 1)
  await page.keyboard.down('Shift'); await page.mouse.click(end.x, end.y); await page.keyboard.up('Shift')
  assert.deepEqual(rangeCoordinates(await selection()), [[0, 4, 0, 4]])
  assert.deepEqual((await selection()).primary, { row: 0, column: 0 })
  await select('A1')
  const start = await point(0, 0)
  await page.mouse.move(start.x, start.y); await page.mouse.down()
  await page.mouse.move(end.x, end.y, { steps: 6 }); await page.mouse.up()
  assert.deepEqual(rangeCoordinates(await selection()), [[0, 4, 0, 4]])
  assert.deepEqual((await selection()).primary, { row: 0, column: 0 })
  assert.deepEqual(await history(), depth); assert.deepEqual(await snapshot(), before)
})

test('Ctrl toggles an entire merge without leaving holes and preserves the remaining primary and content history', async () => {
  await page.evaluate(() => window.selectionInputFixture.seed({ merges: [{ startRow: 1, endRow: 2, startCol: 1, endCol: 3 }] }))
  const before = await snapshot(), depth = await history(), owner = await point(1, 1), peer = await point(6, 6), inside = await point(2, 2)
  await page.mouse.click(owner.x, owner.y)
  await page.keyboard.down('Control'); await page.mouse.click(peer.x, peer.y); await page.keyboard.up('Control')
  assert.deepEqual(rangeCoordinates(await selection()), [[1, 2, 1, 3], [6, 6, 6, 6]])
  await page.keyboard.down('Control'); await page.mouse.move(inside.x, inside.y); await page.mouse.down()
  await page.mouse.move(inside.x + 1, inside.y + 1); await page.mouse.up(); await page.keyboard.up('Control')
  assert.deepEqual(rangeCoordinates(await selection()), [[6, 6, 6, 6]])
  assert.deepEqual((await selection()).primary, { row: 6, column: 6 })
  await page.keyboard.down('Control'); await page.mouse.click(owner.x, owner.y); await page.keyboard.up('Control')
  assert.deepEqual(rangeCoordinates(await selection()), [[6, 6, 6, 6], [1, 2, 1, 3]])
  // An API/imported primary can still be a partial constituent; the painted merge remains one toggle target.
  await page.evaluate(() => window.selectionInputFixture.select(['C3', 'G7'], { activeRangeIndex: 1, primary: { row: 6, column: 6 } }))
  await page.keyboard.down('Control'); await page.mouse.click(owner.x, owner.y); await page.keyboard.up('Control')
  assert.deepEqual(rangeCoordinates(await selection()), [[6, 6, 6, 6]])
  assert.deepEqual(await history(), depth); assert.deepEqual(await snapshot(), before)
})

test('a hidden merge owner keeps a visible primary while selecting and editing the complete merged range', async () => {
  await page.evaluate(() => window.selectionInputFixture.seed({ entries: [{ value: 'hidden owner' }],
    merges: [{ startRow: 0, endRow: 2, startCol: 0, endCol: 2 }],
    rowHiddenSpans: [{ start: 0, end: 0, value: true }], columnHiddenSpans: [{ start: 0, end: 0, value: true }],
  }))
  const before = await snapshot(), depth = await history(), target = await point(1, 1)
  await page.mouse.click(target.x, target.y)
  assert.deepEqual(rangeCoordinates(await selection()), [[0, 2, 0, 2]])
  assert.deepEqual((await selection()).primary, { row: 1, column: 1 })
  await expect(formula()).toHaveValue('hidden owner')
  await grid().press('F2'); await expect(editor()).toHaveValue('hidden owner'); await editor().press('Escape')
  assert.deepEqual(await history(), depth); assert.deepEqual(await snapshot(), before)
})

test('header Ctrl/Shift selection and frozen-pane pointer hits preserve the full API state without content edits', async () => {
  await page.evaluate(() => window.selectionInputFixture.seed({ freeze: { rows: 2, columns: 2 } }))
  const before = await history()
  let target = await point(3, 0, 'row'); await page.mouse.click(target.x, target.y)
  await page.keyboard.down('Control'); target = await point(5, 0, 'row'); await page.mouse.click(target.x, target.y); await page.keyboard.up('Control')
  await page.keyboard.down('Control'); await page.keyboard.down('Shift'); target = await point(7, 0, 'row'); await page.mouse.click(target.x, target.y); await page.keyboard.up('Shift'); await page.keyboard.up('Control')
  assert.deepEqual(rangeCoordinates(await selection()), [[3, 3, 0, 25], [5, 5, 0, 25], [6, 7, 0, 25]])
  assert.ok((await selection()).ranges.every(range => range.rangeType === 1))
  const frozen = await page.evaluate(() => window.selectionInputFixture.rect(0, 0))
  await page.locator('.canvas-scroll').evaluate(element => { element.scrollTop = 260; element.scrollLeft = 180; element.dispatchEvent(new Event('scroll')) })
  assert.deepEqual(await page.evaluate(() => window.selectionInputFixture.rect(0, 0)), frozen)
  await page.mouse.click(frozen.x + frozen.width / 2, frozen.y + frozen.height / 2)
  assert.deepEqual((await selection()).primary, { row: 0, column: 0 })
  assert.deepEqual(await history(), before)
})

test('a same-sheet observer selection survives input confirmation and a workbook switch keeps the committed edit in its own history', async () => {
  let input = await edit('A1')
  await input.fill('changed'); await page.evaluate(() => window.selectionInputFixture.observer('reselect'))
  await input.press('Enter'); await expect(editor()).toHaveCount(0); await expect(grid()).toBeFocused()
  assert.equal((await snapshot()).sheets[0].cells['0:0'].value, 'changed')
  assert.deepEqual((await selection()).primary, { row: 4, column: 4 }); assert.equal((await history()).undo, 1)
  input = await edit('A1'); await input.fill('second edit')
  await page.evaluate(() => window.selectionInputFixture.observer('switch')); await input.press('Tab')
  await expect(editor()).toHaveCount(0)
  assert.equal((await snapshot()).id, 'selection-input-neighbor')
  assert.deepEqual((await selection()).primary, { row: 3, column: 3 })
  assert.equal((await snapshot('selection-input-fixture')).sheets[0].cells['0:0'].value, 'second edit')
  assert.equal((await history('selection-input-fixture')).undo, 2)
  assert.equal((await history('selection-input-neighbor')).undo, 0)
})

test('rich-text edits retain source entities through undo/reopen and direct typing replaces those runs', async () => {
  const before = await snapshot(), input = await edit('A1')
  await input.evaluate(element => element.setSelectionRange(1, 2)); await input.pressSequentially('X'); await input.press('Enter')
  const saved = await snapshot(), runs = saved.sheets[0].cells['0:0'].richText
  assert.deepEqual(runs.map(run => [run.id, run.text]), [['first-run', 'aX'], ['empty-marker', ''], ['second-run', 'cd'], ['last-run', 'ef']])
  await grid().press('Control+z')
  assert.deepEqual((await snapshot()).sheets[0].cells['0:0'].richText, before.sheets[0].cells['0:0'].richText)
  await page.evaluate(value => window.selectionInputFixture.reopen(value), saved)
  assert.deepEqual((await snapshot()).sheets[0].cells['0:0'].richText, runs)
  await select('A1'); await grid().press('z'); await expect(editor()).toHaveValue('z'); await editor().press('Enter')
  assert.equal((await snapshot()).sheets[0].cells['0:0'].richText, undefined)
})

test('dark/light and classic/grid transitions preserve Ant editor focus, draft, model and content history', async () => {
  const input = await edit('A1'); await input.fill('待提交')
  const model = await snapshot(), depth = await history()
  for (const [dark, variant] of [[true, 'grid'], [false, 'classic']]) {
    await page.evaluate(([dark, variant]) => window.selectionInputFixture.appearance(dark, variant), [dark, variant])
    await expect(input).toBeFocused(); await expect(input).toHaveValue('待提交')
    await expect(page.locator('.canvas-cell-input .ant-input')).toHaveCount(1)
    assert.deepEqual(await snapshot(), model); assert.deepEqual(await history(), depth)
  }
  await input.press('Escape'); await expect(grid()).toBeFocused()
})

test('formula and name inputs share one theme focus frame without nested Ant borders in light, dark and custom accents', async () => {
  const before = await snapshot(), depth = await history()
  const frame = page.locator('.formula-editor-frame')
  const nameFrame = page.locator('.name-box-frame')
  const readInput = target => target.evaluate(element => {
    const style = getComputedStyle(element)
    return { borders: [style.borderTopWidth, style.borderRightWidth, style.borderBottomWidth, style.borderLeftWidth],
      shadow: style.boxShadow, outline: style.outlineStyle, height: element.getBoundingClientRect().height }
  })
  let previousFocus
  for (const [dark, accent] of [[false, '#3064c7'], [true, '#3064c7'], [true, '#b33882']]) {
    await page.evaluate(({ dark, accent }) => {
      window.selectionInputFixture.appearance(dark)
      window.selectionInputFixture.accent(accent)
    }, { dark, accent })
    const appliedTheme = await page.evaluate(() => window.selectionInputFixture.themeState())
    assert.equal(appliedTheme.dark, dark); assert.equal(appliedTheme.primary, accent)
    await expect.poll(() => frame.evaluate(element => getComputedStyle(element).getPropertyValue('--formula-focus-shadow').trim()))
      .toBe(appliedTheme.focusShadow)
    await nameBox().focus()
    const nameStyle = await readInput(nameBox())
    assert.deepEqual(nameStyle.borders, ['0px', '0px', '0px', '0px'])
    assert.equal(nameStyle.shadow, 'none'); assert.equal(nameStyle.outline, 'none')
    assert.notEqual(await nameFrame.evaluate(element => getComputedStyle(element).boxShadow), 'none')
    await formula().focus()
    const inputStyle = await readInput(formula())
    assert.deepEqual(inputStyle.borders, ['0px', '0px', '0px', '0px'])
    assert.equal(inputStyle.shadow, 'none'); assert.equal(inputStyle.outline, 'none')
    assert.ok(inputStyle.height <= 28, 'collapsed formula TextArea must fit the source 28px bar')
    const focus = await frame.evaluate(element => getComputedStyle(element).boxShadow)
    assert.notEqual(focus, 'none')
    if (previousFocus) assert.notEqual(focus, previousFocus, 'dark or custom accent changes the actual focus token')
    previousFocus = focus
    await expect(formula()).toBeFocused(); await expect(formula()).toHaveValue('abcdef')
    assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), depth)
  }
  await page.getByRole('button', { name: '展开公式栏', exact: true }).click()
  assert.equal(await page.locator('[data-testid="sheet-formula-bar"]').evaluate(element => element.getBoundingClientRect().height), 80)
  await expect(formula()).toBeFocused()
  await formula().press('Escape'); await expect(grid()).toBeFocused()
})

test('standalone input uses the same typed mapping and emits one authoritative workbook update', async () => {
  await page.goto(baseURL + '?standalone'); await expect(grid()).toBeVisible()
  const input = await edit('B1'); await input.fill('12.5%'); await input.press('Enter')
  assert.equal((await snapshot()).sheets[0].cells['0:1'].value, .125)
  assert.match((await snapshot()).sheets[0].cells['0:1'].style.numberFormat, /%/)
  assert.equal((await history()).emits, 1); assert.equal((await history()).undo, 0)
})

async function pressEditingFillHandle() {
  const handle = await page.locator('.canvas-cell-fill-handle').boundingBox()
  assert.ok(handle && handle.width > 0 && handle.height > 0)
  // The inner half overlays the Ant Input and was previously ignored by the canvas.
  await page.mouse.move(handle.x + 1, handle.y + 1)
  await page.mouse.down()
}
async function moveFillTo(row, column) {
  const rect = await page.evaluate(({ row, column }) => window.selectionInputFixture.rect(row, column, false), { row, column })
  await page.mouse.move(rect.x + rect.width / 2, rect.y + rect.height / 2, { steps: 4 })
}

for (const kind of ['plain', 'multiline', 'rich']) {
  test('the actual input-corner handle owns mouse hit testing and continues the same pointer after committing: ' + kind, async () => {
    await page.evaluate(kind => window.selectionInputFixture.seed({ entries: [
      { value: kind === 'multiline' ? 'first\nline' : 'old',
        ...(kind === 'rich' ? { richText: [{ text: 'old', font: { bold: true } }] } : {}) },
      { row: 5, column: 7, value: 'retained outside fill' },
    ] }), kind)
    const input = await edit('A1'), draft = kind === 'multiline' ? 'next\nline' : 'next'
    await input.fill(draft); await input.hover()
    const handle = page.locator('.canvas-cell-fill-handle')
    await expect(handle).toBeVisible(); await expect(handle).toHaveCSS('pointer-events', 'auto'); await expect(handle).toHaveCSS('cursor', 'crosshair')
    const bounds = await handle.boundingBox(); assert.ok(bounds)
    const start = { x: bounds.x + 1, y: bounds.y + 1 }
    assert.equal(await page.evaluate(point => Boolean(document.elementFromPoint(point.x, point.y)?.closest('.canvas-cell-fill-handle')), start), true)
    await grid().evaluate(element => element.addEventListener('pointerdown', event => {
      element.dataset.testFillPointerId = String(event.pointerId)
    }, { capture: true, once: true }))
    await page.mouse.move(start.x, start.y); await page.mouse.down()
    await expect(editor()).toHaveCount(0); await expect(grid()).toBeFocused()
    assert.equal(await grid().evaluate(element => element.hasPointerCapture(Number(element.dataset.testFillPointerId))), true)
    await grid().evaluate(element => {
      const child = element.querySelector('.canvas-scroll')
      child.dispatchEvent(new PointerEvent('lostpointercapture', { bubbles: true, pointerId: Number(element.dataset.testFillPointerId) }))
    })
    await moveFillTo(3, 0); await page.mouse.up()
    await expect.poll(async () => (await snapshot()).sheets[0].cells['3:0']?.value).toBe(draft)
    assert.equal((await snapshot()).sheets[0].cells['5:7'].value, 'retained outside fill')
    assert.equal((await history()).undo, 2)
  })
}

test('editing handle commits the draft and fills on the same pointer, with separate undo entries and snapshot reopen', async () => {
  await page.evaluate(() => window.selectionInputFixture.seed({ entries: [{ value: 5 }] }))
  const original = await snapshot(), input = await edit('A1')
  await input.fill('10'); await pressEditingFillHandle()
  await expect(editor()).toHaveCount(0); await expect(grid()).toBeFocused()
  await moveFillTo(3, 0); await page.mouse.up()
  await expect.poll(async () => (await snapshot()).sheets[0].cells['3:0']?.value).toBe(10)
  const saved = await snapshot()
  assert.deepEqual([0, 1, 2, 3].map(row => saved.sheets[0].cells[row + ':0'].value), [10, 10, 10, 10])
  assert.equal((await history()).undo, 2)
  await grid().press('Control+z')
  let restored = await snapshot()
  assert.equal(restored.sheets[0].cells['0:0'].value, 10)
  assert.equal(restored.sheets[0].cells['1:0']?.value, undefined)
  await grid().press('Control+z')
  restored = await snapshot()
  assert.deepEqual(restored.sheets[0].cells['0:0'], original.sheets[0].cells['0:0'])
  await grid().press('Control+y'); await grid().press('Control+y')
  assert.equal((await snapshot()).sheets[0].cells['3:0'].value, 10)
  await page.evaluate(value => window.selectionInputFixture.reopen(value), saved)
  const reopened = await snapshot()
  assert.deepEqual([0, 1, 2, 3].map(row => saved.sheets[0].cells[row + ':0'].value),
    [0, 1, 2, 3].map(row => reopened.sheets[0].cells[row + ':0'].value))
})

test('editing fill to C17 keeps omitted sheet dimensions, the full canvas and empty cells to the right and below', async () => {
  await page.evaluate(() => window.selectionInputFixture.seed({ omitDimensions: true, entries: [
    { value: 'left sentinel' }, { row: 4, column: 2, value: 5 },
  ] }))
  await expect(grid()).toHaveAttribute('aria-rowcount', '1000'); await expect(grid()).toHaveAttribute('aria-colcount', '20')
  const size = () => page.evaluate(() => {
    const canvas = document.querySelector('.spreadsheet-canvas canvas[data-render-surface]'), scroll = document.querySelector('.canvas-scroll')
    const rect = canvas?.getBoundingClientRect()
    return { width: rect?.width, height: rect?.height, backingWidth: canvas?.width, backingHeight: canvas?.height,
      viewportWidth: scroll?.clientWidth, viewportHeight: scroll?.clientHeight }
  })
  await expect.poll(async () => { const current = await size(); return current.width === current.viewportWidth
    && current.height === current.viewportHeight && current.backingWidth > 100 && current.backingHeight > 100 }).toBe(true)
  const before = await size(), input = await edit('C5'); await input.fill('10'); await pressEditingFillHandle()
  await expect(editor()).toHaveCount(0); await moveFillTo(16, 2); await page.mouse.up()
  await expect.poll(async () => (await snapshot()).sheets[0].cells['16:2']?.value).toBe(10)
  const filled = await snapshot(), after = await size()
  assert.equal(filled.sheets[0].rowCount, 1000); assert.equal(filled.sheets[0].columnCount, 20)
  assert.equal(filled.sheets[0].cells['0:0'].value, 'left sentinel')
  await expect(grid()).toHaveAttribute('aria-rowcount', '1000'); await expect(grid()).toHaveAttribute('aria-colcount', '20')
  assert.deepEqual(after, before); assert.equal(after.width, after.viewportWidth); assert.equal(after.height, after.viewportHeight)
  assert.equal((await history()).undo, 2)
  await grid().press('Control+z'); assert.equal((await snapshot()).sheets[0].cells['16:2']?.value, undefined)
  assert.equal((await snapshot()).sheets[0].cells['4:2'].value, 10)
  await expect(grid()).toHaveAttribute('aria-rowcount', '1000'); await expect(grid()).toHaveAttribute('aria-colcount', '20')
  await grid().press('Control+z'); assert.equal((await snapshot()).sheets[0].cells['4:2'].value, 5)
  await grid().press('Control+y'); await grid().press('Control+y')
  await expect.poll(async () => (await snapshot()).sheets[0].cells['16:2']?.value).toBe(10)
  await select('F21'); await expect(nameBox()).toHaveValue('F21')
  await page.evaluate(value => window.selectionInputFixture.reopen(value), filled)
  await expect(grid()).toHaveAttribute('aria-rowcount', '1000'); await expect(grid()).toHaveAttribute('aria-colcount', '20')
  await select('F21'); await expect(nameBox()).toHaveValue('F21')
})

test('clicking either half of the editing handle confirms input without filling adjacent cells', async () => {
  for (const offset of [1, 4]) {
    await page.evaluate(() => window.selectionInputFixture.seed({ entries: [{ value: 5 }] }))
    const input = await edit('A1'); await input.fill('9')
    const handle = await page.locator('.canvas-cell-fill-handle').boundingBox()
    assert.ok(handle)
    await page.mouse.click(handle.x + offset, handle.y + offset)
    await expect(editor()).toHaveCount(0)
    const model = await snapshot()
    assert.equal(model.sheets[0].cells['0:0'].value, 9)
    assert.equal(model.sheets[0].cells['1:0']?.value, undefined)
    assert.equal(model.sheets[0].cells['0:1']?.value, undefined)
    assert.equal(model.sheets[0].cells['1:1']?.value, undefined)
    assert.equal((await history()).undo, 1)
  }
})

test('editing fill reads the committed formula and translates its relative references at the destination', async () => {
  await page.evaluate(() => window.selectionInputFixture.seed({ entries: [
    { value: 1 }, { column: 1, value: 2 }, { row: 1, column: 1, value: 3 }, { row: 2, column: 1, value: 4 },
  ] }))
  const input = await edit('A1'); await input.fill('=B1*2'); await pressEditingFillHandle()
  await expect(editor()).toHaveCount(0); await moveFillTo(2, 0); await page.mouse.up()
  const model = await snapshot()
  assert.deepEqual([0, 1, 2].map(row => model.sheets[0].cells[row + ':0'].formula), ['=B1*2', '=B2*2', '=B3*2'])
  assert.equal((await history()).undo, 2)
})

for (const rejection of ['validation', 'command-cancel', 'composition']) {
  test('editing fill preserves draft and model when blocked by ' + rejection, async () => {
    await page.evaluate(() => window.selectionInputFixture.seed({ entries: [{ value: 5 }] }))
    if (rejection === 'validation') await page.evaluate(() => window.selectionInputFixture.validation('stop'))
    const input = await edit('A1'), before = await selection()
    if (rejection === 'composition') await input.dispatchEvent('compositionstart', { data: '三' })
    await input.fill('30')
    if (rejection === 'command-cancel') await page.evaluate(() => window.selectionInputFixture.cancel(true))
    await pressEditingFillHandle(); await moveFillTo(3, 0); await page.mouse.up()
    await expect(input).toHaveValue('30'); await expect(input).toBeFocused()
    const model = await snapshot()
    assert.equal(model.sheets[0].cells['0:0'].value, 5)
    assert.equal(model.sheets[0].cells['3:0']?.value, undefined)
    assert.deepEqual(await selection(), before); assert.equal((await history()).undo, 0)
  })
}

test('observer reselection during edit confirmation cancels the fill and preserves the observer selection', async () => {
  await page.evaluate(() => window.selectionInputFixture.seed({ entries: [{ value: 5 }] }))
  const input = await edit('A1'); await input.fill('7')
  await page.evaluate(() => window.selectionInputFixture.observer('reselect'))
  await pressEditingFillHandle(); await moveFillTo(3, 0); await page.mouse.up()
  await expect(editor()).toHaveCount(0)
  assert.equal((await snapshot()).sheets[0].cells['0:0'].value, 7)
  assert.equal((await snapshot()).sheets[0].cells['3:0']?.value, undefined)
  assert.deepEqual((await selection()).primary, { row: 4, column: 4 })
  assert.equal((await history()).undo, 1)
})

test('Escape cancels an active fill while preserving its already confirmed source edit', async () => {
  await page.evaluate(() => window.selectionInputFixture.seed({ entries: [{ value: 5 }] }))
  const input = await edit('A1'); await input.fill('9'); await pressEditingFillHandle()
  await expect(editor()).toHaveCount(0); await moveFillTo(3, 0)
  await grid().press('Escape'); await page.mouse.up()
  assert.equal((await snapshot()).sheets[0].cells['0:0'].value, 9)
  assert.equal((await snapshot()).sheets[0].cells['3:0']?.value, undefined)
  assert.equal((await history()).undo, 1)
})

test('selection changes after a fill begins invalidate its pointer before destination writes', async () => {
  await page.evaluate(() => window.selectionInputFixture.seed({ entries: [{ value: 5 }] }))
  const input = await edit('A1'); await input.fill('11'); await pressEditingFillHandle()
  await expect(editor()).toHaveCount(0)
  await page.evaluate(() => window.selectionInputFixture.select(['C7']))
  await moveFillTo(3, 0); await page.mouse.up()
  assert.equal((await snapshot()).sheets[0].cells['0:0'].value, 11)
  assert.equal((await snapshot()).sheets[0].cells['3:0']?.value, undefined)
  assert.deepEqual((await selection()).primary, { row: 6, column: 2 })
  assert.equal((await history()).undo, 1)
})


test('the accessible active descendant follows keyboard navigation and stays at the drag origin', async () => {
  await select('C3')
  const active = () => grid().evaluate(element => {
    const id = element.getAttribute('aria-activedescendant'), cell = id && document.getElementById(id)
    return { id, inside: !!cell && element.contains(cell), text: cell?.textContent?.trim(),
      row: cell?.parentElement?.getAttribute('aria-rowindex'), column: cell?.getAttribute('aria-colindex'),
      description: document.getElementById(element.getAttribute('aria-describedby'))?.textContent?.trim() }
  })
  const before = await active()
  assert.equal(before.inside, true); assert.equal(before.row, '3'); assert.equal(before.column, '3')
  await grid().press('ArrowRight')
  const next = await active()
  assert.notEqual(next.id, before.id); assert.equal(next.column, '4')
  await select('C3')
  const start = await point(2, 2), end = await point(5, 5)
  await page.mouse.move(start.x, start.y); await page.mouse.down(); await page.mouse.move(end.x, end.y); await page.mouse.up()
  const dragged = await active()
  assert.equal(dragged.id, before.id); assert.match(dragged.description, /C3:F6/)
  await grid().press('F2'); await expect(editor()).toBeFocused()
  assert.equal(await grid().getAttribute('aria-activedescendant'), null)
  await editor().press('Escape'); await expect(grid()).toBeFocused()
  assert.equal((await active()).inside, true)
})
