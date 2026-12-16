import assert from 'node:assert/strict'
import { fileURLToPath } from 'node:url'
import { expect, test } from '@playwright/test'
import { drawingAffineFrame, drawingAffinePoint } from '../../packages/office-studio/src/domain/drawing-affine.ts'

// Shared source workbench; native IME and WebGPU need separate acceptance.
let page
const errors = []
const url = '/@fs/' + fileURLToPath(new URL('../../packages/office-studio/tests/fixtures/sheet-drawing-workbench.html', import.meta.url)).replaceAll('\\', '/')
test.use({ viewport: { width: 1440, height: 1000 } })
test.beforeEach(async ({ page: testPage }) => {
  page = testPage
  errors.length = 0
  page.setDefaultTimeout(8_000); page.setDefaultNavigationTimeout(30_000)
  page.on('pageerror', error => errors.push(error.message))
  await page.addInitScript(() => Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined }))
  await page.goto(url); await page.waitForFunction(() => window.sheetDrawingFixture?.state().scene.objects.length === 3)
  await page.waitForFunction(() => document.querySelector('.chart-hitbox[data-chart-id="c"]')?.dataset.rendered === 'true')
})
test.afterEach(async () => {
  await page.evaluate(() => window.sheetDrawingFixture?.dispose())
  assert.deepEqual(errors, [])
})
const state = () => page.evaluate(() => window.sheetDrawingFixture.state())
const grid = () => page.getByRole('grid', { name: '工作表画布', exact: true })
const toolbar = () => page.getByRole('toolbar', { name: '绘图组合工具', exact: true })
const key = (kind, id) => ({ kind, id })
const mixed = [key('image', 'a'), key('chart', 'c')]
const keys = selection => selection.map(ref => `${ref.kind}:${ref.id}`).sort()
const object = (value, kind, id) => value.scene.objects.find(object => object.ref.kind === kind && object.ref.id === id)
const near = (actual, expected) => assert.ok(Math.abs(actual - expected) < 0.02, `${actual} !== ${expected}`)
async function clickRef(kind, id, modifier, ratios) {
  const point = await page.evaluate(({ kind, id, ratios }) => window.sheetDrawingFixture.point(kind, id, ratios), { kind, id, ratios: ratios ?? { x: 0.03, y: 0.03 } })
  if (modifier) await page.keyboard.down(modifier)
  try { await page.mouse.click(point.x, point.y) } finally { if (modifier) await page.keyboard.up(modifier) }
}
async function menuAction(button, label) {
  await toolbar().getByRole('button', { name: button, exact: true }).click()
  await page.getByRole('menuitem', { name: label, exact: true }).last().click()
}
async function waitSelection(expected) {
  await page.waitForFunction(expected => JSON.stringify(window.sheetDrawingFixture.state().selection.map(ref => `${ref.kind}:${ref.id}`).sort()) === JSON.stringify(expected), keys(expected))
}
async function waitHistory(expected) { await page.waitForFunction(expected => window.sheetDrawingFixture.state().history.undo === expected, expected) }
async function expectHitCursor(point, cursor) {
  await page.mouse.move(point.x, point.y)
  await expect.poll(() => page.evaluate(({ x, y }) => getComputedStyle(document.elementFromPoint(x, y)).cursor, point)).toBe(cursor)
}
async function drag(start, dx, dy, cancel = false) {
  await page.mouse.move(start.x, start.y); await page.mouse.down(); await page.mouse.move(start.x + dx, start.y + dy, { steps: 8 })
  if (cancel) await page.keyboard.press('Escape')
  await page.mouse.up()
}

test('single chart movement paints in the preview frame without rebuilding ECharts, then commits once', async () => {
  await page.evaluate(() => window.sheetDrawingFixture.select([{ kind: 'chart', id: 'c' }]))
  const before = await state(), start = await page.evaluate(() => window.sheetDrawingFixture.point('chart', 'c', { x: 0.03, y: 0.03 }))
  await page.evaluate(() => document.addEventListener('pointerdown', event => { window.dragPointerId = event.pointerId }, { once: true, capture: true }))
  await page.mouse.move(start.x, start.y); await page.mouse.down()
  // Let selection and pointer clearing settle before measuring placement-only work.
  await page.evaluate(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))))
  const pressed = await state()
  const preview = await page.evaluate(start => window.sheetDrawingFixture.previewChartMove({ x: start.x + 75, y: start.y + 35 }, window.dragPointerId), start)
  assert.equal(preview.paint.charts.c.renders, pressed.paint.charts.c.renders)
  assert.equal(preview.paint.charts.c.version, pressed.paint.charts.c.version)
  assert.equal(preview.paint.canvas, pressed.paint.canvas + 1, 'chart preview must reach the main canvas in the same animation frame')
  assert.deepEqual(preview.model, before.model); assert.equal(preview.history.undo, before.history.undo)
  await page.mouse.move(start.x + 75, start.y + 35); await page.mouse.up()
  await waitHistory(before.history.undo + 1)
  const committed = await state()
  near(object(committed, 'chart', 'c').geometry.matrix.e - object(before, 'chart', 'c').geometry.matrix.e, 75)
  near(object(committed, 'chart', 'c').geometry.matrix.f - object(before, 'chart', 'c').geometry.matrix.f, 35)
  await page.evaluate(() => window.sheetDrawingFixture.undo()); assert.deepEqual((await state()).model, before.model)
  await page.evaluate(() => window.sheetDrawingFixture.redo()); assert.deepEqual((await state()).model, committed.model)
  const cancelStart = await page.evaluate(() => window.sheetDrawingFixture.point('chart', 'c', { x: 0.03, y: 0.03 }))
  await drag(cancelStart, 40, 20, true)
  assert.deepEqual((await state()).model, committed.model); assert.equal((await state()).history.undo, committed.history.undo)
})

for (const variant of ['classic', 'grid']) test(variant + ' native drawing focus hides cell layout menus and clearing it restores them without content history', async () => {
  await page.evaluate(() => window.sheetDrawingFixture.mount({ withShape: true }))
  await page.setViewportSize({ width: 1800, height: 1000 })
  await page.evaluate(variant => window.sheetDrawingFixture.appearance(false, variant), variant)
  const roots = ['sheet.menu.horizontal-align', 'sheet.menu.vertical-align', 'sheet.menu.text-wrap', 'sheet.menu.text-rotation', 'sheet.menu.merge']
  const item = id => page.locator('.ribbon-visible-groups [data-ribbon-item="' + id + '"], .ribbon-grid-group:not(.is-hidden) [data-ribbon-item="' + id + '"]')
  const before = await state()
  for (const id of roots) await expect(item(id)).toBeVisible()
  await clickRef('image', 'a')
  await waitSelection([key('image', 'a')])
  for (const id of roots) await expect(item(id)).toHaveCount(0)
  await expect(item('sheet.command.set-shrink-to-fit')).toBeVisible()
  await page.evaluate(() => window.sheetDrawingFixture.select([{ kind: 'shape', id: 'shape' }]))
  await waitSelection([key('shape', 'shape')])
  await expect(item('sheet.operation.format-painter').getByRole('button')).toBeDisabled()
  await expect(item('sheet.command.clear-format').getByRole('button')).toBeDisabled()
  await page.evaluate(variant => window.sheetDrawingFixture.appearance(true, variant), variant)
  for (const id of roots) await expect(item(id)).toHaveCount(0)
  await page.evaluate(() => window.sheetDrawingFixture.select([]))
  for (const id of roots) await expect(item(id)).toBeVisible()
  await expect(item('sheet.operation.format-painter').getByRole('button')).toBeEnabled()
  await expect(item('sheet.command.clear-format').getByRole('button')).toBeEnabled()
  assert.deepEqual((await state()).model, before.model)
  assert.deepEqual((await state()).history, before.history)
})

test('Ctrl-click shares native image/chart selection and Ant alignment commits one history entry with undo/redo/reopen', async () => {
  await clickRef('image', 'a'); await clickRef('chart', 'c', 'Control'); await waitSelection(mixed)
  await expect(toolbar()).toBeVisible(); const before = await state()
  await menuAction('对齐绘图对象', '左对齐'); await waitHistory(before.history.undo + 1)
  const aligned = await state()
  near(drawingAffineFrame(object(aligned, 'image', 'a').geometry).left, drawingAffineFrame(object(aligned, 'chart', 'c').geometry).left)
  assert.equal(aligned.commands.filter(command => command.id === 'sheet.command.align-sheet-drawings').length, 1)
  await page.evaluate(() => window.sheetDrawingFixture.undo()); await waitSelection(mixed); assert.deepEqual((await state()).model, before.model)
  await page.evaluate(() => window.sheetDrawingFixture.redo()); assert.deepEqual((await state()).model, aligned.model)
  await page.evaluate(() => window.sheetDrawingFixture.reopen()); assert.deepEqual((await state()).model, { ...aligned.model, modified: false })
})

test('a grouped chart input bridge moves every native owner once and Escape cancels the next preview', async () => {
  await clickRef('image', 'a'); await clickRef('chart', 'c', 'Control'); await menuAction('组合或取消组合', '组合')
  await page.waitForFunction(() => window.sheetDrawingFixture.state().selection[0]?.kind === 'group')
  const grouped = await state(), start = await page.evaluate(() => window.sheetDrawingFixture.point('chart', 'c', { x: 0.03, y: 0.03 }))
  await drag(start, 70, 35); await waitHistory(grouped.history.undo + 1)
  const moved = await state()
  for (const ref of mixed) {
    const old = object(grouped, ref.kind, ref.id).geometry.matrix, next = object(moved, ref.kind, ref.id).geometry.matrix
    near(next.e - old.e, 70); near(next.f - old.f, 35)
    for (const component of ['a', 'b', 'c', 'd']) near(next[component], old[component])
  }
  const nextStart = await page.evaluate(() => window.sheetDrawingFixture.point('chart', 'c', { x: 0.03, y: 0.03 }))
  await drag(nextStart, 50, 20, true)
  assert.deepEqual((await state()).model, moved.model); assert.equal((await state()).history.undo, moved.history.undo)
})

test('shared Canvas resize and rotation handles retain native author size/source and ungroup without applying another transform', async () => {
  await page.evaluate(selection => window.sheetDrawingFixture.select(selection), mixed); await menuAction('组合或取消组合', '组合')
  await page.waitForFunction(() => window.sheetDrawingFixture.state().selection[0]?.kind === 'group')
  const before = await state(), resize = await page.evaluate(() => window.sheetDrawingFixture.control('se'))
  await expectHitCursor(resize, 'se-resize')
  await drag(resize, 50, 30); await waitHistory(before.history.undo + 1)
  const resized = await state(), rotate = await page.evaluate(() => window.sheetDrawingFixture.control('rotate'))
  await expectHitCursor(rotate, 'move')
  await drag(rotate, 35, 10); await waitHistory(resized.history.undo + 1)
  const transformed = await state()
  assert.deepEqual(transformed.model.charts[0].size, before.model.charts[0].size); assert.deepEqual(transformed.model.charts[0].source, before.model.charts[0].source)
  assert.ok(Math.abs(object(transformed, 'chart', 'c').geometry.matrix.b) > 0.001)
  await menuAction('组合或取消组合', '取消组合'); await waitHistory(transformed.history.undo + 1)
  const expanded = await state(); assert.equal(expanded.scene.state.groups.length, 0)
  assert.deepEqual(expanded.scene.objects.map(object => object.geometry), transformed.scene.objects.map(object => object.geometry)); await waitSelection(mixed)
})

test('Canvas mixed paint order controls input even when an overlapping image sits behind the native chart DOM bridge', async () => {
  await page.evaluate(() => window.sheetDrawingFixture.overlapImage())
  const before = await state(), imagePoint = await page.evaluate(() => window.sheetDrawingFixture.point('image', 'a', { x: 0.5, y: 0.5 }))
  await page.mouse.click(imagePoint.x, imagePoint.y); await waitSelection([key('image', 'a')])
  assert.equal((await state()).history.undo, before.history.undo)
  await page.evaluate(() => window.sheetDrawingFixture.arrange([{ kind: 'image', id: 'a' }], 'back'))
  await page.mouse.click(imagePoint.x, imagePoint.y); await waitSelection([key('chart', 'c')])
})

test('a single affine chart focused through Canvas nudges in worksheet pixels while IME and text inputs retain their keys', async () => {
  await page.evaluate(() => window.sheetDrawingFixture.transform([{ kind: 'chart', id: 'c' }], { a: 1, b: 0.15, c: 0.2, d: 1, e: 40, f: 20 }))
  await grid().focus(); const before = await state(); await grid().press('ArrowRight'); await waitHistory(before.history.undo + 1)
  const after = await state(), old = object(before, 'chart', 'c').geometry, next = object(after, 'chart', 'c').geometry
  near(next.matrix.e, old.matrix.e + 1); near(next.matrix.f, old.matrix.f)
  for (const component of ['a', 'b', 'c', 'd']) near(next.matrix[component], old.matrix[component])
  assert.deepEqual(after.model.charts[0].size, before.model.charts[0].size)
  await grid().evaluate(node => node.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowLeft', keyCode: 229, isComposing: true, bubbles: true, cancelable: true })))
  assert.deepEqual((await state()).model, after.model)
  const name = page.getByRole('textbox', { name: '名称框', exact: true }); await name.focus(); await name.press('ArrowRight')
  assert.deepEqual((await state()).model, after.model)
  const resize = page.getByRole('button', { name: '右边调整图表大小', exact: true }); await resize.focus()
  await resize.evaluate(node => node.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowRight', keyCode: 229, isComposing: true, bubbles: true, cancelable: true })))
  await resize.press('Control+ArrowRight'); assert.deepEqual((await state()).model, after.model)
  await resize.press('ArrowRight'); await waitHistory(after.history.undo + 1)
  // The resize command projects the worksheet step through the inverse linear transform.
  const resized = await state(), { a, b, c, d } = next.matrix
  near(resized.model.charts[0].size.width, after.model.charts[0].size.width + d / (a * d - b * c))
  assert.deepEqual(resized.model.charts[0].source, after.model.charts[0].source)
})

test('frozen chart title and plot resize input use the same author controller at zoom and scroll', async () => {
  await page.evaluate(() => window.sheetDrawingFixture.freeze(16, 6)); await page.evaluate(() => window.sheetDrawingFixture.zoom(125))
  await page.evaluate(() => window.sheetDrawingFixture.scroll(120, 80))
  const titlePoint = await page.evaluate(() => window.sheetDrawingFixture.authorPoint('title', undefined, { frozenX: true, frozenY: true })), before = await state()
  await expectHitCursor(titlePoint, 'text')
  await drag(titlePoint, 12.5, 6.25); await waitHistory(before.history.undo + 1)
  const titled = await state(); assert.deepEqual(titled.model.charts[0].position, before.model.charts[0].position)
  assert.notDeepEqual(titled.model.charts[0].options.titleStyle.manualLayout, before.model.charts[0].options.titleStyle.manualLayout)
  await grid().press('Escape'); await page.evaluate(() => window.sheetDrawingFixture.select([{ kind: 'chart', id: 'c' }]))
  await page.getByRole('button', { name: '编辑图表绘图区', exact: true }).click()
  const nativeHandle = page.getByRole('button', { name: '调整绘图区左上角', exact: true })
  await nativeHandle.evaluate(node => node.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowDown', keyCode: 229, isComposing: true, bubbles: true, cancelable: true })))
  await nativeHandle.press('Control+ArrowDown'); assert.deepEqual((await state()).model, titled.model)
  const handle = await page.evaluate(() => window.sheetDrawingFixture.authorPoint('plot', 'nw', { frozenX: true, frozenY: true }))
  await drag(handle, 12.5, 6.25); await waitHistory(titled.history.undo + 1)
  const plotted = await state(); assert.notDeepEqual(plotted.model.charts[0].options.plotArea, titled.model.charts[0].options.plotArea)
  assert.deepEqual(plotted.model.charts[0].position, titled.model.charts[0].position); assert.deepEqual(plotted.model.charts[0].size, titled.model.charts[0].size)
})

test('worksheet switching restores shared selection and an empty inactive publication stays empty', async () => {
  await page.evaluate(selection => window.sheetDrawingFixture.select(selection), mixed); await waitSelection(mixed)
  const before = await state(); await page.evaluate(() => window.sheetDrawingFixture.switchSheet('other')); await waitSelection([])
  await page.evaluate(() => window.sheetDrawingFixture.switchSheet('data')); await waitSelection(mixed)
  assert.deepEqual((await state()).scene.objects, before.scene.objects)
  await grid().press('Escape'); await waitSelection([])
  await page.evaluate(() => window.sheetDrawingFixture.switchSheet('other')); await page.evaluate(() => window.sheetDrawingFixture.switchSheet('data')); await waitSelection([])
})

test('Ant popup theme and keyboard context focus do not create content history; read-only mixed controls cannot commit', async () => {
  await page.evaluate(selection => window.sheetDrawingFixture.select(selection), mixed); await grid().focus(); const before = await state()
  await grid().press('Shift+F10'); const menu = page.getByRole('menu').last(); await expect(menu).toBeVisible()
  const light = await menu.evaluate(node => getComputedStyle(node).backgroundColor); await page.keyboard.press('Escape')
  await page.evaluate(() => window.sheetDrawingFixture.appearance(true, 'grid')); await grid().focus(); await grid().press('Shift+F10')
  assert.notEqual(await page.getByRole('menu').last().evaluate(node => getComputedStyle(node).backgroundColor), light)
  await page.keyboard.press('Escape'); await expect(grid()).toBeFocused(); assert.deepEqual((await state()).model, before.model)
  await page.evaluate(() => window.sheetDrawingFixture.mount({ readonly: true })); await page.evaluate(selection => window.sheetDrawingFixture.select(selection), mixed)
  const locked = await state(); await expect(toolbar().getByRole('button', { name: '对齐绘图对象', exact: true })).toBeDisabled()
  await grid().focus(); await grid().press('Delete'); await grid().press('ArrowRight'); assert.deepEqual((await state()).model, locked.model)
  await waitSelection(mixed)
})

test('mixed Delete removes only selected owners in one native history and restores the shared selection on undo', async () => {
  await page.evaluate(selection => window.sheetDrawingFixture.select(selection), mixed); await grid().focus(); const before = await state()
  await grid().press('Delete'); await waitHistory(before.history.undo + 1)
  const removed = await state(); assert.deepEqual(removed.model.sheets[0].images.map(image => image.id), ['d']); assert.equal(removed.model.charts.length, 0)
  await waitSelection([]); await page.evaluate(() => window.sheetDrawingFixture.undo()); await waitSelection(mixed)
  assert.deepEqual((await state()).model, before.model)
})

test('mixed Canvas arrow keys retain all movements in one timed undo and redo the final native-owner state', async () => {
  await page.evaluate(() => { const now = Date.now() + 1000; let tick = 0; Date.now = () => now + ++tick / 1000 })
  await page.evaluate(selection => window.sheetDrawingFixture.select(selection), mixed); await grid().focus()
  const before = await state()
  await grid().press('ArrowRight'); await waitHistory(before.history.undo + 1)
  await grid().press('ArrowDown'); await page.waitForFunction(revision => window.sheetDrawingFixture.state().revision === revision, before.revision + 2)
  await grid().press('Shift+ArrowLeft'); await page.waitForFunction(revision => window.sheetDrawingFixture.state().revision === revision, before.revision + 3)
  const after = await state(); assert.equal(after.history.undo, before.history.undo + 1)
  assert.deepEqual(after.commands.slice(before.commands.length).map(command => command.id), Array(3).fill('sheet.command.move-drawing'))
  for (const ref of mixed) {
    const old = object(before, ref.kind, ref.id).geometry, next = object(after, ref.kind, ref.id).geometry
    near(next.matrix.e, old.matrix.e - 9); near(next.matrix.f, old.matrix.f + 1)
  }
  assert.deepEqual(after.model.charts[0].size, before.model.charts[0].size)
  await page.evaluate(() => window.sheetDrawingFixture.undo()); await waitSelection(mixed); assert.deepEqual((await state()).model, before.model)
  await page.evaluate(() => window.sheetDrawingFixture.redo()); assert.deepEqual((await state()).model, after.model)
})

test('a transformed group moves all members once through the same keyboard command at zoom', async () => {
  await page.evaluate(() => { const now = Date.now() + 1000; let tick = 0; Date.now = () => now + ++tick / 1000 })
  await page.evaluate(selection => window.sheetDrawingFixture.select(selection), mixed); await menuAction('组合或取消组合', '组合')
  const grouped = await state(), group = grouped.selection[0]
  await page.evaluate(({ group }) => window.sheetDrawingFixture.transform([group], { a: 1, b: 0.12, c: 0.18, d: 1, e: 40, f: 20 }), { group })
  await page.evaluate(() => window.sheetDrawingFixture.zoom(125)); await grid().focus(); const before = await state()
  await grid().press('Shift+ArrowRight'); await waitHistory(before.history.undo + 1)
  await grid().press('ArrowUp'); await page.waitForFunction(revision => window.sheetDrawingFixture.state().revision === revision, before.revision + 2)
  const after = await state(); assert.equal(after.history.undo, before.history.undo + 1)
  for (const ref of mixed) {
    const old = object(before, ref.kind, ref.id).geometry, next = object(after, ref.kind, ref.id).geometry
    near(next.matrix.e, old.matrix.e + 10); near(next.matrix.f, old.matrix.f - 1)
    for (const name of ['a', 'b', 'c', 'd']) near(next.matrix[name], old.matrix[name])
  }
  assert.deepEqual(after.scene.state.groups.map(group => group.members), before.scene.state.groups.map(group => group.members))
  await page.evaluate(() => window.sheetDrawingFixture.undo()); await waitSelection([group]); assert.deepEqual((await state()).model, before.model)
})

test('a single image uses the shared move command, ignores consumed/composition keys and preserves a saved undo boundary', async () => {
  await page.evaluate(() => { const now = Date.now() + 1000; let tick = 0; Date.now = () => now + ++tick / 1000 })
  await clickRef('image', 'a'); await grid().focus(); const before = await state()
  await grid().press('ArrowRight'); await waitHistory(before.history.undo + 1); const first = await state()
  assert.equal(first.commands.at(-1).id, 'sheet.command.move-drawing')
  await grid().evaluate(node => {
    const consumed = new KeyboardEvent('keydown', { key: 'ArrowLeft', bubbles: true, cancelable: true }); consumed.preventDefault(); node.dispatchEvent(consumed)
    node.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowLeft', keyCode: 229, isComposing: true, bubbles: true, cancelable: true }))
  })
  assert.deepEqual((await state()).model, first.model)
  await grid().press('ArrowDown'); await page.waitForFunction(revision => window.sheetDrawingFixture.state().revision === revision, before.revision + 2)
  assert.equal((await state()).history.undo, before.history.undo + 1)
  const saved = await page.evaluate(() => window.sheetDrawingFixture.markSaved()); assert.equal(saved.history.dirty, false)
  await grid().press('ArrowRight'); await waitHistory(before.history.undo + 2)
  assert.equal((await state()).history.dirty, true)
  await page.evaluate(() => window.sheetDrawingFixture.undo())
  assert.deepEqual((await state()).scene.objects, saved.scene.objects); assert.equal((await state()).history.dirty, false)
})

// Deferred chart-transformer and screenshot drafts. These cases have not run.
const chartControl = (handle, pane) => page.evaluate(({ handle, pane }) => window.sheetDrawingFixture.chartResizeControl(handle, pane), { handle, pane })
const selectChartOnly = () => page.evaluate(() => window.sheetDrawingFixture.select([{ kind: 'chart', id: 'c' }]))
const chartInfo = value => value.model.charts.find(chart => chart.id === 'c')
const oppositeChartAnchor = (frame, handle) => drawingAffinePoint(frame.matrix,
  frame.width * (handle.includes('w') ? 1 : handle.includes('e') ? 0 : .5),
  frame.height * (handle.includes('n') ? 1 : handle.includes('s') ? 0 : .5))
const samePoint = (actual, expected) => { near(actual.x, expected.x); near(actual.y, expected.y) }
async function resizePreview(start, dx, dy) {
  await page.mouse.move(start.x, start.y); await page.mouse.down(); await page.mouse.move(start.x + dx, start.y + dy, { steps: 6 })
  await page.evaluate(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))))
}

for (const handle of ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']) test('whole-chart ' + handle + ' paints a transient preview and commits one exact native resize with undo/redo/reopen', async () => {
  await selectChartOnly(); await expect(page.locator('.chart-resize-handle')).toHaveCount(8)
  assert.deepEqual(await page.locator('.chart-resize-handle').evaluateAll(nodes => nodes.map(node => node.dataset.chartResizeHandle)),
    ['nw', 'n', 'ne', 'w', 'e', 'sw', 's', 'se'])
  const before = await state(), start = await chartControl(handle),
    dx = handle.includes('w') ? -30 : handle.includes('e') ? 30 : 0,
    dy = handle.includes('n') ? -25 : handle.includes('s') ? 25 : 0
  await expectHitCursor(start, start.cursor)
  await resizePreview(start, dx, dy)
  const preview = await state(); assert.deepEqual(preview.model, before.model); assert.deepEqual(preview.history, before.history)
  assert.ok(preview.paint.canvas > before.paint.canvas)
  await page.mouse.up(); await waitHistory(before.history.undo + 1)
  const after = await state(), old = object(before, 'chart', 'c').geometry, next = object(after, 'chart', 'c').geometry,
    commands = after.commands.slice(before.commands.length).filter(command => command.id === 'sheet.command.update-chart')
  assert.equal(commands.length, 1); assert.equal(commands[0].params.expectedRevision, before.revision)
  samePoint(oppositeChartAnchor(next, handle), oppositeChartAnchor(old, handle))
  near(next.width, old.width + (dx ? 30 : 0)); near(next.height, old.height + (dy ? 25 : 0))
  assert.deepEqual(chartInfo(after).options, chartInfo(before).options)
  await page.evaluate(() => window.sheetDrawingFixture.undo()); assert.deepEqual((await state()).model, before.model)
  await page.evaluate(() => window.sheetDrawingFixture.redo()); assert.deepEqual((await state()).model, after.model)
  await page.evaluate(() => window.sheetDrawingFixture.reopen()); assert.deepEqual((await state()).model, after.model)
})

for (const cancel of [false, true]) test('native touch ' + (cancel ? 'cancel' : 'resize') + ' starts 20 screen pixels outside the chart handle artwork', async () => {
  await selectChartOnly(); await page.evaluate(() => window.sheetDrawingFixture.zoom(125))
  const before = await state(), handle = await chartControl('e'), start = { x: handle.x + 20, y: handle.y },
    client = await page.context().newCDPSession(page)
  try {
    await client.send('Emulation.setTouchEmulationEnabled', { enabled: true, maxTouchPoints: 1 })
    await client.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [{ x: start.x, y: start.y }] })
    for (let step = 1; step <= 5; step++) await client.send('Input.dispatchTouchEvent', {
      type: 'touchMove', touchPoints: [{ x: start.x + step * 6, y: start.y }],
    })
    await page.evaluate(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))))
    assert.deepEqual((await state()).model, before.model); assert.deepEqual((await state()).history, before.history)
    await client.send('Input.dispatchTouchEvent', { type: cancel ? 'touchCancel' : 'touchEnd', touchPoints: [] })
    if (cancel) {
      assert.deepEqual((await state()).model, before.model); assert.deepEqual((await state()).history, before.history)
    } else {
      await waitHistory(before.history.undo + 1)
      near(chartInfo(await state()).size.width, chartInfo(before).size.width + 24)
    }
  } finally { await client.send('Emulation.setTouchEmulationEnabled', { enabled: false }); await client.detach() }
})

test('ordinary touch panning still scrolls on cells outside the selected chart', async () => {
  await selectChartOnly()
  const before = await state(), client = await page.context().newCDPSession(page), surface = page.locator('.canvas-scroll')
  const origin = await surface.evaluate(element => {
    const rect = element.getBoundingClientRect()
    return { x: rect.left + .8 * rect.width, y: rect.top + .8 * rect.height, top: element.scrollTop }
  })
  try {
    await client.send('Emulation.setTouchEmulationEnabled', { enabled: true, maxTouchPoints: 1 })
    await client.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [{ x: origin.x, y: origin.y }] })
    for (let i = 1; i <= 5; i++) await client.send('Input.dispatchTouchEvent', {
      type: 'touchMove', touchPoints: [{ x: origin.x, y: origin.y - i * 20 }],
    })
    await client.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] })
    await expect.poll(() => surface.evaluate(element => element.scrollTop)).toBeGreaterThan(origin.top)
    assert.deepEqual((await state()).history, before.history)
  } finally { await client.send('Emulation.setTouchEmulationEnabled', { enabled: false }); await client.detach() }
})

for (const [name, delta, handle] of [
  ['shear', { a: 1.1, b: .18, c: .25, d: 1, e: 20, f: 0 }, 'n'],
  ['reflection', { a: -1, b: .15, c: .2, d: 1, e: 900, f: 0 }, 'w'],
  ['quarter rotation', { a: 0, b: 1, c: -1, d: 0, e: 750, f: -100 }, 'se'],
]) test(name + ' whole-chart handle shares the rotated cursor, retained basis and fixed opposite anchor with Canvas', async () => {
  await selectChartOnly(); await page.evaluate(delta => window.sheetDrawingFixture.transform([{ kind: 'chart', id: 'c' }], delta), delta)
  await page.evaluate(() => window.sheetDrawingFixture.zoom(125))
  const before = await state(), frame = object(before, 'chart', 'c').geometry, start = await chartControl(handle),
    x = handle.includes('w') ? -24 : handle.includes('e') ? 24 : 0,
    y = handle.includes('n') ? -20 : handle.includes('s') ? 20 : 0,
    dx = (frame.matrix.a * x + frame.matrix.c * y) * start.zoom, dy = (frame.matrix.b * x + frame.matrix.d * y) * start.zoom
  await expectHitCursor(start, start.cursor); await resizePreview(start, dx, dy)
  assert.deepEqual((await state()).model, before.model)
  await page.mouse.up(); await waitHistory(before.history.undo + 1)
  const after = await state(), next = object(after, 'chart', 'c').geometry
  samePoint(oppositeChartAnchor(next, handle), oppositeChartAnchor(frame, handle))
  for (const component of ['a', 'b', 'c', 'd']) near(next.matrix[component], frame.matrix[component])
  assert.deepEqual(after.commands.at(-1).params.patch.drawingGeometry, chartInfo(after).drawingGeometry)
})

for (const [handle, pane] of [
  ['nw', { frozenX: true, frozenY: true }], ['ne', { frozenX: false, frozenY: true }],
  ['sw', { frozenX: true, frozenY: false }], ['se', { frozenX: false, frozenY: false }],
]) test('whole-chart ' + handle + ' resizes in its visible frozen pane after scrolling at 125%', async () => {
  await page.evaluate(() => window.sheetDrawingFixture.freeze(8, 4)); await page.evaluate(() => window.sheetDrawingFixture.zoom(125))
  await page.evaluate(() => window.sheetDrawingFixture.scroll(60, 35)); await selectChartOnly()
  const before = await state(), start = await chartControl(handle, pane), dx = handle.includes('w') ? -25 : 25, dy = handle.includes('n') ? -20 : 20
  assert.deepEqual(start.pane, pane); await expectHitCursor(start, start.cursor)
  await resizePreview(start, dx, dy); assert.deepEqual((await state()).model, before.model)
  await page.mouse.up(); await waitHistory(before.history.undo + 1)
  const next = object(await state(), 'chart', 'c').geometry, previous = object(before, 'chart', 'c').geometry
  samePoint(oppositeChartAnchor(next, handle), oppositeChartAnchor(previous, handle))
  near(next.width, previous.width + 20); near(next.height, previous.height + 16)
})

test('a selected chart outer handle wins the hit even when another front drawing covers the handle', async () => {
  await page.evaluate(() => window.sheetDrawingFixture.overlapChartResizeHandle('e')); await selectChartOnly()
  const before = await state(), start = await chartControl('e'); await resizePreview(start, 35, 0); await page.mouse.up()
  await waitHistory(before.history.undo + 1)
  const after = await state(); assert.deepEqual(after.model.sheets[0].images, before.model.sheets[0].images)
  near(chartInfo(after).size.width, chartInfo(before).size.width + 35)
  assert.deepEqual(after.selection, [{ kind: 'chart', id: 'c' }]); assert.equal(after.commands.at(-1).id, 'sheet.command.update-chart')
})

for (const cancellation of ['Escape', 'blur', 'lostcapture', 'sheet']) test(cancellation + ' cancels whole-chart resize and ignores the captured late pointerup', async () => {
  await selectChartOnly()
  await page.evaluate(() => document.addEventListener('pointerdown', event => { window.chartResizePointerId = event.pointerId }, { once: true, capture: true }))
  const before = await state(), start = await chartControl('nw'); await resizePreview(start, -40, -25)
  if (cancellation === 'Escape') await page.keyboard.press('Escape')
  if (cancellation === 'blur') await page.evaluate(() => window.dispatchEvent(new Event('blur')))
  if (cancellation === 'sheet') await page.evaluate(() => window.sheetDrawingFixture.switchSheet('other'))
  if (cancellation === 'lostcapture') await page.evaluate(() => {
    const owner = [...document.querySelectorAll('button, [role="grid"]')].find(node => node.hasPointerCapture?.(window.chartResizePointerId))
    if (!owner) throw new Error('Native chart pointer capture was not established')
    owner.releasePointerCapture(window.chartResizePointerId)
  })
  await page.mouse.up()
  const after = await state(); assert.deepEqual(after.model.charts, before.model.charts); assert.deepEqual(after.history, before.history)
  assert.equal(after.commands.slice(before.commands.length).filter(command => command.id === 'sheet.command.update-chart').length, 0)
})

for (const kind of ['veto', 'reentry']) test('whole-chart resize rejects command ' + kind + ' without publishing the stale geometry', async () => {
  await selectChartOnly(); await page.evaluate(kind => window.sheetDrawingFixture.armChartResizeGate(kind), kind)
  const before = await state(), start = await chartControl('w'); await resizePreview(start, -30, 0); await page.mouse.up()
  await expect.poll(async () => (await state()).notices.length).toBeGreaterThan(before.notices.length)
  const after = await state(); assert.deepEqual(after.model.charts, before.model.charts)
  assert.equal(after.history.undo, before.history.undo + (kind === 'reentry' ? 1 : 0))
  if (kind === 'reentry') assert.equal(after.model.sheets[0].name, 'Concurrent')
})

test('worksheet edit revocation during a chart resize retires the preview and a later pointerup cannot commit', async () => {
  await page.evaluate(() => window.sheetDrawingFixture.mount({ allowIdentityChange: true }))
  await selectChartOnly(); const before = await state(), start = await chartControl('se'); await resizePreview(start, 30, 20)
  const revoked = await page.evaluate(() => window.sheetDrawingFixture.revokeChartEdit()); await page.mouse.up()
  const after = await state(); assert.deepEqual(after.model.charts, before.model.charts); assert.deepEqual(after.history, revoked.history)
  await expect(page.locator('.chart-resize-handle')).toHaveCount(8)
  for (const handle of await page.locator('.chart-resize-handle').all()) await expect(handle).toBeDisabled()
})

for (const layout of ['classic', 'grid']) test(layout + ' theme changes retain the chart handle selection and Ant keyboard resizing uses the same native command', async () => {
  await selectChartOnly(); const before = await state()
  await page.evaluate(layout => window.sheetDrawingFixture.appearance(true, layout), layout)
  await expect(page.locator('.chart-resize-handle')).toHaveCount(8)
  assert.deepEqual((await state()).selection, before.selection); assert.deepEqual((await state()).history, before.history)
  const east = page.locator('.chart-resize-handle[data-chart-resize-handle="e"]'); await east.focus(); await expect(east).toBeFocused()
  await east.press('Shift+ArrowRight'); await waitHistory(before.history.undo + 1)
  const after = await state(); near(chartInfo(after).size.width, chartInfo(before).size.width + 10)
  assert.deepEqual(chartInfo(after).position, chartInfo(before).position); assert.deepEqual(after.selection, before.selection)
  await page.evaluate(() => window.sheetDrawingFixture.undo()); assert.deepEqual((await state()).model, before.model)
})

test('synchronous range screenshots clear the chart bitmap axis-pointer while preserving author selection and content history', async () => {
  await selectChartOnly(); await page.evaluate(() => document.fonts.ready)
  await expect.poll(() => page.evaluate(() => window.sheetDrawingFixture.screenshot())).toMatch(/^data:image\/png/)
  const before = await state(), clean = await page.evaluate(() => ({ source: window.sheetDrawingFixture.screenshot(), bitmap: window.sheetDrawingFixture.chartBitmap() })),
    target = await page.evaluate(() => window.sheetDrawingFixture.chartPointerPoint())
  await page.mouse.move(target.x, target.y)
  await expect.poll(() => page.evaluate(() => window.sheetDrawingFixture.chartBitmap())).not.toBe(clean.bitmap)
  const immediate = await page.evaluate(() => {
    // Both calls occur in the same JS task; no overlay animation frame can
    // repair a stale bitmap between the public synchronous API and the read.
    const source = window.sheetDrawingFixture.screenshot()
    return { source, bitmap: window.sheetDrawingFixture.chartBitmap(), state: window.sheetDrawingFixture.state() }
  })
  assert.ok(immediate.bitmap === clean.bitmap, 'Synchronous export must clear the chart axis pointer')
  assert.ok(immediate.source === clean.source, 'The exported range must match the clean range')
  assert.deepEqual(immediate.state.model, before.model); assert.deepEqual(immediate.state.history, before.history)
  assert.deepEqual(immediate.state.selection, before.selection); await expect(page.locator('.chart-resize-handle')).toHaveCount(8)
})

// Deferred ordinary drawing-control drafts. Reuse the existing workbench service.
const drawingControl = (handle, pane) => page.evaluate(({ handle, pane }) => window.sheetDrawingFixture.control(handle, pane), { handle, pane })
const drawingSelection = (kind, id) => page.evaluate(({ kind, id }) => window.sheetDrawingFixture.select([{ kind, id }]), { kind, id })
for (const kind of ['image', 'shape']) for (const handle of ['nw', 'n', 'ne', 'w', 'e', 'sw', 's', 'se']) test(kind + ' ' + handle + ' uses the Canvas artwork, native pointer defaults and one reversible author edit', async () => {
  if (kind === 'shape') await page.evaluate(() => window.sheetDrawingFixture.mount({ withShape: true }))
  const id = kind === 'shape' ? 'shape' : 'a'; await drawingSelection(kind, id)
  const before = await state(), old = object(before, kind, id).geometry, start = await drawingControl(handle),
    dx = handle.includes('w') ? -30 : handle.includes('e') ? 30 : 0, dy = handle.includes('n') ? -10 : handle.includes('s') ? 10 : 0,
    horizontal = handle === 'n' || handle === 's', vertical = handle === 'e' || handle === 'w'
  assert.deepEqual([start.width, start.height, start.radius], horizontal ? [16, 5, 2.5] : vertical ? [5, 16, 2.5] : [8, 8, 4])
  await expectHitCursor(start, start.cursor); await resizePreview(start, dx, dy)
  const preview = await state(); assert.deepEqual(preview.model, before.model); assert.deepEqual(preview.history, before.history)
  await page.mouse.up(); await waitHistory(before.history.undo + 1)
  const after = await state(), next = object(after, kind, id).geometry, oldSize = drawingAffineFrame(old), nextSize = drawingAffineFrame(next)
  samePoint(oppositeChartAnchor(next, handle), oppositeChartAnchor(old, handle))
  if (handle.length === 2) near(nextSize.width / nextSize.height, oldSize.width / oldSize.height)
  else { near(nextSize.width - oldSize.width, dx ? 30 : 0); near(nextSize.height - oldSize.height, dy ? 10 : 0) }
  assert.equal(after.commands.slice(before.commands.length).filter(command => command.id === (kind === 'image' ? 'sheet.command.set-sheet-image' : 'sheet.command.transform-drawing-group')).length, 1)
  if (kind === 'image') assert.deepEqual(after.model.sheets[0].images[0].resource, before.model.sheets[0].images[0].resource)
  else { assert.deepEqual(after.model.sheets[0].shapes[0].source, before.model.sheets[0].shapes[0].source); assert.deepEqual(after.model.sheets[0].shapes[0].text, before.model.sheets[0].shapes[0].text) }
  await page.evaluate(() => window.sheetDrawingFixture.undo()); assert.deepEqual((await state()).model, before.model)
  await page.evaluate(() => window.sheetDrawingFixture.redo()); assert.deepEqual((await state()).model, after.model)
  await page.evaluate(() => window.sheetDrawingFixture.reopen()); assert.deepEqual((await state()).model, after.model)
})

test('an explicitly unlocked image keeps free corner resizing, Shift locks its ratio and Alt keeps the center', async () => {
  await page.evaluate(() => window.sheetDrawingFixture.imageRatio('a', false)); await drawingSelection('image', 'a')
  const before = await state(), original = object(before, 'image', 'a').geometry
  await drag(await drawingControl('se'), 30, 10); await waitHistory(before.history.undo + 1)
  const free = object(await state(), 'image', 'a').geometry; near(free.width, original.width + 30); near(free.height, original.height + 10)
  await page.evaluate(() => window.sheetDrawingFixture.undo()); await drawingSelection('image', 'a')
  await page.keyboard.down('Shift')
  try { await drag(await drawingControl('se'), 30, 10) } finally { await page.keyboard.up('Shift') }
  await waitHistory(before.history.undo + 1)
  const proportional = object(await state(), 'image', 'a').geometry; near(proportional.width / proportional.height, original.width / original.height)
  await page.evaluate(() => window.sheetDrawingFixture.undo()); await drawingSelection('image', 'a')
  await page.keyboard.down('Alt')
  try { await drag(await drawingControl('se'), 30, 10) } finally { await page.keyboard.up('Alt') }
  await waitHistory(before.history.undo + 1)
  const centered = object(await state(), 'image', 'a').geometry
  samePoint(drawingAffinePoint(centered.matrix, centered.width / 2, centered.height / 2), drawingAffinePoint(original.matrix, original.width / 2, original.height / 2))
})

for (const handle of ['nw', 'n', 'ne', 'w', 'e', 'sw', 's', 'se']) test('a retained group ' + handle + ' keeps free corner defaults and transforms every native owner once', async () => {
  await page.evaluate(selection => window.sheetDrawingFixture.select(selection), mixed); await menuAction('组合或取消组合', '组合')
  await page.waitForFunction(() => window.sheetDrawingFixture.state().selection[0]?.kind === 'group')
  const before = await state(), old = before.scene.state.groups[0].frame, start = await drawingControl(handle),
    dx = handle.includes('w') ? -30 : handle.includes('e') ? 30 : 0, dy = handle.includes('n') ? -10 : handle.includes('s') ? 10 : 0
  await expectHitCursor(start, start.cursor); await drag(start, dx, dy); await waitHistory(before.history.undo + 1)
  const after = await state(), next = after.scene.state.groups[0].frame, oldSize = drawingAffineFrame(old), nextSize = drawingAffineFrame(next)
  near(nextSize.width - oldSize.width, dx ? 30 : 0); near(nextSize.height - oldSize.height, dy ? 10 : 0)
  samePoint(oppositeChartAnchor(next, handle), oppositeChartAnchor(old, handle))
  assert.deepEqual(after.scene.state.groups[0].members, before.scene.state.groups[0].members)
  assert.deepEqual(after.model.charts[0].size, before.model.charts[0].size); assert.deepEqual(after.model.charts[0].source, before.model.charts[0].source)
  assert.equal(after.commands.slice(before.commands.length).filter(command => command.id === 'sheet.command.transform-drawing-group').length, 1)
  await page.evaluate(() => window.sheetDrawingFixture.undo()); assert.deepEqual((await state()).model, before.model)
  await page.evaluate(() => window.sheetDrawingFixture.redo()); assert.deepEqual((await state()).model, after.model)
})

for (const selection of [[key('image', 'a')], [key('shape', 'shape')], [key('image', 'a'), key('shape', 'shape')]]) test(keys(selection).join('+') + ' retains affine reflection/shear, rotated cursor and a canceled preview at 125 percent', async () => {
  await page.evaluate(() => window.sheetDrawingFixture.mount({ withShape: true }))
  await page.evaluate(selection => window.sheetDrawingFixture.transform(selection, { a: -1.1, b: .2, c: .25, d: 1, e: 850, f: 0 }), selection)
  await page.evaluate(() => window.sheetDrawingFixture.zoom(125)); await page.evaluate(selection => window.sheetDrawingFixture.select(selection), selection)
  const before = await state(), start = await drawingControl('e')
  assert.equal(start.cursor, selection.length > 1 ? 'e-resize' : 'w-resize'); await expectHitCursor(start, start.cursor)
  await drag(start, -25, 5, true); assert.deepEqual((await state()).model, before.model); assert.deepEqual((await state()).history, before.history)
  await page.evaluate(selection => window.sheetDrawingFixture.select(selection), selection)
  await drag(await drawingControl('e'), -25, 5); await waitHistory(before.history.undo + 1)
  const after = await state()
  for (const ref of selection) {
    const old = object(before, ref.kind, ref.id).geometry, next = object(after, ref.kind, ref.id).geometry
    assert.ok((old.matrix.a * old.matrix.d - old.matrix.b * old.matrix.c) * (next.matrix.a * next.matrix.d - next.matrix.b * next.matrix.c) > 0)
    assert.ok(Math.abs(next.matrix.b) > .01); assert.ok(Math.abs(next.matrix.c) > .01)
  }
  // Saving writes the active zoom to the worksheet without editing its content.
  const reopened = await page.evaluate(() => window.sheetDrawingFixture.reopen())
  assert.deepEqual(reopened.model, { ...after.model, sheets: after.model.sheets.map(sheet =>
    sheet.id === after.model.activeSheetId ? { ...sheet, zoom: 1.25 } : sheet) })
})

for (const [frozenX, frozenY, id] of [[true, true, 'a'], [false, true, 'd'], [true, false, 'a'], [false, false, 'd']]) test('image control in frozen pane ' + frozenX + ':' + frozenY + ' shares scroll/zoom projection and captures one model delta', async () => {
  await page.evaluate(() => window.sheetDrawingFixture.freeze(16, 3))
  if (!frozenY) await page.evaluate(id => window.sheetDrawingFixture.transform([{ kind: 'image', id }], { a: 1, b: 0, c: 0, d: 1, e: 0, f: 350 }), id)
  await page.evaluate(() => window.sheetDrawingFixture.zoom(125)); await page.evaluate(() => window.sheetDrawingFixture.scroll(100, 50)); await drawingSelection('image', id)
  const before = await state(), start = await drawingControl('e', { frozenX, frozenY })
  assert.deepEqual(start.pane, { frozenX, frozenY }); await expectHitCursor(start, start.cursor)
  await drag(start, 25, 0); await waitHistory(before.history.undo + 1)
  const old = drawingAffineFrame(object(before, 'image', id).geometry), next = drawingAffineFrame(object(await state(), 'image', id).geometry)
  near(next.width - old.width, 20); near(next.height, old.height)
})

test('touch obtains the nearest Canvas image control within 22 screen pixels while mouse keeps the precise rectangle', async () => {
  await drawingSelection('image', 'a'); const before = await state(), target = await drawingControl('e'), start = { x: target.x + 18, y: target.y }
  await expectHitCursor(start, 'cell')
  const client = await page.context().newCDPSession(page)
  try {
    await client.send('Emulation.setTouchEmulationEnabled', { enabled: true, maxTouchPoints: 1 })
    await client.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [{ x: start.x, y: start.y }] })
    for (let step = 1; step <= 5; step++) await client.send('Input.dispatchTouchEvent', { type: 'touchMove', touchPoints: [{ x: start.x + step * 5, y: start.y }] })
    await client.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] })
  } finally { await client.send('Emulation.setTouchEmulationEnabled', { enabled: false }); await client.detach() }
  await waitHistory(before.history.undo + 1)
  near(drawingAffineFrame(object(await state(), 'image', 'a').geometry).width, drawingAffineFrame(object(before, 'image', 'a').geometry).width + 25)
})

test('image and ordinary shape rotation use the visible bottom control and preserve the author center', async () => {
  await page.evaluate(() => window.sheetDrawingFixture.mount({ withShape: true }))
  for (const [kind, id] of [['image', 'a'], ['shape', 'shape']]) {
    await drawingSelection(kind, id); const before = await state(), old = object(before, kind, id).geometry, control = await drawingControl('rotate')
    assert.equal(control.side, 'bottom'); await expectHitCursor(control, 'move'); await drag(control, 30, -10); await waitHistory(before.history.undo + 1)
    const next = object(await state(), kind, id).geometry
    samePoint(drawingAffinePoint(next.matrix, next.width / 2, next.height / 2), drawingAffinePoint(old.matrix, old.width / 2, old.height / 2))
    assert.ok(Math.abs(next.matrix.b - old.matrix.b) > .01)
  }
})

for (const reason of ['Escape', 'blur', 'sheet', 'permission']) test('image resize retires a preview after ' + reason + ' and ignores late release', async () => {
  if (reason === 'permission') await page.evaluate(() => window.sheetDrawingFixture.mount({ allowIdentityChange: true }))
  await drawingSelection('image', 'a'); const before = await state(), control = await drawingControl('se'); await resizePreview(control, 30, 15)
  let expectedHistory = before.history
  if (reason === 'Escape') await page.keyboard.press('Escape')
  if (reason === 'blur') await page.evaluate(() => window.dispatchEvent(new Event('blur')))
  if (reason === 'sheet') await page.evaluate(() => window.sheetDrawingFixture.switchSheet('other'))
  if (reason === 'permission') expectedHistory = (await page.evaluate(() => window.sheetDrawingFixture.revokeChartEdit())).history
  await page.mouse.up(); const after = await state()
  assert.deepEqual(after.model.sheets[0].images, before.model.sheets[0].images); assert.deepEqual(after.history, expectedHistory)
})

// Deferred DOM-host and hover-lifecycle drafts; the shared validation service owns execution.
for (const kind of ['image', 'shape']) test(kind + ' rotation avoids the measured floating toolbar after content/position/theme changes and releases hidden hosts', async () => {
  await page.evaluate(() => window.sheetDrawingFixture.mount({ withShape: true }))
  const id = kind === 'image' ? 'a' : 'shape'
  await page.evaluate(({ kind, id }) => window.sheetDrawingFixture.transform([{ kind, id }],
    { a: 1, b: 0, c: 0, d: 1, e: kind === 'image' ? 0 : -200, f: kind === 'image' ? 280 : 0 }), { kind, id })
  await drawingSelection(kind, id)
  const menu = kind === 'image' ? page.getByRole('toolbar', { name: '图片工具', exact: true }) : toolbar(),
    before = await state(), initial = await drawingControl('rotate')
  assert.equal(initial.side, 'bottom')
  await menu.evaluate((element, target) => {
    element.dataset.originalStyle = element.getAttribute('style') ?? ''
    // Vue owns left/top. Offset the actual measured host across the control.
    element.style.transform = `translate(${target.x - element.offsetLeft - 120}px, ${target.y - element.offsetTop - 16}px)`
    element.style.width = '240px'; element.style.height = '32px'; element.style.boxSizing = 'border-box'
  }, initial.local)
  const hasAdjusted = async () => {
    const next = await drawingControl('rotate')
    await page.mouse.move(next.x, next.y)
    return page.evaluate(({ x, y }) => getComputedStyle(document.elementFromPoint(x, y)).cursor, next)
  }
  await expect.poll(hasAdjusted).toBe('move')
  let adjusted = await drawingControl('rotate'); assert.equal(adjusted.adjusted, true)
  const bounds = (await page.evaluate(() => window.sheetDrawingFixture.toolbarObstacles()))[0].bounds,
    nearest = { x: Math.max(bounds.left, Math.min(bounds.right, adjusted.local.x)), y: Math.max(bounds.top, Math.min(bounds.bottom, adjusted.local.y)) }
  assert.ok(Math.hypot(adjusted.local.x - nearest.x, adjusted.local.y - nearest.y) >= 13)
  await menu.evaluate(element => { element.style.visibility = 'hidden'; element.style.width = '241px' })
  await expect.poll(async () => {
    await page.mouse.move(initial.x, initial.y)
    return page.evaluate(({ x, y }) => getComputedStyle(document.elementFromPoint(x, y)).cursor, initial)
  }).toBe('move')
  await grid().locator('[data-original-style][role="toolbar"]').evaluate(element => {
    element.setAttribute('style', element.dataset.originalStyle); delete element.dataset.originalStyle
  })
  await page.evaluate(() => window.sheetDrawingFixture.appearance(true, 'grid'))
  await expect(menu).toBeVisible(); adjusted = await drawingControl('rotate'); await expectHitCursor(adjusted, 'move')
  assert.deepEqual((await state()).history, before.history); assert.deepEqual((await state()).model, before.model)
  await page.evaluate(() => window.sheetDrawingFixture.select([])); await expect(menu).toHaveCount(0)
  assert.deepEqual(await page.evaluate(() => window.sheetDrawingFixture.toolbarObstacles()), [])
})

test('chart native hover yields to an overlapping image, outer controls and floating toolbar without retaining author highlights', async () => {
  await page.evaluate(() => window.sheetDrawingFixture.overlapImage())
  const title = await page.evaluate(() => window.sheetDrawingFixture.authorPoint('title')), bridge = page.locator('.chart-hitbox[data-chart-id="c"]')
  await page.mouse.move(title.x, title.y); await expect(bridge).toHaveClass(/chart-title-hover/)
  const image = await page.evaluate(() => window.sheetDrawingFixture.point('image', 'a', { x: .5, y: .5 }))
  await expectHitCursor(image, 'grab'); await expect(bridge).not.toHaveClass(/chart-title-hover/)
  await drawingSelection('image', 'a'); const control = await drawingControl('e'); await expectHitCursor(control, 'e-resize')
  await drawingSelection('image', 'd')
  await page.mouse.move(title.x, title.y); await expect(bridge).toHaveClass(/chart-title-hover/)
  const menu = page.getByRole('toolbar', { name: '图片工具', exact: true }), rect = await menu.boundingBox()
  await page.mouse.move(rect.x + 1, rect.y + 1); await expect(bridge).not.toHaveClass(/chart-title-hover/)
  await expect(menu).toHaveCSS('cursor', 'default')
})

for (const reason of ['leave', 'scroll', 'zoom', 'selection', 'owner', 'blur', 'sheet']) test('chart native hover clears after ' + reason + ' without changing content', async () => {
  const before = await state(), title = await page.evaluate(() => window.sheetDrawingFixture.authorPoint('title')), bridge = page.locator('.chart-hitbox[data-chart-id="c"]')
  await page.mouse.move(title.x, title.y); await expect(bridge).toHaveClass(/chart-title-hover/)
  if (reason === 'leave') await page.mouse.move(0, 0)
  if (reason === 'scroll') await page.evaluate(() => window.sheetDrawingFixture.scroll(0, 110))
  if (reason === 'zoom') await page.evaluate(() => window.sheetDrawingFixture.zoom(125))
  if (reason === 'selection') await drawingSelection('image', 'd')
  if (reason === 'owner') await page.evaluate(() => window.sheetDrawingFixture.switchUser('peer'))
  if (reason === 'blur') await page.evaluate(() => window.dispatchEvent(new Event('blur')))
  if (reason === 'sheet') await page.evaluate(() => window.sheetDrawingFixture.switchSheet('other'))
  await expect(page.locator('.chart-hitbox.chart-title-hover, .chart-hitbox.chart-element-hover, .chart-hitbox.chart-plot-area-hover, .chart-hitbox.chart-pivot-axis-hover')).toHaveCount(0)
  const after = await state(); assert.deepEqual(after.model.charts, before.model.charts); assert.deepEqual(after.model.sheets[0].images, before.model.sheets[0].images)
  if (reason !== 'owner') assert.deepEqual(after.history, before.history)
})

// Deferred keyboard ownership drafts. No browser or native IME acceptance has run for this group.
for (const kind of ['image', 'shape', 'group', 'chart']) test(kind + ' Escape retires capture before a late pointerup, retains selection and then clears it without history', async () => {
  if (kind === 'shape') await page.evaluate(() => window.sheetDrawingFixture.mount({ withShape: true }))
  if (kind === 'group') {
    await page.evaluate(selection => window.sheetDrawingFixture.select(selection), mixed)
    await menuAction('组合或取消组合', '组合')
    await page.waitForFunction(() => window.sheetDrawingFixture.state().selection[0]?.kind === 'group')
  } else await drawingSelection(kind, kind === 'image' ? 'a' : kind === 'shape' ? 'shape' : 'c')
  const before = await state(), start = kind === 'chart' ? await chartControl('se') : await drawingControl('se')
  await resizePreview(start, 45, 25)
  assert.deepEqual((await state()).model, before.model); assert.deepEqual((await state()).history, before.history)
  await page.keyboard.press('Escape'); await page.mouse.up()
  await waitSelection(before.selection)
  assert.deepEqual((await state()).model, before.model); assert.deepEqual((await state()).history, before.history)
  await grid().focus(); await grid().press('Escape'); await waitSelection([])
  assert.deepEqual((await state()).model, before.model); assert.deepEqual((await state()).history, before.history)
})

test('ordinary shape arrows retain timed native history while consumed/IME keys and modified Delete preserve the model', async () => {
  await page.evaluate(() => window.sheetDrawingFixture.mount({ withShape: true }))
  await page.evaluate(() => { const now = Date.now() + 1000; let tick = 0; Date.now = () => now + ++tick / 1000 })
  await drawingSelection('shape', 'shape'); await grid().focus(); const before = await state()
  await grid().evaluate(node => {
    for (const key of ['ArrowLeft', 'Delete']) {
      const consumed = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }); consumed.preventDefault(); node.dispatchEvent(consumed)
      node.dispatchEvent(new KeyboardEvent('keydown', { key, keyCode: 229, isComposing: true, bubbles: true, cancelable: true }))
    }
  })
  assert.deepEqual((await state()).model, before.model); assert.deepEqual((await state()).history, before.history)
  await grid().press('ArrowRight'); await waitHistory(before.history.undo + 1)
  await grid().press('ArrowRight'); await grid().press('Shift+ArrowDown')
  await page.waitForFunction(revision => window.sheetDrawingFixture.state().revision === revision, before.revision + 3)
  const moved = await state(), old = object(before, 'shape', 'shape').geometry, next = object(moved, 'shape', 'shape').geometry
  near(next.matrix.e, old.matrix.e + 2); near(next.matrix.f, old.matrix.f + 10)
  assert.equal(moved.history.undo, before.history.undo + 1)
  for (const modifier of ['Control', 'Meta', 'Alt']) await grid().press(modifier + '+Delete')
  assert.deepEqual((await state()).model, moved.model); assert.deepEqual((await state()).history, moved.history)
  await grid().press('Backspace'); await waitHistory(moved.history.undo + 1)
  const deleted = await state(); assert.deepEqual(deleted.model.sheets[0].shapes, [])
  await page.evaluate(() => window.sheetDrawingFixture.undo()); await waitSelection([key('shape', 'shape')]); assert.deepEqual((await state()).model, moved.model)
  await page.evaluate(() => window.sheetDrawingFixture.redo()); assert.deepEqual((await state()).model, deleted.model)
  await page.evaluate(() => window.sheetDrawingFixture.undo()); await page.evaluate(() => window.sheetDrawingFixture.reopen())
  assert.deepEqual((await state()).model, moved.model)
})

test('chart bridge and Canvas arrows share one timed history and Backspace deletes one native owner with undo/redo/reopen', async () => {
  await page.evaluate(() => { const now = Date.now() + 1000; let tick = 0; Date.now = () => now + ++tick / 1000 })
  await selectChartOnly(); const bridge = page.locator('#app .chart-hitbox[data-chart-id="c"]'), before = await state()
  await bridge.focus(); await bridge.press('ArrowRight'); await waitHistory(before.history.undo + 1)
  await grid().focus(); await grid().press('Shift+ArrowDown')
  await bridge.focus(); await bridge.press('ArrowRight')
  await page.waitForFunction(revision => window.sheetDrawingFixture.state().revision === revision, before.revision + 3)
  const moved = await state(), old = object(before, 'chart', 'c').geometry, next = object(moved, 'chart', 'c').geometry
  near(next.matrix.e, old.matrix.e + 2); near(next.matrix.f, old.matrix.f + 10)
  assert.equal(moved.history.undo, before.history.undo + 1); assert.deepEqual(chartInfo(moved).size, chartInfo(before).size)
  assert.deepEqual(chartInfo(moved).source, chartInfo(before).source)
  assert.equal(moved.commands.filter(command => command.id === 'sheet.command.move-drawing').length, 3)
  for (const modifier of ['Control', 'Meta', 'Alt']) await bridge.press(modifier + '+Delete')
  assert.deepEqual((await state()).model, moved.model); assert.deepEqual((await state()).history, moved.history)
  await bridge.press('Backspace'); await waitHistory(moved.history.undo + 1)
  const removed = await state(); assert.deepEqual(removed.model.charts, []); assert.deepEqual(removed.model.sheets[0].images, moved.model.sheets[0].images)
  await page.evaluate(() => window.sheetDrawingFixture.undo()); assert.deepEqual((await state()).model, moved.model)
  await page.evaluate(() => window.sheetDrawingFixture.redo()); assert.deepEqual((await state()).model, removed.model)
  await page.evaluate(() => window.sheetDrawingFixture.undo()); await page.evaluate(() => window.sheetDrawingFixture.reopen())
  assert.deepEqual((await state()).model, moved.model)
})

test('chart Enter respects composition and consumed keys, then Escape exits the author before clearing the chart selection', async () => {
  const title = await page.evaluate(() => window.sheetDrawingFixture.authorPoint('title'))
  await page.mouse.click(title.x, title.y)
  const bridge = page.locator('#app .chart-hitbox[data-chart-id="c"]'), editor = page.getByRole('textbox', { name: '编辑图表标题', exact: true })
  await expect(bridge).toHaveAttribute('data-title-selected', 'title'); await bridge.focus(); const before = await state()
  await bridge.evaluate(node => {
    const consumed = new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }); consumed.preventDefault(); node.dispatchEvent(consumed)
    node.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', keyCode: 229, isComposing: true, bubbles: true, cancelable: true }))
  })
  await expect(bridge).toBeFocused(); assert.deepEqual((await state()).history, before.history)
  await bridge.press('Enter'); await expect(editor).toBeFocused()
  await editor.press('End'); await editor.press('Delete')
  await expect(bridge).toHaveAttribute('data-title-selected', 'title'); assert.deepEqual((await state()).history, before.history)
  await bridge.focus(); await bridge.press('Escape')
  await expect(bridge).not.toHaveAttribute('data-title-selected', 'title'); await waitSelection([key('chart', 'c')]); await expect(bridge).toBeFocused()
  await bridge.press('Escape'); await waitSelection([]); await expect(grid()).toBeFocused()
  assert.deepEqual((await state()).model, before.model); assert.deepEqual((await state()).history, before.history)
})

test('Escape in another Studio with the same unit and drawing IDs preserves the first chart author and both content histories', async () => {
  const title = await page.evaluate(() => window.sheetDrawingFixture.authorPoint('title'))
  await page.mouse.click(title.x, title.y)
  const bridge = page.locator('#app .chart-hitbox[data-chart-id="c"]')
  await expect(bridge).toHaveAttribute('data-title-selected', 'title'); const before = await state()
  await page.evaluate(() => window.sheetDrawingFixture.mountPeer())
  const peerGrid = page.locator('.sheet-keyboard-peer [role="grid"][aria-label="工作表画布"]'), peerBefore = await page.evaluate(() => window.sheetDrawingFixture.peerState())
  await peerGrid.focus(); await peerGrid.press('Escape')
  await page.waitForFunction(() => window.sheetDrawingFixture.peerSelection().length === 0)
  await expect(bridge).toHaveAttribute('data-title-selected', 'title'); await expect(peerGrid).toBeFocused(); await waitSelection([key('chart', 'c')])
  const peerAfter = await page.evaluate(() => window.sheetDrawingFixture.peerState())
  assert.deepEqual(peerAfter.model, peerBefore.model); assert.deepEqual(peerAfter.history, peerBefore.history)
  assert.deepEqual((await state()).model, before.model); assert.deepEqual((await state()).history, before.history)
  await page.evaluate(() => window.sheetDrawingFixture.releasePeer())
  await bridge.focus(); await bridge.press('Escape'); await expect(bridge).not.toHaveAttribute('data-title-selected', 'title')
  await bridge.press('Escape'); await waitSelection([])
  assert.deepEqual((await state()).history, before.history)
})

test('shadow editors retain their keys and another realm uses its own Canvas host without changing drawing history', async () => {
  await drawingSelection('image', 'a'); const before = await state()
  const results = await grid().evaluate(root => {
    const shadowHost = document.createElement('div'), iframe = document.createElement('iframe'), results = []
    root.append(shadowHost); document.body.append(iframe)
    try {
      const shadow = shadowHost.attachShadow({ mode: 'open' }), input = document.createElement('input')
      shadow.append(input); input.focus()
      const observe = event => results.push(window.sheetDrawingFixture.keyboardAllowed(event, { host: root }))
      root.addEventListener('keydown', observe)
      try {
        for (const key of ['Delete', 'ArrowRight', 'Escape']) input.dispatchEvent(new KeyboardEvent('keydown', { key, composed: true, bubbles: true, cancelable: true }))
      } finally { root.removeEventListener('keydown', observe) }
      const doc = iframe.contentDocument, host = doc.createElement('div'), editor = doc.createElement('input'), surface = doc.createElement('div')
      host.append(editor, surface); doc.body.append(host)
      host.addEventListener('keydown', event => {
        results.push(window.sheetDrawingFixture.keyboardAllowed(event, { host }))
        results.push(window.sheetDrawingFixture.keyboardAllowed(event, { host: root }))
      })
      for (const target of [editor, surface]) target.dispatchEvent(new iframe.contentWindow.KeyboardEvent('keydown', { key: 'Delete', bubbles: true, cancelable: true }))
      return results
    } finally { shadowHost.remove(); iframe.remove() }
  })
  assert.deepEqual(results, [false, false, false, false, false, true, false])
  await waitSelection([key('image', 'a')]); assert.deepEqual((await state()).model, before.model); assert.deepEqual((await state()).history, before.history)
})

test('read-only Canvas and chart Escape clear only view selection after consumed or composing Escape retains it', async () => {
  await page.evaluate(() => window.sheetDrawingFixture.mount({ readonly: true }))
  await page.evaluate(selection => window.sheetDrawingFixture.select(selection), mixed); await grid().focus(); const before = await state()
  await grid().evaluate(node => {
    const consumed = new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }); consumed.preventDefault(); node.dispatchEvent(consumed)
    node.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', keyCode: 229, isComposing: true, bubbles: true, cancelable: true }))
  })
  await waitSelection(mixed); await grid().press('Escape'); await waitSelection([])
  await selectChartOnly(); const bridge = page.locator('#app .chart-hitbox[data-chart-id="c"]')
  await bridge.focus(); await bridge.press('Escape'); await waitSelection([])
  assert.deepEqual((await state()).model, before.model); assert.deepEqual((await state()).history, before.history)
})


test('common panel owns mixed selection, group transform and stale input lifetime', async () => {
  await page.evaluate(selection => window.sheetDrawingFixture.select(selection), mixed); await waitSelection(mixed)
  const before = await state(), panel = page.getByRole('dialog', { name: '绘图属性' })
  const open = () => toolbar().getByRole('button', { name: '绘图属性' }).click()
  await open()
  await expect(panel.getByRole('button', { name: '左对齐' })).toBeVisible()
  await expect(panel.getByRole('spinbutton')).toHaveCount(0)
  await panel.getByRole('button', { name: '组合', exact: true }).click()
  await waitHistory(before.history.undo + 1); await expect(panel).toHaveCount(0)
  const grouped = await state()
  await open()
  await expect(panel.getByRole('button', { name: '左对齐' })).toHaveCount(0)
  const width = panel.getByRole('spinbutton', { name: '宽度' })
  await panel.getByRole('checkbox', { name: '锁定纵横比' }).check()
  const initial = drawingAffineFrame(grouped.scene.state.groups[0].frame)
  await width.fill(String(initial.width * 2)); await width.press('Enter')
  await waitHistory(before.history.undo + 2)
  const resized = await state()
  near(drawingAffineFrame(resized.scene.state.groups[0].frame).height, initial.height * 2)
  await width.fill('222')
  await page.evaluate(() => window.sheetDrawingFixture.select([{ kind: 'chart', id: 'c' }]))
  await expect(panel).toHaveCount(0)
  assert.equal((await state()).history.undo, before.history.undo + 2)
  await open()
  await panel.getByRole('spinbutton', { name: '旋转' }).fill('45')
  await panel.getByRole('spinbutton', { name: '旋转' }).press('Enter')
  await waitHistory(before.history.undo + 3)
  const edited = await state()
  assert.deepEqual(object(edited, 'image', 'a').geometry, object(resized, 'image', 'a').geometry)
  const chart = object(edited, 'chart', 'c').geometry
  near(Math.atan2(chart.matrix.b, chart.matrix.a) * 180 / Math.PI, 45)
  await page.evaluate(() => window.sheetDrawingFixture.undo())
  assert.deepEqual((await state()).model, resized.model)
})
