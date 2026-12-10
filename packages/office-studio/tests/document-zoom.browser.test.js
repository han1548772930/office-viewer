import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

// Real Ant/Canvas/Facade/view-history integration; results are tracked in PROJECT_FEATURES.md.
const fixturePath = '/__document-zoom-contract__'
const fixture = `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><style>body{margin:0}#app{height:100vh}</style></head><body><div id="app"></div><script type="module">
import 'antdv-next/dist/reset.css'
import 'antdv-next/dist/antd.css'
import { createApp, h, nextTick, ref, shallowRef, triggerRef } from 'vue'
import { createOfficeI18n as createDocsFixtureI18n } from '/packages/office-studio/src/i18n/office-i18n'
import { ConfigProvider, theme } from 'antdv-next'
import { OfficeStudio } from '/packages/office-studio/src/api/office-studio'
import { FDocument } from '/packages/office-studio/src/api/facade'
import DocumentWorkbench from '/packages/office-studio/src/components/DocumentWorkbench.vue'
import { sceneOffset } from '/packages/office-studio/src/features/document/rendering/document-scene'
const source = id => ({ id, title: id, documentStyle: { documentFlavor: 1 }, body: { dataStream: '甲乙丙丁\\r\\n' }, settings: { zoomRatio: id === 'zoom-a' ? 0.8 : 2, kept: 'setting' } })
let studio = new OfficeStudio({ currentUserId: 'reader' })
studio.createDocument(source('zoom-a')); studio.createDocument(source('zoom-b')); studio.activateDocument('zoom-a')
const api = shallowRef(new FDocument(studio, 'zoom-a')), model = shallowRef(api.value.getModel()), variant = ref('classic'), dark = ref(false), notices = []
const workbench = ref()
let subscriptions = [], cancel
function observe() {
  for (const subscription of subscriptions) subscription.dispose()
  subscriptions = [studio.events.addEvent('ContentChanged', event => { if (event.unitId === api.value.id) model.value = api.value.getModel() }),
    api.value.onZoomRatioChanged(() => { model.value = api.value.getModel(); triggerRef(model) })]
}
observe()
window.documentZoomFixture = {
  glyphPoint: () => {
    const scroll = document.querySelector('.document-scroll'), bounds = scroll.getBoundingClientRect()
    const layout = workbench.value.$refs.canvasRef.getLayout(), ratio = api.value.getZoomRatio()
    const offset = sceneOffset(layout, { width: scroll.clientWidth, height: scroll.clientHeight, scrollLeft: scroll.scrollLeft, scrollTop: scroll.scrollTop, zoom: ratio * 100 })
    const line = layout.lines.find(line => line.target.blockId === model.value.blocks[0].id)
    if (!line?.glyphs.length) return undefined
    const glyph = line.glyphs[0]
    return { x: bounds.left + offset.x + (glyph.x + glyph.width / 4) * ratio, y: bounds.top + offset.y + (line.y + line.height / 2) * ratio }
  },
  snapshot: () => api.value.getSnapshot(),
  zoom: () => api.value.getZoomRatio(),
  selection: () => api.value.getInputState()?.location,
  inputGeneration: () => api.value.getInputState()?.generation,
  history: () => ({ undo: studio.editor.history.units[api.value.id]?.undo.length ?? 0, redo: studio.editor.history.units[api.value.id]?.redo.length ?? 0, dirty: studio.editor.history.isDirty(api.value.id), revision: api.value.getModelRevision() }),
  appearance: async (flavor, layout, isDark = false) => {
    const saved = api.value.getSnapshot(); saved.documentStyle.documentFlavor = flavor
    const previousStudio = studio
    for (const subscription of subscriptions) subscription.dispose(); subscriptions = []
    studio = new OfficeStudio({ document: saved, currentUserId: 'reader' }); studio.createDocument(source('zoom-b'), false); studio.activateDocument(saved.id)
    api.value = new FDocument(studio, saved.id); model.value = api.value.getModel(); variant.value = layout; dark.value = isDark; studio.toggleDarkMode(isDark); observe()
    await nextTick(); previousStudio.dispose()
  },
  switchUnit: id => { studio.activateDocument(id); api.value = new FDocument(studio, id); model.value = api.value.getModel(); observe() },
  saveReopen: async () => { const saved = api.value.save(); for (const subscription of subscriptions) subscription.dispose(); subscriptions = []; const previousStudio = studio; studio = new OfficeStudio({ document: saved, currentUserId: 'reader' }); studio.toggleDarkMode(dark.value); studio.activateDocument(saved.id); api.value = new FDocument(studio, saved.id); model.value = api.value.getModel(); observe(); await nextTick(); previousStudio.dispose(); return saved },
  setZoom: ratio => api.value.setZoomRatio(ratio),
  setDark: value => { dark.value = value; studio.toggleDarkMode(value) },
  notices: () => [...notices],
  lockZoom: () => { cancel = studio.acquireCommandLock(['doc.operation.set-zoom-ratio'], { id: 'zoom-entry', message: 'Zoom locked' }, { unitId: api.value.id }) },
  denyZoom: () => { cancel = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'doc.operation.set-zoom-ratio') event.cancel = true }) },
  permitZoom: () => { cancel?.dispose(); cancel = undefined },
  denyEdit: () => { api.value.setPermissionRules([{ id: 'zoom-edit-lock', scope: 'document', action: 'edit', effect: 'deny', userIds: ['reader'] }]) },
}
const app = createApp({ render: () => h(ConfigProvider, { theme: { algorithm: dark.value ? theme.darkAlgorithm : theme.defaultAlgorithm } },
  () => h(DocumentWorkbench, { ref: workbench, modelValue: model.value, documentApi: api.value, ribbonVariant: variant.value,
    'onUpdate:modelValue': value => { model.value = value }, onUndo: () => api.value.undo(), onRedo: () => api.value.redo(), onNotify: value => notices.push(value) })) })
app.use(createDocsFixtureI18n()).mount('#app')
window.addEventListener('pagehide', () => { cancel?.dispose(); for (const subscription of subscriptions) subscription.dispose(); app.unmount(); studio.dispose() }, { once: true })
</script></body></html>`

let server, browser, page, baseURL, errors
beforeAll(async () => {
  server = await createServer({ configFile: false, cacheDir: 'node_modules/.vite-docs/' + fixturePath.slice(1), root: process.cwd(), plugins: [vue(), {
    name: 'document-zoom-browser-fixture',
    configureServer(vite) { vite.middlewares.use(fixturePath, async (_request, response, next) => { try {
      response.setHeader('Content-Type', 'text/html; charset=utf-8'); response.end(await vite.transformIndexHtml(fixturePath, fixture))
    } catch (error) { next(error) } }) },
  }], server: { host: '127.0.0.1', port: 0, hmr: false }, appType: 'custom', logLevel: 'error' })
  await server.listen()
  const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('Vite did not allocate a fixture port')
  baseURL = 'http://127.0.0.1:' + address.port + fixturePath
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => {
  errors = []; page = await browser.newPage({ viewport: { width: 1440, height: 900 } })
  page.on('pageerror', error => errors.push(error.message))
  // Allow cold module compilation, but keep readiness separate from interaction assertions.
  await page.goto(baseURL, { waitUntil: 'commit' }); await page.locator('.document-statusbar').waitFor({ timeout: 90_000 })
}, 120_000)
afterEach(async () => { await page?.close() })

for (const flavor of [1, 2]) for (const variant of ['classic', 'grid']) test('real Ribbon and Footer persist source zoom in flavor ' + flavor + ' / ' + variant, async () => {
  await page.evaluate(([flavor, variant]) => window.documentZoomFixture.appearance(flavor, variant), [flavor, variant])
  await page.getByRole('tab', { name: /^视\s*图$/ }).click()
  const control = page.locator('[data-ribbon-item="doc-zoom"]:visible .ant-select')
  await expect(control).toContainText('80%')
  const before = await page.evaluate(() => window.documentZoomFixture.history())
  await control.click(); await page.locator('.ant-select-dropdown:visible').getByText('130%', { exact: true }).last().click()
  await expect(page.getByRole('textbox', { name: '文档缩放', exact: true })).toHaveValue('130%')
  assert.equal((await page.evaluate(() => window.documentZoomFixture.snapshot())).settings.zoomRatio, 1.3)
  assert.deepEqual(await page.evaluate(() => window.documentZoomFixture.history()), before)
  await page.getByRole('button', { name: /^放\s*大$/ }).click()
  assert.equal((await page.evaluate(() => window.documentZoomFixture.snapshot())).settings.zoomRatio, 1.4)
  await page.evaluate(() => window.documentZoomFixture.saveReopen())
  await expect(page.getByRole('textbox', { name: '文档缩放', exact: true })).toHaveValue('140%')
  assert.equal((await page.evaluate(() => window.documentZoomFixture.snapshot())).settings.kept, 'setting')
  assert.deepEqual(errors, [])
})

test('footer slider applies bounded keyboard steps without adding content history', async () => {
  await page.evaluate(() => window.documentZoomFixture.setZoom(0.96))
  const history = await page.evaluate(() => window.documentZoomFixture.history())
  const slider = page.locator('.document-statusbar').getByRole('slider', { name: '缩放比例' })
  for (const [key, value] of [['ArrowUp', '106'], ['PageUp', '206'], ['End', '400'], ['PageDown', '300'], ['Home', '10']]) {
    await slider.press(key)
    await expect(slider).toHaveAttribute('aria-valuenow', value)
  }
  assert.deepEqual(await page.evaluate(() => window.documentZoomFixture.history()), history)
})

test('a lock or unit switch discards an unfinished percent entry', async () => {
  const input = page.getByRole('textbox', { name: '文档缩放', exact: true })
  await input.fill('114%')
  await page.evaluate(() => window.documentZoomFixture.lockZoom())
  await expect(input).toBeDisabled()
  await expect(input).toHaveValue('80%')
  await page.evaluate(() => window.documentZoomFixture.permitZoom())
  await input.fill('175%')
  await page.evaluate(() => window.documentZoomFixture.switchUnit('zoom-b'))
  await expect(input).toHaveValue('200%')
  await input.press('Tab')
  assert.equal(await page.evaluate(() => window.documentZoomFixture.zoom()), 2)
  await page.evaluate(() => window.documentZoomFixture.switchUnit('zoom-a'))
  assert.equal(await page.evaluate(() => window.documentZoomFixture.zoom()), 0.8)
})

test('unit switching restores each document zoom and API events update both real controls', async () => {
  await page.evaluate(() => window.documentZoomFixture.setZoom(1.7))
  await expect(page.getByRole('textbox', { name: '文档缩放', exact: true })).toHaveValue('170%')
  await page.evaluate(() => window.documentZoomFixture.switchUnit('zoom-b'))
  await expect(page.getByRole('textbox', { name: '文档缩放', exact: true })).toHaveValue('200%')
  await page.evaluate(() => window.documentZoomFixture.switchUnit('zoom-a'))
  await expect(page.getByRole('textbox', { name: '文档缩放', exact: true })).toHaveValue('170%')
  await page.getByRole('tab', { name: /^视\s*图$/ }).click()
  await expect(page.locator('[data-ribbon-item="doc-zoom"]:visible')).toContainText('170%')
  assert.deepEqual(errors, [])
})

test('Canvas consumes each Control wheel zoom step while retaining selection, focus and content history', async () => {
  await page.evaluate(() => window.documentZoomFixture.setZoom(3))
  const zoomValue = page.getByRole('textbox', { name: '文档缩放', exact: true })
  await expect(zoomValue).toHaveValue('300%')
  const bridge = page.locator('.document-input-bridge textarea, textarea.document-input-bridge')
  await bridge.press('Control+A')
  const selection = await page.evaluate(() => window.documentZoomFixture.selection())
  assert.equal(selection?.kind, 'body')
  assert.notEqual(selection.selection.anchor.offset, selection.selection.focus.offset)
  const history = await page.evaluate(() => window.documentZoomFixture.history())
  const steps = await page.locator('.document-scroll').evaluate(element => {
    return [
      { ctrlKey: true, deltaY: -80 },
      { deltaY: -1 },
      { metaKey: true, deltaX: 4, deltaY: 1 },
      { ctrlKey: true, deltaY: 1, deltaMode: 1 },
      { ctrlKey: true, altKey: true, deltaY: 1, deltaMode: 2 },
    ].map(init => {
      const event = new WheelEvent('wheel', { ...init, bubbles: true, cancelable: true })
      const consumed = !element.dispatchEvent(event)
      return [consumed, window.documentZoomFixture.zoom()]
    })
  })
  assert.deepEqual(steps, [[true, 3.14], [false, 3.14], [true, 3.11], [true, 2.98], [true, 2.84]])
  await expect(zoomValue).toHaveValue('284%')
  await expect(bridge).toBeFocused()
  assert.deepEqual(await page.evaluate(() => window.documentZoomFixture.selection()), selection)
  assert.deepEqual(await page.evaluate(() => window.documentZoomFixture.history()), history)
  assert.deepEqual(errors, [])
})

test('plain Canvas wheel input keeps native document scrolling', async () => {
  await page.evaluate(() => window.documentZoomFixture.setZoom(3))
  const viewport = page.locator('.document-scroll')
  await expect.poll(() => viewport.evaluate(element => element.scrollHeight - element.clientHeight)).toBeGreaterThan(180)
  await viewport.evaluate(element => { element.scrollTop = 0 })
  await viewport.hover({ position: { x: 40, y: 60 } })
  await page.mouse.wheel(0, 180)
  await expect.poll(() => viewport.evaluate(element => element.scrollTop)).toBeGreaterThan(0)
  assert.equal(await page.evaluate(() => window.documentZoomFixture.zoom()), 3)
  assert.deepEqual(errors, [])
})

test('Control wheel over the Ant input bridge reaches document zoom without changing its content', async () => {
  await page.evaluate(() => window.documentZoomFixture.setZoom(1))
  const bridge = page.locator('.document-input-bridge textarea, textarea.document-input-bridge')
  await bridge.focus()
  const before = await page.evaluate(() => ({ selection: window.documentZoomFixture.selection(), history: window.documentZoomFixture.history() }))
  const consumed = await bridge.evaluate(element => !element.dispatchEvent(new WheelEvent('wheel', {
    ctrlKey: true, deltaY: -80, bubbles: true, cancelable: true,
  })))
  assert.equal(consumed, true)
  await expect(page.getByRole('textbox', { name: '文档缩放', exact: true })).toHaveValue('114%')
  await expect(bridge).toBeFocused()
  assert.deepEqual(await page.evaluate(() => ({ selection: window.documentZoomFixture.selection(), history: window.documentZoomFixture.history() })), before)
  assert.deepEqual(errors, [])
})

test('a range selection stays idle and repeated unchanged scroll notifications do not redraw the Canvas', async () => {
  const bridge = page.locator('.document-input-bridge textarea, textarea.document-input-bridge')
  await bridge.press('Control+A')
  const selection = await page.evaluate(() => window.documentZoomFixture.selection())
  assert.notEqual(selection.selection.anchor.offset, selection.selection.focus.offset)
  const draws = await page.locator('.document-canvas-viewport').evaluate(async element => {
    await document.fonts.ready
    // Let the settled selection/layout draw before observing an idle interval.
    await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))
    let count = 0
    const rendered = () => count++
    element.addEventListener('office-canvas-rendered', rendered)
    const scroll = element.querySelector('.document-scroll')
    for (let index = 0; index < 10; index++) scroll.dispatchEvent(new Event('scroll'))
    await new Promise(resolve => setTimeout(resolve, 1150))
    element.removeEventListener('office-canvas-rendered', rendered)
    return count
  })
  assert.equal(draws, 0)
  assert.deepEqual(await page.evaluate(() => window.documentZoomFixture.selection()), selection)
  assert.deepEqual(errors, [])
})

test('dragging repeatedly within the same glyph does not republish the input session', async () => {
  const viewport = page.locator('.document-scroll')
  await page.locator('.document-input-bridge textarea, textarea.document-input-bridge').press('Control+A')
  await page.waitForFunction(() => window.documentZoomFixture.glyphPoint())
  const point = await page.evaluate(() => window.documentZoomFixture.glyphPoint())
  await page.mouse.move(point.x, point.y)
  await page.mouse.down()
  const before = await page.evaluate(() => ({ selection: window.documentZoomFixture.selection(), generation: window.documentZoomFixture.inputGeneration() }))
  assert.equal(before.selection.kind, 'body')
  assert.deepEqual(before.selection.selection.anchor, before.selection.selection.focus)
  await viewport.evaluate((element, point) => {
    for (let index = 0; index < 20; index++) element.dispatchEvent(new PointerEvent('pointermove', {
      pointerId: 1, pointerType: 'mouse', buttons: 1, clientX: point.x, clientY: point.y, bubbles: true,
    }))
  }, point)
  assert.deepEqual(await page.evaluate(() => ({ selection: window.documentZoomFixture.selection(), generation: window.documentZoomFixture.inputGeneration() })), before)
  await page.mouse.up()
  assert.deepEqual(errors, [])
})

test('canceled zoom retains real source ratio and read-only zoom stays available', async () => {
  const original = await page.evaluate(() => window.documentZoomFixture.snapshot())
  await page.evaluate(() => window.documentZoomFixture.denyZoom())
  await page.getByRole('button', { name: /^放\s*大$/ }).click()
  assert.deepEqual(await page.evaluate(() => window.documentZoomFixture.snapshot()), original)
  assert.equal((await page.evaluate(() => window.documentZoomFixture.notices())).length, 0)
  await page.evaluate(() => { window.documentZoomFixture.permitZoom(); window.documentZoomFixture.denyEdit() })
  const lockedHistory = await page.evaluate(() => window.documentZoomFixture.history())
  await page.getByRole('button', { name: /^放\s*大$/ }).click()
  await expect(page.getByRole('textbox', { name: '文档缩放', exact: true })).toHaveValue('90%')
  assert.deepEqual(await page.evaluate(() => window.documentZoomFixture.history()), lockedHistory)
  assert.deepEqual(errors, [])
})

test('Footer and its Ant zoom controls follow the shared theme while view settings stay intact', async () => {
  const footer = page.locator('.document-statusbar')
  const light = await footer.evaluate(element => getComputedStyle(element).backgroundColor)
  const original = await page.evaluate(() => window.documentZoomFixture.snapshot())
  await page.evaluate(() => window.documentZoomFixture.setDark(true))
  await expect.poll(() => footer.evaluate(element => getComputedStyle(element).backgroundColor)).not.toBe(light)
  await expect(page.getByRole('button', { name: /^放\s*大$/ })).toBeEnabled()
  assert.deepEqual(await page.evaluate(() => window.documentZoomFixture.snapshot()), original)
  assert.deepEqual(errors, [])
})
