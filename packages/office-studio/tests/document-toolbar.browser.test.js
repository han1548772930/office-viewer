import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

const fixturePath = '/__document-toolbar-test__'
const fixture = `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><title>Docs toolbar interaction fixture</title><style>body{margin:0}#app{height:100vh;min-width:0}</style></head><body><div id="app"></div><script type="module">
import 'antdv-next/dist/reset.css'
import 'antdv-next/dist/antd.css'
import { createApp, h, KeepAlive, nextTick, ref, shallowRef } from 'vue'
import { createOfficeI18n as createDocsFixtureI18n } from '/packages/office-studio/src/i18n/office-i18n'
import { Button, ConfigProvider, theme } from 'antdv-next'
import DocumentWorkbench from '/packages/office-studio/src/components/DocumentWorkbench.vue'
import { createBlankDocument } from '/packages/office-studio/src/domain/model'
import { applyNamedParagraphStyle, blocksFromHtml, createParagraph, documentHtml } from '/packages/office-studio/src/features/document/model/document-model'
import { createDocumentContentControl } from '/packages/office-studio/src/features/document/services/content-controls'
import { createTextMeasurer, hitTestChecklist, layoutDocument } from '/packages/office-studio/src/features/document/layout/document-layout'
import { sceneOffset } from '/packages/office-studio/src/features/document/rendering/document-scene'
const initial = createBlankDocument()
initial.id = 'toolbar-doc'; initial.name = '工具栏交互文档'
initial.blocks = [createParagraph('甲乙丙丁')]
if (new URL(location.href).searchParams.get('initialDocument') === 'without-metadata') {
  delete initial.metadata
  initial.page = { ...initial.page, width: 1124, height: 794 }
}
const model = shallowRef(initial)
const workbench = ref()
const dark = ref(false)
const fullscreenTrigger = ref(false)
const history = ref([])
const redo = ref([])
const copy = (value) => JSON.parse(JSON.stringify(value))
const update = (value) => { history.value.push(copy(model.value)); redo.value = []; model.value = value }
window.documentToolbarFixture = {
  ready: () => { const state = workbench.value?.$.setupState; return state?.footerLayoutPublication?.complete === true && state.footerLayoutPublication.source === state.model },
  snapshot: () => copy(model.value),
  pageState: () => {
    const state = workbench.value.$.setupState
    return { paper: state.paperSize, orientation: state.orientation, title: state.documentTitle, page: copy(state.model.page) }
  },
  replaceGeometryDocument: orientation => {
    const next = copy(model.value)
    delete next.metadata
    next.page = { ...next.page, width: 794, height: 1124 }
    if (orientation !== undefined) next.metadata = { documentPageOrientation: orientation }
    model.value = next
  },
  historyDepth: () => history.value.length,
  setDark: value => { dark.value = value },
  showFullscreenTrigger: () => { fullscreenTrigger.value = true },
  mountOwnerDocument: async () => {
    document.querySelector('#app').style.display = 'none'
    const frame = document.createElement('iframe')
    frame.id = 'fixture-owner-document'
    frame.allow = 'fullscreen'
    frame.style.cssText = 'display:block;width:100vw;height:100vh;border:0'
    document.body.append(frame)
    const hostDocument = frame.contentDocument
    hostDocument.body.style.margin = '0'
    for (const stylesheet of document.head.querySelectorAll('style,link[rel="stylesheet"]')) hostDocument.head.append(stylesheet.cloneNode(true))
    const mount = hostDocument.createElement('div')
    mount.id = 'fixture-owner-document-host'
    mount.style.height = '100vh'
    hostDocument.body.append(mount)
    const events = []
    const subscriptions = { page: new Set(), frame: new Set() }
    for (const [name, target] of [['page', document], ['frame', hostDocument]]) {
      const add = target.addEventListener.bind(target)
      const remove = target.removeEventListener.bind(target)
      const exit = target.exitFullscreen.bind(target)
      target.addEventListener = (type, listener, options) => {
        if (type === 'fullscreenchange') { events.push({ action: 'add', host: name }); subscriptions[name].add(listener) }
        add(type, listener, options)
      }
      target.removeEventListener = (type, listener, options) => {
        if (type === 'fullscreenchange') { events.push({ action: 'remove', host: name }); subscriptions[name].delete(listener) }
        remove(type, listener, options)
      }
      target.exitFullscreen = () => { events.push({ action: 'exit', host: name }); return exit() }
    }
    const active = ref(true)
    const hostedWorkbench = ref()
    const application = createApp({ render: () => h(ConfigProvider, { theme: { algorithm: dark.value ? theme.darkAlgorithm : theme.defaultAlgorithm } },
      () => h(KeepAlive, null, { default: () => active.value ? h(DocumentWorkbench, {
        ref: hostedWorkbench,
        modelValue: model.value, canUndo: !!history.value.length, canRedo: !!redo.value.length,
        'onUpdate:modelValue': update,
        onUndo: () => { if (history.value.length) { redo.value.push(copy(model.value)); model.value = history.value.pop() } },
        onRedo: () => { if (redo.value.length) { history.value.push(copy(model.value)); model.value = redo.value.pop() } },
      }) : null })) })
    window.documentToolbarOwnerFixture = {
      events: () => [...events],
      subscriptions: () => ({ page: subscriptions.page.size, frame: subscriptions.frame.size }),
      deactivateWhileMounted: () => { for (const hook of hostedWorkbench.value.$.da) hook() },
      setActive: async value => { active.value = value; await nextTick() },
      adoptRootIntoPage: () => { frame.style.display = 'none'; document.body.append(hostedWorkbench.value.$el) },
      moveHostIntoPage: () => { frame.style.display = 'none'; document.body.append(mount) },
      unmount: () => application.unmount(),
    }
    application.use(createDocsFixtureI18n()).mount(mount)
    await nextTick()
  },
  queueZoomAndReplaceDocument: () => {
    const state = workbench.value.$.setupState
    state.onRibbonExecute('doc.operation.set-zoom', 130)
    window.documentToolbarFixture.replaceDocument()
    return state.zoom
  },
  setEditPermission: (scope, effect) => {
    const next = copy(model.value)
    next.permissionRules = [{ id: 'page-settings-edit', scope, action: 'edit', effect, userIds: [],
      ...(scope === 'paragraph' ? { targetId: next.blocks[0].id } : {}) }]
    model.value = next
  },
  submitPageSetup: page => workbench.value.$.setupState.applyPageSetup(page),
  replaceDocument: () => {
    const next = createBlankDocument()
    next.id = 'toolbar-other-doc'; next.name = '新文档'
    next.page = { width: 1000, height: 1200, marginTop: 40, marginRight: 50, marginBottom: 60, marginLeft: 70 }
    next.blocks = [createParagraph('新文档内容')]
    model.value = next; history.value = []; redo.value = []
  },
  namedStyleFixture: () => {
    const next = copy(model.value)
    next.blocks = [createParagraph('Title text'), createParagraph('Heading text')]
    applyNamedParagraphStyle(next.blocks[0], 'title')
    applyNamedParagraphStyle(next.blocks[1], 'heading2')
    model.value = next
  },
  paragraphFixture: () => {
    const next = copy(model.value)
    next.blocks = [createParagraph('First paragraph'), createParagraph('Second paragraph')]
    next.blocks[0].style = { ...next.blocks[0].style, align: 'right', lineHeight: 2, indentFirstLine: 20, spaceBefore: 6, spaceAfter: 12 }
    next.blocks[1].style = { ...next.blocks[1].style, align: 'center', lineHeight: 1, indentFirstLine: 80, spaceBefore: 36, spaceAfter: 0 }
    model.value = next
  },
  wordWrapFixture: () => {
    const next = copy(model.value)
    next.blocks = [createParagraph('First paragraph'), createParagraph('Second paragraph')]
    next.blocks[0].style.wordWrap = true
    delete next.blocks[1].style.wordWrap
    next.blocks[0].style.indentFirstLine = 18
    model.value = next
  },
  tablePageFixture: (kind) => {
    const next = copy(model.value)
    next.page = { width: 900, height: 600, marginTop: 60, marginBottom: 60, marginLeft: 60, marginRight: 40 }
    next.sectionSetup = { columnCount: kind === 'columns' ? 2 : 1, columnGap: 20 }
    const target = createParagraph('Table target')
    next.blocks = kind === 'continuous' ? [createParagraph('Previous section'),
      { ...createParagraph(), id: 'table-continuous', type: 'sectionBreak', sectionBreak: { type: 'continuous', setup: { marginLeft: 120, marginRight: 120, columnCount: 2, columnGap: 20 } } }, target] : [target]
    model.value = next
  },
  lockNamedStyleTail: () => {
    const next = copy(model.value)
    createDocumentContentControl(next, { id: 'locked-tail', type: 'text', blockId: next.blocks[0].id, startOffset: 2, endOffset: 4, lock: 'contentLocked' })
    model.value = next
  },
  reopenSnapshot: () => { model.value = JSON.parse(JSON.stringify(model.value)) },
  painterFixture: () => { const next = copy(model.value); next.blocks = [createParagraph('source', { bold: true }), createParagraph('target word')]; model.value = next },
  paragraphPoint: (index) => {
    const scroll = document.querySelector('.document-scroll'), bounds = scroll.getBoundingClientRect()
    const layout = workbench.value.$refs.canvasRef.getLayout()
    const offset = sceneOffset(layout, { width: scroll.clientWidth, height: scroll.clientHeight, scrollLeft: scroll.scrollLeft, scrollTop: scroll.scrollTop, zoom: 100 })
    const line = layout.lines.find(line => line.target.blockId === model.value.blocks[index].id)
    const glyph = line.glyphs.find(glyph => glyph.width > 0)
    return { height: line.height, x: bounds.left + offset.x + (glyph ? glyph.x + glyph.width / 2 : line.x + 3), y: bounds.top + offset.y + line.y + line.height / 2 }
  },
  heading: () => { const next = copy(model.value); next.blocks[0].type = 'heading'; next.blocks[0].level = 1; model.value = next },
  checklistPosition: (blockId) => {
    const scroll = document.querySelector('.document-scroll')
    const bounds = scroll.getBoundingClientRect()
    const layout = workbench.value.$refs.canvasRef.getLayout()
    const offset = sceneOffset(layout, { width: scroll.clientWidth, height: scroll.clientHeight, scrollLeft: scroll.scrollLeft, scrollTop: scroll.scrollTop, zoom: 100 })
    const line = layout.lines.find((item) => item.checklist?.blockId === blockId)
    const x = line.x - 15
    const y = line.y + line.height / 2
    return { x: bounds.left + offset.x + x, y: bounds.top + offset.y + y, hit: hitTestChecklist(layout, x, y), line, bounds: { left: bounds.left, top: bounds.top }, offset }
  },
  checklistHtmlRoundtrip: () => blocksFromHtml(documentHtml(model.value)).map((block) => ({ type: block.type, checked: block.checklist?.checked, listId: block.checklist?.listId, text: block.runs.map((run) => run.text).join('') })),
  verticalAlignHtmlRoundtrip: () => {
    const source = createParagraph()
    source.runs = [
      { ...source.runs[0], id: 'formula-h', text: 'H', verticalAlign: 'baseline' },
      { ...source.runs[0], id: 'formula-two', text: '2', verticalAlign: 'subscript' },
      { ...source.runs[0], id: 'formula-o', text: 'O', verticalAlign: 'superscript' },
    ]
    const html = documentHtml({ ...initial, blocks: [source] })
    return { html, runs: blocksFromHtml(html)[0].runs.map((run) => [run.text, run.verticalAlign]) }
  },
}
createApp({ render: () => h(ConfigProvider, { theme: { algorithm: dark.value ? theme.darkAlgorithm : theme.defaultAlgorithm } },
  () => [h(DocumentWorkbench, {
  ref: workbench,
  modelValue: model.value, canUndo: !!history.value.length, canRedo: !!redo.value.length,
  'onUpdate:modelValue': update,
  onUndo: () => { if (history.value.length) { redo.value.push(copy(model.value)); model.value = history.value.pop() } },
  onRedo: () => { if (redo.value.length) { history.value.push(copy(model.value)); model.value = redo.value.pop() } },
  }), fullscreenTrigger.value && h(Button, {
    id: 'fixture-enter-page-fullscreen',
    style: { position: 'fixed', right: '16px', bottom: '48px', zIndex: 10000 },
    onClick: () => document.documentElement.requestFullscreen(),
  }, () => '进入页面全屏')]) }).use(createDocsFixtureI18n()).mount('#app')
</script></body></html>`

let server
let browser
let page
let baseURL
let errors
beforeAll(async () => {
  server = await createServer({ configFile: false, cacheDir: 'node_modules/.vite-docs/' + fixturePath.slice(1), root: process.cwd(), plugins: [vue(), {
    name: 'document-toolbar-interaction-fixture',
    configureServer(vite) {
      vite.middlewares.use(fixturePath, async (_req, res, next) => {
        try { res.setHeader('Content-Type', 'text/html; charset=utf-8'); res.end(await vite.transformIndexHtml(fixturePath, fixture)) } catch (error) { next(error) }
      })
    },
  }], server: { host: '127.0.0.1', port: 0, hmr: false, watch: null }, logLevel: 'error' })
  await server.listen()
  const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('Vite did not allocate an HTTP port')
  baseURL = `http://127.0.0.1:${address.port}${fixturePath}`
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => {
  errors = []
  const diagnostics = []
  page = await browser.newPage({ viewport: { width: 1440, height: 900 } })
  page.on('pageerror', (error) => errors.push(error.message))
  page.on('console', (message) => { if (message.type() === 'error') diagnostics.push(`console: ${message.text()}`) })
  page.on('requestfailed', (request) => diagnostics.push(`request: ${request.url()} ${request.failure()?.errorText ?? ''}`))
  page.on('response', (response) => { if (response.status() >= 400) diagnostics.push(`HTTP ${response.status()}: ${response.url()}`) })
  // Module compilation on the first Vite request is setup, not a UI latency benchmark.
  await page.goto(baseURL, { waitUntil: 'commit' })
  try {
    await expect(page.getByRole('region', { name: '文档画布编辑区', exact: true })).toBeVisible({ timeout: 90_000 })
  } catch (cause) {
    const overlay = await page.evaluate(() => document.querySelector('vite-error-overlay')?.shadowRoot?.textContent ?? document.body.innerText)
    throw new Error(`Docs fixture failed to mount.\n${[...errors, ...diagnostics, overlay].join('\n').slice(0, 8000)}`, { cause })
  }
}, 120_000)
afterEach(async () => { await page?.close() })

test('a document without optional metadata mounts, follows geometry on same-document updates and preserves explicit orientation', async () => {
  await page.goto(baseURL + '?initialDocument=without-metadata', { waitUntil: 'commit' })
  await expect(page.getByRole('region', { name: '文档画布编辑区', exact: true })).toBeVisible()
  await expect(page.locator('.document-statusbar')).toBeVisible()
  const initial = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  assert.equal(Object.hasOwn(initial, 'metadata'), false)
  assert.deepEqual(await page.evaluate(() => window.documentToolbarFixture.pageState()), {
    paper: 'A4', orientation: 'landscape', title: initial.name, page: initial.page,
  })
  await page.evaluate(() => window.documentToolbarFixture.replaceGeometryDocument())
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.pageState().orientation)).toBe('portrait')
  assert.equal(Object.hasOwn(await page.evaluate(() => window.documentToolbarFixture.snapshot()), 'metadata'), false)
  await page.evaluate(() => window.documentToolbarFixture.replaceGeometryDocument('landscape'))
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.pageState().orientation)).toBe('landscape')
  assert.equal(await page.evaluate(() => window.documentToolbarFixture.historyDepth()), 0)
  assert.deepEqual(errors, [])
})

test('page setup from a document without metadata preserves editing, undo and redo after initialization', async () => {
  await page.goto(baseURL + '?initialDocument=without-metadata')
  await expect(page.getByRole('region', { name: '文档画布编辑区', exact: true })).toBeVisible()
  const before = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  await page.getByRole('tab', { name: /^视\s*图$/ }).click()
  await page.getByRole('button', { name: '页面设置', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '页面设置', exact: true })
  await dialog.getByRole('spinbutton', { name: '纸张宽度', exact: true }).fill('1200')
  await dialog.getByRole('button', { name: /应\s*用/ }).click()
  await expect(dialog).toBeHidden()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().page.width)).toBe(1200)
  const after = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  assert.equal(after.metadata.documentPageOrientation, 'landscape')
  assert.deepEqual(after.blocks, before.blocks)
  assert.equal(await page.evaluate(() => window.documentToolbarFixture.historyDepth()), 1)
  await page.getByRole('tab', { name: /^开\s*始$/ }).click()
  await page.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot())).toEqual(before)
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.pageState().orientation)).toBe('landscape')
  await page.getByRole('button', { name: /^重\s*做$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot())).toEqual(after)
  assert.deepEqual(errors, [])
})

test('Docs composes a classic Ribbon and a single footer without duplicating the application header', async () => {
  assert.equal(await page.locator('.document-header').count(), 0)
  assert.equal(await page.locator('.document-statusbar').count(), 1)
  assert.equal(await page.locator('.workbench-ribbon-tabs').evaluate((element) => element.getBoundingClientRect().height), 36)
  assert.equal(await page.locator('.workbench-ribbon-toolbar').evaluate((element) => element.getBoundingClientRect().height), 40)
  assert.equal(await page.locator('.document-statusbar').evaluate((element) => element.getBoundingClientRect().height), 36)
  assert.equal(await page.locator('.document-outline').count(), 0)
  await expect(page.locator('.document-statusbar')).toContainText('无未保存更改')
  assert.deepEqual(errors, [])
})

test('the table Ribbon operation opens the size dialog and retains an undoable table after snapshot reopening', async () => {
  const before = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  const bridge = page.getByLabel('文档文字输入', { exact: true })
  await bridge.focus(); await bridge.press('Control+End')
  await page.getByRole('tab', { name: /^插\s*入$/ }).click()
  await page.locator('[data-ribbon-item="doc-table"]:visible button').click()
  await page.locator('[data-document-table-picker]:visible').getByRole('button', { name: '扩展插入选项', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '插入表格', exact: true })
  await expect(dialog.getByLabel('行数', { exact: true })).toHaveValue('3')
  await expect(dialog.getByLabel('列数', { exact: true })).toHaveValue('5')
  for (const label of ['行数', '列数']) await expect(dialog.getByLabel(label, { exact: true })).toHaveAttribute('aria-valuemax', '20')
  await expect(dialog.getByRole('switch', { name: '指定表格宽度' })).toHaveCount(0)
  const extended = dialog.getByRole('switch', { name: '扩展插入选项' })
  await extended.click()
  await expect(dialog.getByLabel('行数', { exact: true })).toHaveAttribute('aria-valuemax', '10000')
  await extended.click()
  await dialog.getByLabel('行数', { exact: true }).fill('4')
  await dialog.getByLabel('列数', { exact: true }).fill('7')
  await dialog.getByRole('button', { name: /^插\s*入$/ }).click()
  await expect(dialog).toBeHidden()
  const tables = () => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks.filter(block => block.type === 'table').map(block => [block.metadata.table.rows.length, block.metadata.table.rows[0].cells.length]))
  await expect.poll(tables).toEqual([[4, 7]])
  const expectedWidth = before.page.width - before.page.marginLeft - before.page.marginRight
  const insertedWidth = await page.evaluate(() => window.documentToolbarFixture.snapshot().blocks.find(block => block.type === 'table').metadata.table)
  assert.ok(Math.abs(insertedWidth.style.width - expectedWidth) < 0.001)
  assert.ok(insertedWidth.columnWidths.every(width => Math.abs(width - expectedWidth / 7) < 0.001))
  assert.equal(await page.evaluate(() => window.documentToolbarFixture.snapshot().blocks.flatMap(block => block.runs).map(run => run.text).join('')), '甲乙丙丁')
  await page.getByRole('tab', { name: /^开\s*始$/ }).click()
  await page.locator('[data-ribbon-item="doc-undo"]:visible button').click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot())).toEqual(before)
  await page.locator('[data-ribbon-item="doc-redo"]:visible button').click()
  await expect.poll(tables).toEqual([[4, 7]])
  await page.evaluate(() => window.documentToolbarFixture.reopenSnapshot())
  await expect.poll(tables).toEqual([[4, 7]])
  assert.deepEqual(errors, [])
})

test.each([['columns', false, 390], ['continuous', false, 320], ['continuous', true, 640]])('table insertion uses the active section column in %s sections and respects explicit width %s', async (kind, specifyWidth, expectedWidth) => {
  await page.evaluate(value => window.documentToolbarFixture.tablePageFixture(value), kind)
  const bridge = page.getByLabel('文档文字输入', { exact: true })
  await bridge.focus(); await bridge.press('Control+End')
  await page.getByRole('tab', { name: /^插\s*入$/ }).click()
  await page.locator('[data-ribbon-item="doc-table"]:visible button').click()
  await page.locator('[data-document-table-picker]:visible').getByRole('button', { name: '扩展插入选项', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '插入表格', exact: true })
  if (specifyWidth) {
    await dialog.getByRole('switch', { name: '扩展插入选项' }).click()
    await dialog.getByRole('switch', { name: '指定表格宽度', exact: true }).click()
    await dialog.getByLabel('表格宽度（px）', { exact: true }).fill('640')
  }
  await dialog.getByRole('button', { name: /^插\s*入$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks.filter(block => block.type === 'table').length)).toBe(1)
  const table = await page.evaluate(() => window.documentToolbarFixture.snapshot().blocks.find(block => block.type === 'table').metadata.table)
  assert.ok(Math.abs(table.style.width - expectedWidth) < 0.001)
  assert.ok(table.columnWidths.every(width => Math.abs(width - expectedWidth / 5) < 0.001))
  assert.deepEqual(errors, [])
})

test('Docs once painter applies on pointer release, retains target text and undoes as one edit', async () => {
  await page.evaluate(() => window.documentToolbarFixture.painterFixture())
  const clickParagraph = async index => { await page.waitForFunction(() => window.documentToolbarFixture.ready()); const p = await page.evaluate(i => window.documentToolbarFixture.paragraphPoint(i), index); await page.mouse.click(p.x, p.y) }
  await clickParagraph(0)
  const brush = page.getByRole('button', { name: '格式刷', exact: true })
  await brush.click(); await expect(brush).toHaveAttribute('aria-pressed', 'true')
  await clickParagraph(1); await expect(brush).toHaveAttribute('aria-pressed', 'false')
  const target = () => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[1].runs.map(run => [run.text, run.bold]))
  await expect.poll(target).toEqual([['target', true], [' word', false]])
  await page.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(target).toEqual([['target word', false]])
})

test('font selection preserves the logical Canvas range and uses the external document history', async () => {
  const originalFont = await page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[0].runs[0].fontFamily)
  const bridge = page.getByLabel('文档文字输入', { exact: true })
  await bridge.focus()
  await bridge.press('Control+A')
  const font = page.getByRole('combobox', { name: /^字\s*体$/ })
  await font.fill('georg'); await font.press('Enter')
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[0].runs[0].fontFamily)).toBe('Georgia')
  await expect(page.locator('.document-statusbar')).toContainText('未保存更改')
  await page.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[0].runs[0].fontFamily)).toBe(originalFont)
  await page.getByRole('button', { name: /^重\s*做$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[0].runs[0].fontFamily)).toBe('Georgia')
  assert.deepEqual(errors, [])
})

test('typing a size keeps the Canvas range, cancels on blur or Escape, and commits one undo step on Enter', async () => {
  const bridge = page.getByLabel('文档文字输入', { exact: true })
  await bridge.focus(); await bridge.press('Control+A')
  const size = page.getByRole('combobox', { name: /^字\s*号$/ })
  const current = () => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[0].runs[0].fontSize)
  const undo = page.getByRole('button', { name: /^撤\s*销$/ })
  await size.fill('24'); await expect(undo).toBeDisabled()
  await size.press('Escape'); await expect(size).toHaveValue('11')
  await size.fill('37'); await size.blur(); await expect(size).toHaveValue('11'); await expect(undo).toBeDisabled()
  await size.fill('13.5'); await size.press('Enter'); await expect.poll(current).toBe(13.5)
  await undo.click(); await expect.poll(current).toBe(11); await expect(undo).toBeDisabled()
})

test('subscript and superscript retain the selection, toggle to baseline, and replay through undo and redo', async () => {
  const bridge = page.getByLabel('文档文字输入', { exact: true })
  await bridge.focus()
  await bridge.press('Control+A')

  const subscript = page.getByRole('button', { name: /^下\s*标$/ })
  const superscript = page.getByRole('button', { name: /^上\s*标$/ })
  await subscript.click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[0].runs.every(run => run.verticalAlign === 'subscript'))).toBe(true)
  await expect(subscript).toHaveAttribute('aria-pressed', 'true')

  await superscript.click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[0].runs.every(run => run.verticalAlign === 'superscript'))).toBe(true)
  await expect(superscript).toHaveAttribute('aria-pressed', 'true')
  await subscript.click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[0].runs.every(run => run.verticalAlign === 'subscript'))).toBe(true)

  await subscript.click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[0].runs.every(run => run.verticalAlign === undefined))).toBe(true)
  await page.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[0].runs.every(run => run.verticalAlign === 'subscript'))).toBe(true)
  await page.getByRole('button', { name: /^重\s*做$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[0].runs.every(run => run.verticalAlign === undefined))).toBe(true)
  assert.deepEqual(errors, [])
})

test('collapsed caret subscript stays pending until text insertion creates a reversible run', async () => {
  const bridge = page.getByLabel('文档文字输入', { exact: true })
  await bridge.focus()
  await bridge.press('Control+End')
  const before = await page.evaluate(() => window.documentToolbarFixture.snapshot())

  await page.getByRole('button', { name: /^下\s*标$/ }).click()
  assert.deepEqual(await page.evaluate(() => window.documentToolbarFixture.snapshot()), before)

  await bridge.press('2')
  await expect.poll(() => page.evaluate(() => {
    const run = window.documentToolbarFixture.snapshot().blocks[0].runs.find((item) => item.text.includes('2'))
    return run && [run.text, run.verticalAlign]
  })).toEqual(['2', 'subscript'])
  await page.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[0].runs.map((run) => run.text).join(''))).toBe('甲乙丙丁')
  await page.getByRole('button', { name: /^重\s*做$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[0].runs.find((run) => run.text.includes('2')).verticalAlign)).toBe('subscript')
  assert.deepEqual(errors, [])
})

test('HTML serialization and DOM import preserve superscript and subscript semantics', async () => {
  const result = await page.evaluate(() => window.documentToolbarFixture.verticalAlignHtmlRoundtrip())
  assert.match(result.html, /<sub>/)
  assert.match(result.html, /<sup>/)
  assert.deepEqual(result.runs, [['H', undefined], ['2', 'subscript'], ['O', 'superscript']])
  assert.deepEqual(errors, [])
})

for (const backwards of [false, true]) test('paragraph controls and the Ant settings panel preserve mixed settings across a ' + (backwards ? 'backwards' : 'forwards') + ' range', async () => {
  await page.evaluate(() => window.documentToolbarFixture.paragraphFixture())
  const bridge = page.getByLabel('文档文字输入', { exact: true })
  await bridge.focus()
  await bridge.press(backwards ? 'Control+End' : 'Control+Home')
  await bridge.press(backwards ? 'Control+Shift+Home' : 'Control+Shift+End')
  const before = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  // At this viewport the paragraph controls are in the real Ribbon overflow.
  const lineHeight = page.locator('[data-ribbon-item="doc-line-height"]:visible')
  const more = page.locator('.ribbon-more-button:visible, .ribbon-grid-more-button:visible')
  if (!await lineHeight.isVisible()) await more.click()
  await lineHeight.getByRole('button').click()
  const lineSpacing = page.getByRole('menu', { name: '行距', exact: true })
  await expect(lineSpacing.getByRole('menuitem', { name: '行距参数', exact: true })).toBeVisible()
  await expect(lineSpacing.locator('.ant-menu-item-selected')).toHaveCount(0)
  await page.keyboard.press('Escape')
  if (await page.locator('.ribbon-overflow-panel:visible').isVisible()) await more.click()
  await page.locator('[data-ribbon-item="doc-align"]:visible').getByRole('button').click()
  const alignment = page.locator('.ribbon-command-menu:visible .ant-menu-item-selected')
  await expect(alignment).toHaveCount(1)
  await expect(alignment).toContainText('右对齐')
  await page.keyboard.press('Escape')
  await page.waitForFunction(() => window.documentToolbarFixture.ready())
  const point = await page.evaluate(() => window.documentToolbarFixture.paragraphPoint(0))
  await page.mouse.click(point.x, point.y, { button: 'right' })
  await page.locator('.document-context-menu').getByRole('menuitem', { name: '段落设置', exact: true }).click()
  const panel = page.locator('[data-document-paragraph-settings]')
  await expect(panel.getByRole('button', { name: '右对齐', exact: true })).toHaveAttribute('aria-pressed', 'false')
  await expect(panel.getByRole('button', { name: '居中', exact: true })).toHaveAttribute('aria-pressed', 'false')
  await expect(panel.getByRole('spinbutton', { name: '首行缩进 (px)', exact: true })).toHaveValue('')
  await expect(panel.getByRole('spinbutton', { name: '段前 (px)', exact: true })).toHaveValue('')
  await expect(panel.getByRole('spinbutton', { name: '段后 (px)', exact: true })).toHaveValue('')
  assert.deepEqual(await page.evaluate(() => window.documentToolbarFixture.snapshot()), before)
  await panel.getByRole('spinbutton', { name: '段后 (px)', exact: true }).fill('18')
  await panel.getByRole('spinbutton', { name: '段后 (px)', exact: true }).press('Tab')
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks.map(block => block.style.spaceAfter))).toEqual([18, 18])
  const after = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  assert.deepEqual(after.blocks.map(block => [block.id, block.runs]), before.blocks.map(block => [block.id, block.runs]))
  await panel.getByRole('button', { name: '关闭段落设置', exact: true }).click()
  await expect(bridge).toBeFocused()
  await page.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot())).toEqual(before)
  await page.getByRole('button', { name: /^重\s*做$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot())).toEqual(after)
  await page.evaluate(() => window.documentToolbarFixture.reopenSnapshot())
  assert.deepEqual(await page.evaluate(() => window.documentToolbarFixture.snapshot()), after)
})

test('a mixed word-wrap selection enables wrapping on the first click and restores the unset value on undo', async () => {
  await page.evaluate(() => window.documentToolbarFixture.wordWrapFixture())
  await page.waitForFunction(() => window.documentToolbarFixture.ready())
  const bridge = page.getByLabel('文档文字输入', { exact: true })
  await bridge.focus(); await bridge.press('Control+Home'); await bridge.press('Control+Shift+End')
  const before = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  const point = await page.evaluate(() => window.documentToolbarFixture.paragraphPoint(0))
  await page.mouse.click(point.x, point.y, { button: 'right' })
  await page.locator('.document-context-menu').getByRole('menuitem', { name: '段落设置', exact: true }).click()
  const panel = page.locator('[data-document-paragraph-settings]')
  const wrap = panel.getByRole('checkbox', { name: '允许西文在单词中间换行' })
  await expect(wrap).toHaveJSProperty('indeterminate', true)
  assert.equal(await wrap.evaluate(el => el.checked), false)
  await wrap.click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks.map(b => b.style.wordWrap))).toEqual([true, true])
  await panel.getByRole('button', { name: '关闭段落设置' }).click()
  await page.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot())).toEqual(before)
})

test('clearing paragraph indentation sets zero, without changing the next paragraph', async () => {
  await page.evaluate(() => window.documentToolbarFixture.wordWrapFixture())
  await page.waitForFunction(() => window.documentToolbarFixture.ready())
  const before = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  const point = await page.evaluate(() => window.documentToolbarFixture.paragraphPoint(0))
  await page.mouse.click(point.x, point.y, { button: 'right' })
  await page.locator('.document-context-menu').getByRole('menuitem', { name: '段落设置', exact: true }).click()
  const panel = page.locator('[data-document-paragraph-settings]')
  const indent = panel.getByRole('spinbutton', { name: '首行缩进 (px)', exact: true })
  await indent.fill(''); await indent.press('Tab')
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[0].style.indentFirstLine)).toBe(0)
  assert.deepEqual((await page.evaluate(() => window.documentToolbarFixture.snapshot())).blocks[1], before.blocks[1])
})

test('paragraph settings uses the Canvas line height when switching to exact spacing in one undoable change', async () => {
  await page.evaluate(() => window.documentToolbarFixture.paragraphFixture())
  await page.waitForFunction(() => window.documentToolbarFixture.ready())
  const before = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  const point = await page.evaluate(() => window.documentToolbarFixture.paragraphPoint(0))
  await page.mouse.click(point.x, point.y, { button: 'right' })
  await page.locator('.document-context-menu').getByRole('menuitem', { name: '段落设置', exact: true }).click()
  const panel = page.locator('[data-document-paragraph-settings]')
  await panel.getByRole('combobox', { name: '行距规则' }).click()
  await page.locator('.ant-select-dropdown:visible').getByText('固定值', { exact: true }).click()
  const expected = Math.round(point.height * 10000) / 10000
  await expect.poll(() => page.evaluate(() => {
    const style = window.documentToolbarFixture.snapshot().blocks[0].style
    return [style.spacingRule, style.lineHeight]
  })).toEqual(['exact', expected])
  await panel.getByRole('button', { name: '关闭段落设置' }).click()
  await page.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot())).toEqual(before)
})

test('the named-style picker follows the starting paragraph of a mixed backwards selection and retains one undoable change', async () => {
  await page.evaluate(() => window.documentToolbarFixture.namedStyleFixture())
  const bridge = page.getByLabel('文档文字输入', { exact: true })
  await bridge.focus(); await bridge.press('Control+End'); await bridge.press('Control+Shift+Home')
  const styleCell = page.locator('[data-ribbon-item="doc-block-style"]:visible')
  await expect(styleCell.locator('.ant-select-content')).toHaveText('标题')
  const before = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  const style = page.getByRole('combobox', { name: '段落样式', exact: true })
  await style.click()
  await page.locator('.ant-select-dropdown:visible').getByText('标题 3', { exact: true }).last().click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks.map(block => block.metadata.namedStyleType))).toEqual(['heading3', 'heading3'])
  const after = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  assert.deepEqual(after.blocks.map(block => [block.id, block.runs.map(run => run.text).join('')]), before.blocks.map(block => [block.id, block.runs.map(run => run.text).join('')]))
  await expect(bridge).toBeFocused()
  await page.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot())).toEqual(before)
  await page.getByRole('button', { name: /^重\s*做$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot())).toEqual(after)
  await page.evaluate(() => window.documentToolbarFixture.reopenSnapshot())
  await bridge.focus(); await bridge.press('Control+Home')
  await expect(styleCell.locator('.ant-select-content')).toHaveText('标题 3')
  assert.deepEqual(await page.evaluate(() => window.documentToolbarFixture.snapshot()), after)
  assert.deepEqual(errors, [])
})

test('named paragraph styles retain checklist identity, Canvas toggles and reversible style changes', async () => {
  await page.getByRole('button', { name: /^清\s*单$/ }).click()
  const before = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  const style = page.getByRole('combobox', { name: '段落样式', exact: true })
  await style.click(); await page.getByRole('option', { name: /^标\s*题$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[0].metadata.namedStyleType)).toBe('title')
  const styled = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  assert.equal(styled.blocks[0].type, 'checklist')
  assert.deepEqual(styled.blocks[0].checklist, before.blocks[0].checklist)
  await expect(page.getByRole('button', { name: /^清\s*单$/ })).toHaveAttribute('aria-pressed', 'true')
  await page.waitForFunction(() => window.documentToolbarFixture.ready())
  const position = await page.evaluate(id => window.documentToolbarFixture.checklistPosition(id), styled.blocks[0].id)
  assert.equal(position.hit, styled.blocks[0].id)
  await page.mouse.click(position.x, position.y)
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[0].checklist.checked)).toBe(true)
  await page.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot())).toEqual(styled)
  await page.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot())).toEqual(before)
  await page.getByRole('button', { name: /^重\s*做$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot())).toEqual(styled)
  assert.deepEqual(errors, [])
})

test('a content lock outside the selected word disables the full-paragraph named-style command', async () => {
  await page.evaluate(() => window.documentToolbarFixture.lockNamedStyleTail())
  const before = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  const bridge = page.getByLabel('文档文字输入', { exact: true })
  await bridge.focus(); await bridge.press('Control+Home'); await bridge.press('Shift+ArrowRight')
  await expect(page.getByRole('combobox', { name: '段落样式', exact: true })).toBeDisabled()
  await expect(page.getByRole('button', { name: /^撤\s*销$/ })).toBeDisabled()
  assert.deepEqual(await page.evaluate(() => window.documentToolbarFixture.snapshot()), before)
  assert.deepEqual(errors, [])
})

test('section break Ribbon menu inserts an odd-page section and replays through undo and redo', async () => {
  await page.getByRole('tab', { name: /^插\s*入$/ }).click()
  await page.getByRole('button', { name: '分页符和分节符', exact: true }).click()
  await page.getByRole('menuitem', { name: '分节符', exact: true }).click()
  await page.getByRole('menuitem', { name: '奇数页', exact: true }).click()

  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks.map(block => block.type))).toEqual(['paragraph', 'sectionBreak', 'paragraph'])
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[1].sectionBreak.type)).toBe('oddPage')
  await page.locator('.workbench-ribbon-tab[data-tab-id="home"]').click()
  const undo = page.locator('[data-ribbon-item="doc-undo"]:visible button')
  await expect(undo).toBeVisible()
  await undo.click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks.map(block => block.type))).toEqual(['paragraph'])
  await page.locator('[data-ribbon-item="doc-redo"]:visible button').click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[1].sectionBreak.type)).toBe('oddPage')
  assert.deepEqual(errors, [])
})

test('checklist Ribbon command creates editable task items with Canvas toggles and undoable state', async () => {
  await expect.poll(() => page.locator('.document-scroll').evaluate(element => element.__vueParentComponent.setupState.viewport.width), { timeout: 15000 }).toBeGreaterThan(100)
  await page.getByRole('button', { name: /^清\s*单$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[0].type)).toBe('checklist')
  let model = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  const taskId = model.blocks[0].id
  assert.equal(model.blocks[0].checklist.checked, false)
  await page.waitForFunction(() => window.documentToolbarFixture.ready())
  let position = await page.evaluate((id) => window.documentToolbarFixture.checklistPosition(id), taskId)
  assert.equal(position.hit, taskId)
  try { await page.getByRole('checkbox', { name: '切换清单状态', exact: true }).first().check() }
  catch (error) {
    const diagnostic = await page.evaluate(() => ({ model: window.documentToolbarFixture.snapshot(),
      history: window.documentToolbarFixture.historyDepth(),
      checked: document.querySelector('.document-checklist-control input')?.checked }))
    throw new Error(error.message + '\n' + JSON.stringify(diagnostic))
  }
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[0].checklist.checked)).toBe(true)
  await expect(page.getByRole('checkbox', { name: '切换清单状态', exact: true }).first()).toBeChecked()
  await page.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[0].checklist.checked)).toBe(false)
  await expect(page.getByRole('checkbox', { name: '切换清单状态', exact: true }).first()).not.toBeChecked()
  await page.getByRole('button', { name: /^重\s*做$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[0].checklist.checked)).toBe(true)
  await expect(page.getByRole('checkbox', { name: '切换清单状态', exact: true }).first()).toBeChecked()
  const roundtrip = await page.evaluate(() => window.documentToolbarFixture.checklistHtmlRoundtrip())
  assert.deepEqual(roundtrip, [{ type: 'checklist', checked: true, listId: model.blocks[0].checklist.listId, text: '甲乙丙丁' }])

  const bridge = page.getByLabel('文档文字输入', { exact: true })
  await bridge.focus()
  await bridge.press('Control+End')
  await bridge.press('Enter')
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks.length)).toBe(2)
  model = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  assert.deepEqual(model.blocks.map((block) => block.type), ['checklist', 'checklist'])
  assert.equal(model.blocks[1].checklist.checked, false)
  await page.waitForFunction(() => window.documentToolbarFixture.ready())
  position = await page.evaluate((id) => window.documentToolbarFixture.checklistPosition(id), model.blocks[1].id)
  assert.equal(position.hit, model.blocks[1].id)
  await page.getByRole('checkbox', { name: '切换清单状态', exact: true }).last().check()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().blocks[1].checklist.checked)).toBe(true)
  assert.deepEqual(errors, [])
})

test('outline, zoom and focus view operations keep document content and dirty state unchanged', async () => {
  await page.evaluate(() => window.documentToolbarFixture.heading())
  const before = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  await page.getByRole('tab', { name: /^开\s*始$/ }).click()
  if (!await page.getByRole('button', { name: '文档大纲', exact: true }).isVisible()) await page.locator('.ribbon-more-button:visible, .ribbon-grid-more-button:visible').click()
  await page.getByRole('button', { name: '文档大纲', exact: true }).click()
  await expect(page.locator('.document-outline')).toBeVisible()
  await page.setViewportSize({ width: 680, height: 900 })
  await expect(page.locator('.document-outline')).toHaveClass(/document-outline--float/)
  await page.locator('.document-statusbar').getByRole('button', { name: /^放\s*大$/ }).click()
  await page.getByRole('tab', { name: /^视\s*图$/ }).click()
  await page.getByRole('button', { name: /^全\s*屏$/ }).click()
  await expect.poll(() => page.evaluate(() => document.fullscreenElement !== null)).toBe(true)
  await page.getByRole('button', { name: '退出全屏', exact: true }).click()
  await expect.poll(() => page.evaluate(() => document.fullscreenElement === null)).toBe(true)
  await page.getByRole('tab', { name: /^开\s*始$/ }).click()
  if (!await page.getByRole('button', { name: '专注模式', exact: true }).isVisible()) await page.locator('.ribbon-more-button:visible, .ribbon-grid-more-button:visible').click()
  await page.getByRole('button', { name: '专注模式', exact: true }).click()
  await expect(page.locator('.workbench-ribbon')).toHaveCount(0)
  await page.getByRole('button', { name: '退出专注模式', exact: true }).click()
  await expect(page.locator('.workbench-ribbon')).toBeVisible()
  assert.deepEqual(await page.evaluate(() => window.documentToolbarFixture.snapshot()), before)
  assert.deepEqual(errors, [])
})

test('view tab page settings edits real geometry and margins in one undoable document update', async () => {
  const before = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  await page.getByRole('tab', { name: /^视\s*图$/ }).click()
  await page.getByRole('button', { name: '页面设置', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '页面设置', exact: true })
  await dialog.getByRole('spinbutton', { name: '上边距', exact: true }).fill('48.37')
  await dialog.getByRole('spinbutton', { name: '右边距', exact: true }).fill('')
  await dialog.getByRole('spinbutton', { name: '纸张宽度', exact: true }).fill('900')
  await dialog.getByRole('button', { name: /应\s*用/ }).click()
  await expect(dialog).toBeHidden()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().page.marginTop)).toBe(48.37)
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().page.marginRight)).toBe(0)
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().page.width)).toBe(900)
  await page.getByRole('button', { name: '页面设置', exact: true }).click()
  await expect(dialog.getByRole('spinbutton', { name: '纸张宽度', exact: true })).toHaveAttribute('aria-valuenow', '900')
  await expect(dialog.getByRole('spinbutton', { name: '上边距', exact: true })).toHaveAttribute('aria-valuenow', '48.37')
  await dialog.getByRole('button', { name: /取\s*消/ }).click()
  await page.getByRole('tab', { name: /^开\s*始$/ }).click()
  await page.getByRole('button', { name: /^撤\s*销$/ }).click()
  assert.deepEqual((await page.evaluate(() => window.documentToolbarFixture.snapshot())).page, before.page)
  assert.deepEqual(errors, [])
})

test.each([false, true])('page settings retains a rejected draft and follows theme changes from dark %s', async initialDark => {
  await page.evaluate(value => {
    window.documentToolbarFixture.setDark(value)
    window.documentToolbarFixture.setEditPermission('paragraph', 'deny')
  }, initialDark)
  await page.getByRole('tab', { name: /^视\s*图$/ }).click()
  const entry = page.locator('[data-ribbon-item="doc-page-settings"]:visible button')
  await expect(entry).toBeEnabled()
  await entry.click()
  const dialog = page.getByRole('dialog', { name: '页面设置', exact: true })
  const width = dialog.getByRole('spinbutton', { name: '纸张宽度', exact: true })
  await width.fill('900')
  const color = await dialog.locator('.page-settings-form').evaluate(element => getComputedStyle(element).color)
  const border = await dialog.locator('fieldset').first().evaluate(element => getComputedStyle(element).borderTopColor)
  await page.evaluate(() => window.documentToolbarFixture.setEditPermission('document', 'deny'))
  await expect(dialog).toBeVisible()
  await expect(width).toBeDisabled()
  await expect(width).toHaveAttribute('aria-valuenow', '900')
  await expect(dialog.getByRole('button', { name: /应\s*用/ })).toBeDisabled()
  await expect(dialog.getByRole('button', { name: /取\s*消/ })).toBeEnabled()
  const denied = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  await page.evaluate(() => window.documentToolbarFixture.submitPageSetup({ ...window.documentToolbarFixture.snapshot().page, width: 901 }))
  assert.deepEqual(await page.evaluate(() => window.documentToolbarFixture.snapshot()), denied)
  assert.equal(await page.evaluate(() => window.documentToolbarFixture.historyDepth()), 0)
  await page.evaluate(value => {
    window.documentToolbarFixture.setEditPermission('document', 'allow')
    window.documentToolbarFixture.setDark(!value)
  }, initialDark)
  await expect(width).toBeEnabled()
  await expect(width).toHaveAttribute('aria-valuenow', '900')
  await expect.poll(() => dialog.locator('.page-settings-form').evaluate(element => getComputedStyle(element).color)).not.toBe(color)
  await expect.poll(() => dialog.locator('fieldset').first().evaluate(element => getComputedStyle(element).borderTopColor)).not.toBe(border)
  const before = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  await dialog.getByRole('button', { name: /应\s*用/ }).click()
  await expect(dialog).toBeHidden()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().page.width)).toBe(900)
  assert.equal(await page.evaluate(() => window.documentToolbarFixture.historyDepth()), 1)
  const after = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  assert.deepEqual(after.blocks, before.blocks)
  await page.getByRole('tab', { name: /^开\s*始$/ }).click()
  await page.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot())).toEqual(before)
  await page.getByRole('button', { name: /^重\s*做$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot())).toEqual(after)
  await page.evaluate(() => window.documentToolbarFixture.reopenSnapshot())
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().page)).toEqual(after.page)
  await page.getByRole('tab', { name: /^视\s*图$/ }).click()
  await entry.click()
  await page.evaluate(() => window.documentToolbarFixture.setEditPermission('document', 'deny'))
  await expect(dialog.getByRole('button', { name: /应\s*用/ })).toBeDisabled()
  await dialog.getByRole('button', { name: /取\s*消/ }).click()
  await expect(dialog).toBeHidden()
  assert.equal(await page.evaluate(() => window.documentToolbarFixture.historyDepth()), 1)
  await expect(entry).toBeDisabled()
  assert.deepEqual(errors, [])
})

test('page settings keeps invalid margins open without publishing an external history entry', async () => {
  const before = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  await page.getByRole('tab', { name: /^视\s*图$/ }).click()
  await page.getByRole('button', { name: '页面设置', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '页面设置', exact: true })
  await dialog.getByRole('spinbutton', { name: '左边距', exact: true }).fill(String(before.page.width / 2))
  await dialog.getByRole('spinbutton', { name: '右边距', exact: true }).fill(String(before.page.width / 2))
  await dialog.getByRole('button', { name: /应\s*用/ }).click()
  await expect(dialog).toBeVisible()
  await expect(dialog.getByRole('alert')).toContainText('之和')
  assert.deepEqual(await page.evaluate(() => window.documentToolbarFixture.snapshot()), before)
  assert.equal(await page.evaluate(() => window.documentToolbarFixture.historyDepth()), 0)
  await dialog.getByRole('spinbutton', { name: '右边距', exact: true }).fill('48')
  await dialog.getByRole('button', { name: /应\s*用/ }).click()
  await expect(dialog).toBeHidden()
  assert.equal(await page.evaluate(() => window.documentToolbarFixture.historyDepth()), 1)
  assert.deepEqual(errors, [])
})

test('switching documents closes page settings and reopening uses the new document geometry', async () => {
  await page.getByRole('tab', { name: /^视\s*图$/ }).click()
  await page.getByRole('button', { name: '页面设置', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '页面设置', exact: true })
  await dialog.getByRole('spinbutton', { name: '纸张宽度', exact: true }).fill('900')
  await page.evaluate(() => window.documentToolbarFixture.replaceDocument())
  await expect(dialog).toBeHidden()
  const before = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  assert.equal(before.id, 'toolbar-other-doc')
  assert.equal(before.page.width, 1000)
  assert.equal(await page.evaluate(() => window.documentToolbarFixture.historyDepth()), 0)
  await page.getByRole('button', { name: '页面设置', exact: true }).click()
  await expect(dialog.getByRole('spinbutton', { name: '纸张宽度', exact: true })).toHaveAttribute('aria-valuenow', '1000')
  await expect(dialog.getByRole('spinbutton', { name: '上边距', exact: true })).toHaveAttribute('aria-valuenow', '40')
  await dialog.getByRole('spinbutton', { name: '纸张宽度', exact: true }).fill('1100')
  await dialog.getByRole('button', { name: /应\s*用/ }).click()
  await expect(dialog).toBeHidden()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().page.width)).toBe(1100)
  assert.equal(await page.evaluate(() => window.documentToolbarFixture.historyDepth()), 1)
  await page.getByRole('tab', { name: /^开\s*始$/ }).click()
  await page.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot())).toEqual(before)
  assert.deepEqual(errors, [])
})

test.each([false, true])('the fullscreen operation exits a different root before entering the workbench while read-only %s', async readOnly => {
  if (readOnly) await page.evaluate(() => window.documentToolbarFixture.setEditPermission('document', 'deny'))
  const before = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  await page.evaluate(() => window.documentToolbarFixture.showFullscreenTrigger())
  await page.locator('#fixture-enter-page-fullscreen').click()
  await expect.poll(() => page.evaluate(() => document.fullscreenElement?.tagName)).toBe('HTML')
  await page.getByRole('tab', { name: /^视\s*图$/ }).click()
  const entry = page.locator('[data-ribbon-item="doc-fullscreen"]:visible button')
  await expect(entry).toBeEnabled()
  await expect(page.getByRole('button', { name: /^全\s*屏$/ })).toBeVisible()
  await entry.click()
  await expect.poll(() => page.evaluate(() => document.fullscreenElement === null)).toBe(true)
  await expect(page.getByRole('button', { name: /^全\s*屏$/ })).toBeVisible()
  await entry.click()
  await expect.poll(() => page.evaluate(() => document.fullscreenElement?.classList.contains('document-workbench'))).toBe(true)
  await expect(page.getByRole('button', { name: '退出全屏', exact: true })).toBeVisible()
  await page.evaluate(() => document.exitFullscreen())
  await expect.poll(() => page.evaluate(() => document.fullscreenElement === null)).toBe(true)
  await expect(page.getByRole('button', { name: /^全\s*屏$/ })).toBeVisible()
  assert.deepEqual(await page.evaluate(() => window.documentToolbarFixture.snapshot()), before)
  assert.equal(await page.evaluate(() => window.documentToolbarFixture.historyDepth()), 0)
  assert.deepEqual(errors, [])
})

test('a zoom focus request queued before a document switch preserves the current external focus', async () => {
  await page.getByRole('tab', { name: /^视\s*图$/ }).click()
  await page.evaluate(() => window.documentToolbarFixture.showFullscreenTrigger())
  const external = page.locator('#fixture-enter-page-fullscreen')
  await external.focus()
  await expect(external).toBeFocused()
  assert.equal(await page.evaluate(() => window.documentToolbarFixture.queueZoomAndReplaceDocument()), 130)
  await expect.poll(() => page.evaluate(() => window.documentToolbarFixture.snapshot().id)).toBe('toolbar-other-doc')
  await expect(external).toBeFocused()
  const after = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  assert.equal(after.modified, false)
  assert.equal(after.blocks.map(block => block.runs.map(run => run.text).join('')).join(''), '新文档内容')
  assert.equal(await page.evaluate(() => window.documentToolbarFixture.historyDepth()), 0)
  assert.deepEqual(errors, [])
})

test('a parent-created workbench listens in its frame ownerDocument and cleans up that subscription after adoption', async () => {
  const before = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  await page.evaluate(() => window.documentToolbarFixture.mountOwnerDocument())
  const frame = page.frameLocator('#fixture-owner-document')
  await expect(frame.getByRole('region', { name: '文档画布编辑区', exact: true })).toBeVisible()
  assert.equal(await frame.locator('.document-workbench').evaluate(element => element.ownerDocument !== window.parent.document), true)
  assert.deepEqual(await page.evaluate(() => window.documentToolbarOwnerFixture.events()), [{ action: 'add', host: 'frame' }])
  await frame.getByRole('tab', { name: /^视\s*图$/ }).click()
  await frame.getByRole('button', { name: /^全\s*屏$/ }).click()
  await expect.poll(() => page.evaluate(() => document.querySelector('#fixture-owner-document').contentDocument.fullscreenElement?.classList.contains('document-workbench'))).toBe(true)
  await expect(frame.getByRole('button', { name: '退出全屏', exact: true })).toBeVisible()
  await page.evaluate(() => document.querySelector('#fixture-owner-document').contentDocument.exitFullscreen())
  await expect(frame.getByRole('button', { name: /^全\s*屏$/ })).toBeVisible()
  await page.evaluate(() => {
    window.documentToolbarOwnerFixture.adoptRootIntoPage()
    window.documentToolbarOwnerFixture.unmount()
  })
  assert.deepEqual(await page.evaluate(() => window.documentToolbarOwnerFixture.events()), [
    { action: 'add', host: 'frame' }, { action: 'exit', host: 'frame' }, { action: 'remove', host: 'frame' },
  ])
  assert.deepEqual(await page.evaluate(() => window.documentToolbarOwnerFixture.subscriptions()), { page: 0, frame: 0 })
  assert.deepEqual(await page.evaluate(() => window.documentToolbarFixture.snapshot()), before)
  assert.equal(await page.evaluate(() => window.documentToolbarFixture.historyDepth()), 0)
  assert.deepEqual(errors, [])
})

test('frame deactivation exits its native fullscreen and cached activation rebinds after the host moves to the page', async () => {
  const before = await page.evaluate(() => window.documentToolbarFixture.snapshot())
  await page.evaluate(() => window.documentToolbarFixture.mountOwnerDocument())
  const frame = page.frameLocator('#fixture-owner-document')
  await expect(frame.getByRole('region', { name: '文档画布编辑区', exact: true })).toBeVisible()
  await frame.getByRole('tab', { name: /^视\s*图$/ }).click()
  await frame.getByRole('button', { name: /^全\s*屏$/ }).click()
  await expect(frame.getByRole('button', { name: '退出全屏', exact: true })).toBeVisible()
  await page.evaluate(() => window.documentToolbarOwnerFixture.deactivateWhileMounted())
  await expect.poll(() => page.evaluate(() => document.querySelector('#fixture-owner-document').contentDocument.fullscreenElement === null && document.fullscreenElement === null)).toBe(true)
  await expect(frame.getByRole('button', { name: /^全\s*屏$/ })).toBeVisible()
  assert.deepEqual(await page.evaluate(() => window.documentToolbarOwnerFixture.events()), [
    { action: 'add', host: 'frame' }, { action: 'exit', host: 'frame' },
  ])
  await page.evaluate(() => window.documentToolbarOwnerFixture.setActive(false))
  await page.evaluate(() => window.documentToolbarOwnerFixture.moveHostIntoPage())
  await page.evaluate(() => window.documentToolbarOwnerFixture.setActive(true))
  const host = page.locator('#fixture-owner-document-host')
  await expect(host.getByRole('region', { name: '文档画布编辑区', exact: true })).toBeVisible()
  assert.equal(await host.locator('.document-workbench').evaluate(element => element.ownerDocument === document), true)
  assert.deepEqual(await page.evaluate(() => window.documentToolbarOwnerFixture.events()), [
    { action: 'add', host: 'frame' }, { action: 'exit', host: 'frame' },
    { action: 'remove', host: 'frame' }, { action: 'add', host: 'page' },
  ])
  await host.getByRole('button', { name: /^全\s*屏$/ }).click()
  await expect(host.getByRole('button', { name: '退出全屏', exact: true })).toBeVisible()
  await page.evaluate(() => document.exitFullscreen())
  await expect(host.getByRole('button', { name: /^全\s*屏$/ })).toBeVisible()
  await page.evaluate(() => window.documentToolbarOwnerFixture.unmount())
  assert.deepEqual(await page.evaluate(() => window.documentToolbarOwnerFixture.events()), [
    { action: 'add', host: 'frame' }, { action: 'exit', host: 'frame' },
    { action: 'remove', host: 'frame' }, { action: 'add', host: 'page' },
    { action: 'exit', host: 'page' }, { action: 'remove', host: 'page' },
  ])
  assert.deepEqual(await page.evaluate(() => window.documentToolbarOwnerFixture.subscriptions()), { page: 0, frame: 0 })
  assert.deepEqual(await page.evaluate(() => window.documentToolbarFixture.snapshot()), before)
  assert.equal(await page.evaluate(() => window.documentToolbarFixture.historyDepth()), 0)
  assert.deepEqual(errors, [])
})
