import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

// DOC-08/09 and detached history input drafts; no runtime acceptance is claimed.
const fixturePath = '/__document-content-search__'
const fixture = `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><style>body{margin:0}#app{height:100vh}#preview{position:absolute;inset:0;background:white;z-index:100}</style></head><body><div id="app"></div><script type="module">
import 'antdv-next/dist/reset.css'
import 'antdv-next/dist/antd.css'
import { createApp, h, KeepAlive, nextTick, ref, shallowRef, watch } from 'vue'
import { cloneModel as cloneDocsFixtureModel } from '/packages/office-studio/src/domain/serialization'
import { createOfficeI18n as createDocsFixtureI18n } from '/packages/office-studio/src/i18n/office-i18n'
import { ConfigProvider, theme } from 'antdv-next'
import DocumentWorkbench from '/packages/office-studio/src/components/DocumentWorkbench.vue'
import DocumentCanvasViewport from '/packages/office-studio/src/components/document/DocumentCanvasViewport.vue'
import { OfficeStudio } from '/packages/office-studio/src/api/office-studio'
import { FDocument, FOffice } from '/packages/office-studio/src/api/facade'
import { createBlankDocument } from '/packages/office-studio/src/domain/model'
import { createParagraph, createRun, normalizeDocument, runText } from '/packages/office-studio/src/features/document/model/document-model'
import { EMPTY_SECTION_HEADER_FOOTER } from '/packages/office-studio/src/features/document/services/section-header-footer'
import { documentContentSearchHosts } from '/packages/office-studio/src/features/document/services/document-content-search'
import { documentModelForBlockHost } from '/packages/office-studio/src/features/document/services/document-block-host'
const copy = value => cloneDocsFixtureModel(value)
const paragraph = (id, text) => ({ ...createParagraph(text), id })
const content = (id, text) => ({ blocks: [paragraph(id, text)], runs: [], paragraphs: [] })
const initial = normalizeDocument({ ...createBlankDocument(), id: 'search-browser', name: '跨内容区查找', blocks: [paragraph('body', 'alpha body'), paragraph('reference', '1')] })
initial.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, header: 'alpha header', storyContent: { header: content('header', 'alpha header') } } }
initial.blocks[1].runs[0].metadata = { note: { type: 'footnote', noteId: 'foot' } }
initial.footnotes = { foot: { id: 'foot', text: 'alpha note', referenceBlockId: 'reference', referenceRunId: initial.blocks[1].runs[0].id, content: content('note', 'alpha note') } }
const studio = new OfficeStudio({ document: initial, currentUserId: 'local-user', permissionAdminUserId: 'local-user' }); studio.activateDocument(initial.id)
const api = shallowRef(new FDocument(studio, initial.id)), model = shallowRef(api.value.getModel()), dark = ref(false), visible = ref(true), preview = ref(false)
const previewModel = copy(initial), previewSelection = ref({ anchor: { blockId: 'body', offset: 0 }, focus: { blockId: 'body', offset: 0 } }), previewCommands = []
const stop = watch(() => studio.editor.document.model, value => { model.value = value }, { flush: 'sync' })
let releaseMath
let releaseSearch
function holdSearch() {
  const send = Worker.prototype.postMessage
  Worker.prototype.postMessage = function(request, ...transfer) {
    if (request?.type !== 'document-text-search') return send.call(this, request, ...transfer)
    Worker.prototype.postMessage = send
    releaseSearch = () => send.call(this, request, ...transfer)
  }
}
function holdFormulaLayout() {
  const send = Worker.prototype.postMessage
  Worker.prototype.postMessage = function(request, ...transfer) {
    if (request?.kind !== 'documentMath') return send.call(this, request, ...transfer)
    Worker.prototype.postMessage = send
    releaseMath = () => send.call(this, request, ...transfer)
  }
  const changed = api.value.mutate('导入待排版公式', 'doc.command.fixture-import-formula', candidate => {
    const formula = createRun('\\uFFFC')
    formula.metadata = { latexFormula: { latex: 'x^{37}+y_3', mode: 'inline', version: 1 } }
    candidate.blocks.find(block => block.id === 'body').runs.unshift(formula)
  })
  if (!changed) throw new Error('The staged formula was not inserted')
}
const shortcuts = FOffice.newAPI(studio).getShortcut(), shortcutLeases = []
const searchOperationLocks = []
window.documentContentSearchFixture = {
  setSidebar: visible => api.value.workbenchUiHost().extensions.setUIVisible('left-sidebar', visible),
  toggleOutline: () => document.querySelector('[data-testid="workbench-ribbon"]').__vueParentComponent.emit('execute', 'doc.operation.toggle-outline'),
  openOutline: async () => {
    api.value.mutate('Outline draft heading', 'doc.command.fixture-outline-heading', candidate => {
      Object.assign(candidate.blocks.find(block => block.id === 'body'), { type: 'heading', level: 1 })
    })
    model.value = api.value.getModel()
    await nextTick()
    document.querySelector('[data-testid="workbench-ribbon"]').__vueParentComponent.emit('execute', 'doc.operation.toggle-outline', { value: true })
  },
  lockSearch: (id, unitId = api.value.id) => searchOperationLocks.push(studio.acquireCommandLock([id], { id: 'plugin', message: 'Blocked' }, { unitId })),
  releaseSearchLock: () => { searchOperationLocks.pop()?.dispose() },
  disableShortcuts: () => { shortcutLeases.push(shortcuts.disableShortcut()) },
  releaseShortcuts: () => { shortcutLeases.pop()?.dispose() },
  enableShortcuts: enabled => shortcuts.setEnabled(enabled),
  permissions: rules => { api.value.setPermissionRules(rules); model.value = api.value.getModel() },
  toggle: () => document.querySelector('[data-testid="workbench-ribbon"]').__vueParentComponent.emit('execute', 'doc.operation.toggle-find'),
  history: () => { const unit = studio.editor.history.units[api.value.id]; return { undo: unit.undo.length, redo: unit.redo.length } },
  text: () => documentContentSearchHosts(model.value).map(host => (host ? documentModelForBlockHost(model.value, host) : model.value).blocks.map(block => runText(block.runs)).join('\\n')).filter(Boolean),
  snapshot: () => copy(model.value), input: () => copy(api.value.getInputState()), undo: () => api.value.undo(), redo: () => api.value.redo(),
  dark: value => { dark.value = value; studio.toggleDarkMode(value) }, show: value => { visible.value = value },
  reopenOther: () => { const next = copy(initial); next.id = 'other-search'; next.blocks[0].runs[0].text = 'omega'; studio.createDocument(next); studio.activateDocument(next.id); api.value = new FDocument(studio, next.id); model.value = api.value.getModel() },
  selectHeader: () => api.value.setInputSelection({ anchor: { blockId: 'header', offset: 0 }, focus: { blockId: 'header', offset: 5 } }, undefined, { kind: 'story', sectionId: 'first', story: 'header' }),
  select: (start, end = start) => api.value.setInputSelection({ anchor: { blockId: 'body', offset: start }, focus: { blockId: 'body', offset: end } }),
  preview: value => { preview.value = value }, previewSnapshot: () => copy(previewModel), previewCommands: () => copy(previewCommands),
  holdFormulaLayout, formulaLayoutHeld: () => !!releaseMath, releaseFormulaLayout: () => { releaseMath?.(); releaseMath = undefined },
  holdSearch, searchHeld: () => !!releaseSearch, releaseSearch: () => { releaseSearch?.(); releaseSearch = undefined },
}
const app = createApp({ render: () => h(ConfigProvider, { theme: { algorithm: dark.value ? theme.darkAlgorithm : theme.defaultAlgorithm } }, { default: () => [
  h(KeepAlive, {}, { default: () => visible.value ? h(DocumentWorkbench, { key: 'editor', modelValue: model.value, documentApi: api.value,
    canUndo: studio.editor.canUndo, canRedo: studio.editor.canRedo, 'onUpdate:modelValue': value => { model.value = value }, onUndo: () => api.value.undo(), onRedo: () => api.value.redo() }) : h('div', { key: 'away' }, '暂时隐藏') }),
  preview.value ? h('div', { id: 'preview' }, [h(DocumentCanvasViewport, { model: previewModel, selection: previewSelection.value, zoom: 100,
    permissionContext: { documentId: previewModel.id, userId: 'local-user', readOnly: true },
    onSelection: value => { previewSelection.value = value }, onCommand: value => previewCommands.push(value), onClipboardPaste: value => previewCommands.push(value) })]) : null,
] }) })
app.use(createDocsFixtureI18n()).mount('#app'); window.addEventListener('pagehide', () => { stop(); app.unmount(); studio.dispose() }, { once: true })
</script></body></html>`

let server, browser, page, baseURL, errors
beforeAll(async () => {
  server = await createServer({ configFile: false, optimizeDeps: { entries: ['packages/office-studio/src/components/DocumentWorkbench.vue'], include: ['vue', 'pinia', 'antdv-next'] }, cacheDir: 'node_modules/.vite-docs/' + fixturePath.slice(1), root: process.cwd(), plugins: [vue(), { name: 'document-content-search-fixture', configureServer(vite) {
    vite.middlewares.use(fixturePath, async (_request, response, next) => {
      try { response.setHeader('Content-Type', 'text/html; charset=utf-8'); response.end(await vite.transformIndexHtml(fixturePath, fixture)) } catch (error) { next(error) }
    })
  } }], server: { host: '127.0.0.1', port: 0, hmr: false, watch: null }, logLevel: 'error' })
  await server.listen(); const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('Vite did not allocate an HTTP port')
  baseURL = 'http://127.0.0.1:' + address.port + fixturePath
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60000)
afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => {
  errors = []; page = await browser.newPage({ viewport: { width: 1440, height: 900 } }); page.on('pageerror', error => errors.push(error.message))
  // Module scripts finish before DOMContentLoaded; a commit alone only receives the HTML.
  const scriptError = new Promise((_, reject) => page.once('pageerror', reject))
  await Promise.race([scriptError, page.goto(baseURL, { waitUntil: 'domcontentloaded', timeout: 90_000 })])
  assert.equal(await page.evaluate(() => !!window.documentContentSearchFixture), true)
}, 120_000)

afterEach(async () => { await page?.close(); assert.deepEqual(errors, []) })
const query = () => page.locator('[data-document-search-input]')
const replacement = () => page.locator('[data-document-replace-input]')
const count = () => page.locator('.find-replace-toolbar .match-count')
async function open() { await page.evaluate(() => window.documentContentSearchFixture.toggle()); await expect(query()).toBeFocused() }
async function allStories() {
  await page.locator('.find-replace-toolbar .ant-select').click()
  await page.locator('.ant-select-dropdown').getByText('整个文档', { exact: true }).click()
}

test('revoking paragraph view removes the heading from the open outline as well as navigation', async () => {
  await page.setViewportSize({ width: 2600, height: 900 })
  await page.evaluate(() => window.documentContentSearchFixture.openOutline())
  const outline = page.locator('.document-outline'), heading = outline.locator('[data-outline-item="body"]')
  await expect(heading).toBeVisible()
  const text = await heading.innerText()
  assert.ok(text.trim())
  await page.evaluate(() => window.documentContentSearchFixture.permissions([
    { id: 'hide-body', scope: 'paragraph', targetId: 'body', action: 'view', effect: 'deny', userIds: [] },
  ]))
  await expect(heading).toHaveCount(0); await expect(outline).not.toContainText(text.trim())
  await page.evaluate(() => window.documentContentSearchFixture.permissions([]))
  await expect(heading).toBeVisible()
})

test('a hidden sidebar or unit command lock cannot silently toggle the outline preference', async () => {
  await page.setViewportSize({ width: 2600, height: 900 })
  await page.evaluate(() => window.documentContentSearchFixture.openOutline())
  const outline = page.locator('.document-outline')
  await expect(outline).toBeVisible()
  await page.locator('[data-testid="workbench-ribbon"] [data-tab-id="view"]').click()
  const toggle = page.locator('[data-ribbon-item="doc-outline"] button:visible').first()
  await page.evaluate(() => window.documentContentSearchFixture.setSidebar(false))
  await expect(outline).toHaveCount(0); await expect(toggle).toBeDisabled()
  await page.evaluate(() => { const f = window.documentContentSearchFixture; f.toggleOutline(); f.setSidebar(true) })
  await expect(outline).toBeVisible()
  await page.evaluate(() => { const f = window.documentContentSearchFixture; f.lockSearch('doc.operation.toggle-outline'); f.toggleOutline() })
  await expect(toggle).toBeDisabled(); await expect(outline).toBeVisible()
  await page.evaluate(() => window.documentContentSearchFixture.releaseSearchLock())
  await toggle.click(); await expect(outline).toHaveCount(0)
})

test('permission panel preserves the member exception list and does not resave a missing paragraph target', async () => {
  await page.setViewportSize({ width: 3000, height: 900 })
  const rules = [
    { id: 'policy', scope: 'document', action: 'copy', effect: 'deny', userIds: [], exceptUserIds: ['member'] },
    { id: 'orphan', scope: 'paragraph', targetId: 'removed-paragraph', action: 'edit', effect: 'deny', userIds: [] },
  ]
  await page.evaluate(value => window.documentContentSearchFixture.permissions(value), rules)
  await page.locator('[data-ribbon-item="doc-permissions"] button:visible').first().click()
  const panel = page.locator('.permission-panel'), save = panel.locator('.permission-actions button').first()
  await panel.locator('textarea').fill('guest')
  await save.click()
  await expect.poll(() => page.evaluate(() => window.documentContentSearchFixture.snapshot().permissionRules))
    .toEqual([{ ...rules[0], userIds: ['guest'] }, rules[1]])
  await panel.locator('.permission-list button').filter({ hasText: 'removed-paragraph' }).click()
  await expect(save).toBeDisabled()
  await expect(panel.locator('.permission-actions button').last()).toBeEnabled()
})

test('Docs find re-focuses the query without closing or discarding replacement input', async () => {
  await page.setViewportSize({ width: 3000, height: 900 })
  const find = page.locator('[data-ribbon-item="doc-find"] button:visible').first()
  await find.click()
  await expect(query()).toBeFocused()
  await query().fill('alpha')
  await expect(replacement()).toHaveCount(0)
  await query().press('Control+h')
  await expect(replacement()).toBeVisible()
  await expect(query()).toBeFocused()
  await replacement().fill('beta')
  await replacement().press('Control+h'); await expect(replacement()).toBeFocused()
  await replacement().press('Control+f'); await expect(replacement()).toBeFocused()
  await find.click()
  await expect(query()).toBeFocused()
  await expect(query()).toHaveValue('alpha')
  await expect(replacement()).toHaveValue('beta')
})

test('Escape returns focus to the selected story without moving the hit or recording an edit', async () => {
  await open(); await query().fill('alpha'); await allStories(); await expect(count()).toHaveText('0 / 3')
  await query().press('Enter'); await expect(count()).toHaveText('1 / 3')
  await query().press('Enter'); await expect(count()).toHaveText('2 / 3')
  const before = await page.evaluate(() => ({ location: window.documentContentSearchFixture.input().location, history: window.documentContentSearchFixture.history() }))
  assert.equal(before.location.host.story, 'header')
  await replacement().press('Shift+Escape'); await expect(replacement()).toBeFocused()
  await replacement().press('Escape'); await expect(query()).toHaveCount(0)
  await expect(page.getByRole('textbox', { name: '编辑页眉', exact: true })).toBeFocused()
  assert.deepEqual(await page.evaluate(() => ({ location: window.documentContentSearchFixture.input().location, history: window.documentContentSearchFixture.history() })), before)
})

test('find and reveal replace honor independent document operation locks without disabling an existing search', async () => {
  await page.setViewportSize({ width: 3000, height: 900 })
  const canvas = page.getByRole('textbox', { name: '文档文字输入', exact: true })
  const find = page.locator('[data-ribbon-item="doc-find"] button:visible').first()
  await page.evaluate(() => window.documentContentSearchFixture.lockSearch('ui.operation.open-find-dialog', 'other-document'))
  await expect(find).toBeEnabled()
  await page.evaluate(() => window.documentContentSearchFixture.lockSearch('ui.operation.open-find-dialog'))
  await expect(find).toBeDisabled()
  await canvas.press('Control+f'); await expect(query()).toHaveCount(0)
  await canvas.press('Control+h'); await expect(replacement()).toBeVisible()
  await query().press('Escape')
  await page.evaluate(() => { const f = window.documentContentSearchFixture; f.releaseSearchLock(); f.lockSearch('ui.operation.open-replace-dialog') })
  await find.click(); await query().fill('alpha')
  await expect(count()).toHaveText('0 / 1')
  const reveal = page.locator('.find-replace-toolbar').getByRole('button', { name: /^替\s*换$/u })
  await expect(reveal).toBeDisabled()
  await query().press('Control+h'); await expect(replacement()).toHaveCount(0)
  await query().press('Enter'); await expect(count()).toHaveText('1 / 1')
  await page.evaluate(() => window.documentContentSearchFixture.releaseSearchLock())
  await reveal.click(); await expect(replacement()).toBeVisible()
})

test('public shortcut leases and global switch govern Docs find keys but not panel buttons', async () => {
  const canvas = page.getByRole('textbox', { name: '文档文字输入', exact: true })
  await page.evaluate(() => { const f = window.documentContentSearchFixture; f.disableShortcuts(); f.disableShortcuts() })
  await canvas.press('Control+f'); await expect(query()).toHaveCount(0)
  await page.evaluate(() => window.documentContentSearchFixture.releaseShortcuts())
  await canvas.press('Control+h'); await expect(query()).toHaveCount(0)
  await page.setViewportSize({ width: 3000, height: 900 })
  await page.locator('[data-ribbon-item="doc-find"] button:visible').first().click()
  await query().fill('alpha'); await expect(count()).toHaveText('0 / 1')
  await query().press('Control+h'); await expect(replacement()).toHaveCount(0)
  await page.locator('.find-replace-toolbar').getByRole('button', { name: /^替\s*换$/u }).click()
  await expect(replacement()).toBeVisible(); await expect(query()).toBeFocused()
  await query().press('Enter'); await expect(count()).toHaveText('0 / 1')
  await page.getByRole('button', { name: '下一个匹配项', exact: true }).click()
  await expect(count()).toHaveText('1 / 1')
  await page.evaluate(() => { const f = window.documentContentSearchFixture; f.enableShortcuts(false); f.releaseShortcuts(); f.select(8) })
  await expect(count()).toHaveText('0 / 1')
  await query().press('Escape'); await expect(count()).toHaveText('0 / 1')
  await query().press('Shift+Enter'); await expect(count()).toHaveText('0 / 1')
  await page.evaluate(() => window.documentContentSearchFixture.enableShortcuts(true))
  await query().press('Enter'); await expect(count()).toHaveText('1 / 1')
  await query().press('Escape'); await expect(query()).toHaveCount(0)
  await canvas.press('Control+h'); await expect(replacement()).toBeVisible(); await expect(query()).toBeFocused()
})

test('a pending close does not take focus back from a newly focused outside input', async () => {
  await open()
  await page.evaluate(() => {
    const outside = document.createElement('input'); outside.id = 'outside-focus'; document.body.append(outside)
    window.documentContentSearchFixture.toggle()
    outside.focus()
  })
  await expect(query()).toHaveCount(0); await expect(page.locator('#outside-focus')).toBeFocused()
})

test('only the query handles Enter navigation; replacement input never commits an edit on Enter', async () => {
  await open(); await query().fill('alpha'); await allStories()
  await expect(count()).toHaveText('0 / 3')
  await query().press('Enter')
  await expect(count()).toHaveText('1 / 3')
  for (const key of ['Control+Enter', 'Meta+Enter', 'Alt+Enter', 'Control+Shift+Enter']) {
    await query().press(key)
    await expect(count()).toHaveText('1 / 3')
  }
  await query().press('Shift+Enter')
  await expect(count()).toHaveText('3 / 3')
  const snapshot = () => page.evaluate(() => ({
    text: window.documentContentSearchFixture.text(), history: window.documentContentSearchFixture.history(),
  }))
  await replacement().fill('beta')
  const replaceButton = page.getByRole('button', { name: /^(替\s*换|Replace)$/ })
  await expect(replaceButton).toBeEnabled()
  const before = await snapshot()
  for (const key of ['Enter', 'Shift+Enter', 'Control+Enter']) {
    await replacement().press(key)
    await expect(replacement()).toBeFocused()
    await expect(count()).toHaveText('3 / 3')
    assert.deepEqual(await snapshot(), before)
  }
  await replaceButton.click()
  await expect.poll(() => page.evaluate(() => window.documentContentSearchFixture.history().undo)).toBe(before.history.undo + 1)
})

test('search navigation keeps keyboard focus in the query, including an exact reversed selection', async () => {
  await open(); await query().fill('alpha')
  await expect(count()).toHaveText('0 / 1')
  await query().press('Enter')
  await expect(count()).toHaveText('1 / 1')
  await expect(query()).toBeFocused()
  await page.evaluate(() => window.documentContentSearchFixture.select(5, 0))
  await expect(count()).toHaveText('1 / 1')
  await expect(page.getByRole('button', { name: /^(替\s*换|Replace)$/ })).toBeEnabled()
  await expect(query()).toBeFocused()
})

test('moving Canvas input to the header does not widen or move a captured body selection', async () => {
  await open()
  await page.evaluate(() => window.documentContentSearchFixture.select(5, 0))
  const scoped = page.getByRole('checkbox', { name: '仅在选区中查找', exact: true })
  await scoped.check()
  await query().fill('alpha')
  await expect(count()).toHaveText('1 / 1')
  await page.evaluate(() => window.documentContentSearchFixture.selectHeader())
  await expect(scoped).toBeChecked()
  await expect(count()).toHaveText('0 / 1')
  await query().press('Enter')
  await expect.poll(() => page.evaluate(() => window.documentContentSearchFixture.input().location.selection.focus.blockId)).toBe('body')
  await expect(query()).toBeFocused()
})

test('edit denial leaves hits navigable; view revocation closes the panel and blocks reopening', async () => {
  await open(); await query().fill('alpha')
  await page.evaluate(() => window.documentContentSearchFixture.permissions([{ id: 'edit', action: 'edit', scope: 'document', effect: 'deny', userIds: [] }]))
  await expect(count()).toHaveText('0 / 1')
  await query().press('Enter'); await expect(count()).toHaveText('1 / 1')
  await expect(page.getByRole('button', { name: /全部替换|Replace all/ })).toBeDisabled()
  await page.evaluate(() => window.documentContentSearchFixture.permissions([{ id: 'view', action: 'view', scope: 'document', effect: 'deny', userIds: [] }]))
  await expect(query()).toHaveCount(0)
  await page.evaluate(() => window.documentContentSearchFixture.toggle())
  await expect(query()).toHaveCount(0)
})

test('the footer shows actual formula worker counts only after the layout delay', async () => {
  const trigger = page.locator('.document-statusbar .page-status')
  await expect(trigger).toContainText('第 1 页')
  const progress = page.locator('.layout-progress[data-layout-phase="math"]')
  await page.evaluate(() => window.documentContentSearchFixture.holdFormulaLayout())
  await expect.poll(() => page.evaluate(() => window.documentContentSearchFixture.formulaLayoutHeld())).toBe(true)
  await expect(progress).toBeHidden()
  await expect(progress).toContainText('正在排版文档…', { timeout: 5_000 })
  await expect(progress).toContainText('0 / 1')
  await page.evaluate(() => window.documentContentSearchFixture.releaseFormulaLayout())
  await expect(progress).toBeHidden({ timeout: 10_000 })
  await expect(trigger).toContainText('第 1 页')
}, 20_000)

test('the statistics popover reads the current body and selection without editing content', async () => {
  const trigger = page.getByRole('button', { name: '查看文档统计', exact: true })
  await expect(trigger).toContainText('字数 2')
  const before = await page.evaluate(() => window.documentContentSearchFixture.history())
  await page.evaluate(() => window.documentContentSearchFixture.select(0, 5))
  await expect(trigger).toContainText('字数 1 / 2')
  await trigger.click()
  const panel = page.locator('.document-statistics-rows')
  await expect(panel).toBeVisible()
  await expect(panel.locator('.document-statistics-row').filter({ has: page.getByText('字数', { exact: true }) }).locator('dd')).toHaveText('1')
  expect(await page.evaluate(() => window.documentContentSearchFixture.history())).toEqual(before)
})

test('real Ant find controls navigate body/header/note results and replace all in one undoable transaction', async () => {
  await open(); await query().fill('alpha'); await allStories(); await expect(count()).toHaveText('0 / 3')
  await page.getByRole('button', { name: '结果列表', exact: true }).click()
  await page.locator('.search-result').filter({ hasText: 'alpha header' }).click()
  await expect.poll(() => page.evaluate(() => window.documentContentSearchFixture.input().location.host?.story)).toBe('header')
  await page.locator('.search-result').filter({ hasText: 'alpha note' }).click()
  await expect.poll(() => page.evaluate(() => window.documentContentSearchFixture.input().location.host?.kind)).toBe('note')
  const before = await page.evaluate(() => ({ text: window.documentContentSearchFixture.text(), history: window.documentContentSearchFixture.history().undo }))
  await replacement().fill('beta'); await page.getByRole('button', { name: /Replace all|全部替换/ }).click()
  await expect.poll(() => page.evaluate(() => window.documentContentSearchFixture.history().undo)).toBe(before.history + 1)
  await expect.poll(() => page.evaluate(() => window.documentContentSearchFixture.text().filter(value => value.includes('beta')).length)).toBe(3)
  await expect(query()).toBeFocused()
  await page.evaluate(() => window.documentContentSearchFixture.undo())
  assert.deepEqual(await page.evaluate(() => window.documentContentSearchFixture.text()), before.text)
  await page.evaluate(() => window.documentContentSearchFixture.redo())
  await expect.poll(() => page.evaluate(() => window.documentContentSearchFixture.text().filter(value => value.includes('beta')).length)).toBe(3)
}, 60000)

test('cancel and document replacement discard pending results while a later query can complete', async () => {
  await open(); await page.evaluate(() => window.documentContentSearchFixture.holdSearch()); await query().fill('alpha')
  await expect.poll(() => page.evaluate(() => window.documentContentSearchFixture.searchHeld())).toBe(true)
  await page.getByRole('button', { name: /取消查找/ }).click()
  await expect(page.getByText('查找已取消。', { exact: true })).toBeVisible()
  await page.evaluate(() => window.documentContentSearchFixture.releaseSearch())
  await query().fill('body'); await expect(count()).toHaveText('0 / 1')
  await query().fill('alpha'); await page.evaluate(() => window.documentContentSearchFixture.reopenOther())
  await expect(query()).toHaveCount(0)
  await open(); await query().fill('omega'); await expect(count()).toHaveText('0 / 1')
})

test('query composition prevents replacement and restores completed lookup with the active theme', async () => {
  await open(); await query().fill('alpha'); await expect(count()).toHaveText('0 / 1')
  const before = await page.evaluate(() => window.documentContentSearchFixture.history().undo)
  await query().evaluate(element => element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '中' })))
  await expect(page.getByRole('button', { name: /Replace all|全部替换/ })).toBeDisabled()
  await query().evaluate(element => element.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'Enter', isComposing: true })))
  assert.equal(await page.evaluate(() => window.documentContentSearchFixture.history().undo), before)
  await query().evaluate(element => element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '' })))
  await expect(count()).toHaveText('0 / 1')
  const light = await page.locator('.find-replace-toolbar').evaluate(element => getComputedStyle(element).backgroundColor)
  await page.evaluate(() => window.documentContentSearchFixture.dark(true))
  await expect.poll(() => page.locator('.find-replace-toolbar').evaluate(element => getComputedStyle(element).backgroundColor)).not.toBe(light)
})

test('detached history Canvas input stays readonly through typing, IME, paste, cut and content shortcuts', async () => {
  await page.evaluate(() => window.documentContentSearchFixture.preview(true))
  const input = page.locator('#preview .document-input-bridge').locator('textarea').or(page.locator('#preview textarea.document-input-bridge')).first()
  await expect(input).toHaveAttribute('readonly', '')
  const before = await page.evaluate(() => window.documentContentSearchFixture.previewSnapshot())
  await input.focus(); await page.keyboard.insertText('修改'); await page.keyboard.press('Backspace'); await page.keyboard.press('Control+b')
  await input.evaluate(element => {
    element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '中' }))
    element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '中文' }))
    element.dispatchEvent(new InputEvent('beforeinput', { bubbles: true, cancelable: true, inputType: 'insertText', data: 'X' }))
    const data = new DataTransfer(); data.setData('text/plain', '粘贴')
    element.dispatchEvent(new ClipboardEvent('paste', { bubbles: true, cancelable: true, clipboardData: data }))
    element.dispatchEvent(new ClipboardEvent('cut', { bubbles: true, cancelable: true, clipboardData: data }))
  })
  assert.deepEqual(await page.evaluate(() => window.documentContentSearchFixture.previewSnapshot()), before)
  assert.deepEqual(await page.evaluate(() => window.documentContentSearchFixture.previewCommands()), [])
})
