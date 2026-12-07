import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

// Deferred DOC-06 browser drafts. ClipboardEvent and CompositionEvent assertions
// cover event wiring only; system clipboard permissions and real Windows IME need separate acceptance.
const fixturePath = '/__document-table-workbench-test__'
const fixture = `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><title>Docs table contracts</title><style>body{margin:0}#app{height:100vh}</style></head><body><div id="app"></div><script type="module">
import 'antdv-next/dist/reset.css'
import 'antdv-next/dist/antd.css'
import { createApp, h, KeepAlive, ref, shallowRef } from 'vue'
import { cloneModel as cloneDocsFixtureModel } from '/packages/office-studio/src/domain/serialization'
import { createOfficeI18n as createDocsFixtureI18n } from '/packages/office-studio/src/i18n/office-i18n'
import { ConfigProvider, theme } from 'antdv-next'
import { OfficeStudio } from '/packages/office-studio/src/api/office-studio'
import { FDocument } from '/packages/office-studio/src/api/facade'
import { FDocumentTable } from '/packages/office-studio/src/api/document-tables'
import DocumentWorkbench from '/packages/office-studio/src/components/DocumentWorkbench.vue'
import { createBlankDocument } from '/packages/office-studio/src/domain/model'
import { blocksFromHtml, createParagraph, createRun, createTable, documentHtml, normalizeDocument, tableForBlock, runText } from '/packages/office-studio/src/features/document/model/document-model'
import { documentTableGrid } from '/packages/office-studio/src/features/document/model/document-table-grid'
import { documentSegmentIdForHost } from '/packages/office-studio/src/api/document-segments'
import { projectDocumentStoryBlocks } from '/packages/office-studio/src/features/document/model/document-story-blocks'
import { EMPTY_SECTION_HEADER_FOOTER } from '/packages/office-studio/src/features/document/services/section-header-footer'
import { createTextMeasurer, layoutDocument } from '/packages/office-studio/src/features/document/layout/document-layout'
import { sceneOffset } from '/packages/office-studio/src/features/document/rendering/document-scene'
const copy = value => cloneDocsFixtureModel(value)
const initial = createBlankDocument(); initial.id = 'table-browser'; initial.name = '表格行为草稿'
initial.page = { width: 620, height: 460, marginTop: 40, marginBottom: 40, marginLeft: 40, marginRight: 40 }
const block = createParagraph(); block.id = 'table'; block.type = 'table'; block.runs = []
const table = createTable(10, 3); table.columnWidths = [140, 140, 140]; table.headerRowCount = 1
table.style = { layout: 'fixed', width: 420, cellMargin: { top: 4, right: 4, bottom: 4, left: 4 } }
table.rows.forEach((row, r) => { row.id = 'row-' + r; row.height = r % 2 ? 74 : 54; row.heightRule = r % 2 ? 'atLeast' : 'exact'; row.allowSplit = r % 2 === 1
  row.cells.forEach((cell, c) => { cell.id = 'cell-' + r + '-' + c; cell.blocks = [createParagraph('R' + r + 'C' + c)]; cell.blocks[0].id = 'p-' + r + '-' + c
    cell.style.margin = { top: 3 + r, right: 4 + c, bottom: 5 + r, left: 6 + c }
    cell.style.borders = { top: { width: c + 1, color: c ? '#008800' : '#880000', style: c ? 'dash' : 'dot' } }
  })
})
table.columnTypes = { 2: { type: 'dropdown', dropdownOptions: [{ id: 'first', label: '同名', color: '#ff0000' }, { id: 'second', label: '同名', color: '#0000ff' }] } }
table.rows[0].cells[2].blocks[0].runs = [createRun('同名')]; table.rows[0].cells[2].style.selectedDropdownOptionId = 'first'
table.rows[1].cells[2].blocks[0].runs = [createRun('同名')]; table.rows[1].cells[2].style.selectedDropdownOptionId = 'first'
block.metadata = { table }; initial.blocks = [createParagraph('Before'), block, createParagraph('After')]; initial.blocks[0].id = 'before'; initial.blocks[2].id = 'after'
let studio = new OfficeStudio({ document: normalizeDocument(initial), currentUserId: 'editor' }); studio.activateDocument(initial.id)
const api = shallowRef(new FDocument(studio, initial.id)), model = shallowRef(api.value.getModel()), visible = ref(true), dark = ref(false), variant = ref('classic'), workbench = ref(), notices = [], commands = []
let unsubscribe, currentSegmentId = ''
function observe() {
  unsubscribe?.()
  const changed = studio.events.addEvent('ContentChanged', event => { if (event.unitId === api.value.id) model.value = api.value.getModel() })
  const executed = studio.events.addEvent('CommandExecuted', event => { if (event.unitId === api.value.id && event.kind === 'document') commands.push(event.id) })
  unsubscribe = () => { changed.dispose(); executed.dispose() }
}
observe()
const tableApi = () => new FDocumentTable(api.value, 'table', currentSegmentId)
function geometry(row, column, page) {
  const layout = workbench.value.$refs.canvasRef.getLayout(), scroll = document.querySelector('.document-scroll'), bounds = scroll.getBoundingClientRect()
  const owner = documentTableGrid(tableApi().getSource()).cellAt(row, column)
  const host = currentSegmentId ? api.value.getSegmentHost(currentSegmentId) : undefined
  const cells = host ? (layout.auxiliaryContent ?? []).filter(content => content.host.kind === host.kind && content.host.story === host.story && content.host.sectionId === host.sectionId).flatMap(content => content.cells) : layout.cells
  const cell = cells.find(cell => cell.cellId === owner.cell.id && (page === undefined ? !cell.repeatedHeader : cell.page === page))
  if (!cell) throw new Error('Missing fixture cell')
  scroll.scrollTop = Math.max(0, cell.y - 100); scroll.dispatchEvent(new Event('scroll'))
  const visible = cell.clip ? { x: Math.max(cell.x, cell.clip.x), y: Math.max(cell.y, cell.clip.y), width: Math.min(cell.x + cell.width, cell.clip.x + cell.clip.width) - Math.max(cell.x, cell.clip.x), height: Math.min(cell.y + cell.height, cell.clip.y + cell.clip.height) - Math.max(cell.y, cell.clip.y) } : cell
  const offset = sceneOffset(layout, { width: scroll.clientWidth, height: scroll.clientHeight, scrollTop: scroll.scrollTop, scrollLeft: scroll.scrollLeft, zoom: 100 })
  return { x: bounds.left + offset.x + visible.x + visible.width / 2, y: bounds.top + offset.y + visible.y + visible.height / 2 }
}
window.documentTableFixture = {
  ready: () => { const state = workbench.value?.$.setupState; return state?.footerLayoutPublication?.complete === true && state.footerLayoutPublication.source === state.model },
  snapshot: () => copy(model.value), commands: () => commands.filter(id => !id.startsWith('doc.operation.')), notices: () => [...notices], point: geometry,
  history: () => ({ undo: studio.editor.history.units[api.value.id]?.undo.length ?? 0, redo: studio.editor.history.units[api.value.id]?.redo.length ?? 0 }),
  select: range => tableApi().selectRange(range),
  hostSource: () => copy(tableApi().getSource()),
  hostTables: () => api.value.getTables(currentSegmentId).map(table => ({ id: table.getId(), source: copy(table.getSource()) })),
  hostFragments: () => {
    const layout = layoutDocument(model.value, createTextMeasurer())
    return copy((layout.auxiliaryContent ?? []).flatMap(content => content.tableFragments))
  },
  hostSetup: (story, isDark, ribbonLayout) => {
    const next = copy(initial), source = copy(next.blocks.find(block => block.id === 'table'))
    source.metadata.table.rows = source.metadata.table.rows.slice(0, 3)
    source.metadata.table.rows.forEach(row => { row.height = 36; row.heightRule = 'exact'; row.cells = row.cells.slice(0, 2) })
    source.metadata.table.columnWidths = [140, 140]; source.metadata.table.style.width = 280; delete source.metadata.table.columnTypes
    next.page = { width: 620, height: 800, marginTop: 220, marginBottom: 220, marginLeft: 40, marginRight: 40 }
    const first = createParagraph('Body untouched'), tail = createParagraph('Second page untouched'); first.id = 'host-body'; tail.id = 'host-tail'
    next.blocks = [first, { ...createParagraph(), id: 'host-break', type: 'pageBreak', runs: [] }, tail]
    const projected = projectDocumentStoryBlocks({ blocks: [source], runs: [], paragraphs: [] })
    next.sectionHeaderFooters = { first: { ...EMPTY_SECTION_HEADER_FOOTER, differentFirstPage: story.startsWith('firstPage'), differentOddEven: story.startsWith('evenPage'),
      [story]: projected.text, storyContent: { [story]: projected.content } } }
    const noteKind = ['footnote', 'endnote'].includes(story) ? story : undefined
    if (noteKind) {
      next.page.marginTop = 40; next.page.marginBottom = 40
      const reference = createRun('1'); reference.metadata = { note: { type: noteKind, noteId: 'geometry-note' } }; first.runs.push(reference)
      next.sectionHeaderFooters = undefined
      source.metadata.table.columnWidths = []; delete source.metadata.table.style.width
      source.metadata.table.rows.forEach(row => row.cells.forEach(cell => { cell.style.margin = { top: 8, right: 8, bottom: 8, left: 8 } }))
      if (noteKind === 'endnote') next.blocks[1] = { ...next.blocks[1], type: 'sectionBreak', sectionBreak: { type: 'nextPage', setup: { width: 520, columnCount: 2, columnGap: 20 } } }
      const noteContent = projectDocumentStoryBlocks({ blocks: [source], runs: [], paragraphs: [] }, 'display').content
      next[noteKind === 'footnote' ? 'footnotes' : 'endnotes'] = { 'geometry-note': { id: 'geometry-note', text: '', referenceBlockId: first.id, referenceRunId: reference.id, content: noteContent } }
      next.noteSettings = { [noteKind]: noteKind === 'footnote' ? { columnCount: 3 } : { position: 'docEnd' } }
    }
    unsubscribe?.(); studio.dispose(); studio = new OfficeStudio({ document: next, currentUserId: 'editor' }); studio.activateDocument(next.id)
    api.value = new FDocument(studio, next.id); model.value = api.value.getModel(); observe()
    const host = noteKind ? { kind: 'note', noteKind, noteId: 'geometry-note' } : { kind: 'story', sectionId: 'first', story }
    currentSegmentId = documentSegmentIdForHost(model.value, host); dark.value = isDark; studio.toggleDarkMode(isDark); variant.value = ribbonLayout
    return { segmentId: currentSegmentId, body: copy(model.value.blocks), expectedNestedWidth: noteKind === 'footnote' ? 58 : noteKind === 'endnote' ? 89 : undefined }
  },
  permission: rules => { api.value.setPermissionRules(rules) },
  selectText: (row, column, offset = 0) => { const source = tableApi().getSource(), owner = documentTableGrid(source).cellAt(row, column), paragraph = owner.cell.blocks[0]; api.value.setInputSelection({ anchor: { blockId: 'table', row: owner.row, col: owner.cellIndex, cellBlockId: paragraph.id, offset }, focus: { blockId: 'table', row: owner.row, col: owner.cellIndex, cellBlockId: paragraph.id, offset } }, undefined, currentSegmentId ? api.value.getSegmentHost(currentSegmentId) : undefined) },
  appearance: (isDark, layout) => { dark.value = isDark; studio.toggleDarkMode(isDark); variant.value = layout },
  show: value => { visible.value = value },
  scrollTo: (row, column) => { const layout = layoutDocument(model.value, createTextMeasurer()), source = tableForBlock(model.value.blocks.find(block => block.id === 'table')), owner = documentTableGrid(source).cellAt(row, column), cell = layout.cells.find(cell => cell.cellId === owner.cell.id && !cell.repeatedHeader), scroll = document.querySelector('.document-scroll'); scroll.scrollTop = Math.max(0, cell.y - 100); scroll.dispatchEvent(new Event('scroll')) },
  clipboard: (type, text = '', html = '') => { const input = document.querySelector('.document-input-bridge textarea') ?? document.querySelector('textarea.document-input-bridge'), data = new DataTransfer(); if (text) data.setData('text/plain', text); if (html) data.setData('text/html', html); const event = new ClipboardEvent(type, { clipboardData: data, bubbles: true, cancelable: true }); input.dispatchEvent(event); return { prevented: event.defaultPrevented, text: data.getData('text/plain'), html: data.getData('text/html') } },
  htmlRoundtrip: html => { const blocks = blocksFromHtml(html), first = tableForBlock(blocks[0]); const serialized = documentHtml({ ...model.value, blocks }); const reopened = blocksFromHtml(serialized); return { source: copy(first), html: serialized, reopened: copy(tableForBlock(reopened[0])) } },
  saveReopen: () => { const saved = copy(api.value.saveModel()); unsubscribe?.(); studio.dispose(); studio = new OfficeStudio({ document: saved, currentUserId: 'editor' }); studio.toggleDarkMode(dark.value); studio.activateDocument(saved.id); api.value = new FDocument(studio, saved.id); model.value = api.value.getModel(); observe(); return copy(model.value) },
}
  const app = createApp({ render: () => h(ConfigProvider, { theme: { algorithm: dark.value ? theme.darkAlgorithm : theme.defaultAlgorithm, token: { colorPrimary: '#3064c7' } } }, { default: () => h(KeepAlive, { max: 2 }, { default: () => visible.value ? h(DocumentWorkbench, { ref: workbench, key: 'workbench', modelValue: model.value, documentApi: api.value, canUndo: studio.editor.canUndo, canRedo: studio.editor.canRedo, ribbonVariant: variant.value,
  'onUpdate:modelValue': value => { model.value = value }, onUndo: () => api.value.undo(), onRedo: () => api.value.redo(), onNotify: message => notices.push(message) }) : h('div', { key: 'away', class: 'fixture-away' }, '工作台暂时隐藏') }) }) })
app.use(createDocsFixtureI18n()).mount('#app')
window.addEventListener('pagehide', () => { unsubscribe?.(); app.unmount(); studio.dispose() }, { once: true })
</script></body></html>`

let server, browser, page, baseURL, errors
beforeAll(async () => {
  server = await createServer({ configFile: false, optimizeDeps: { entries: ['packages/office-studio/src/components/DocumentWorkbench.vue'], include: ['vue', 'pinia', 'antdv-next'] }, cacheDir: 'node_modules/.vite-docs/' + fixturePath.slice(1), root: process.cwd(), plugins: [vue(), {
    name: 'document-table-workbench-fixture',
    configureServer(vite) { vite.middlewares.use(fixturePath, async (_req, res, next) => { try { res.setHeader('Content-Type', 'text/html; charset=utf-8'); res.end(await vite.transformIndexHtml(fixturePath, fixture)) } catch (error) { next(error) } }) },
  }], server: { host: '127.0.0.1', port: 0, hmr: false }, logLevel: 'error' })
  await server.listen()
  const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('Vite did not allocate an HTTP port')
  baseURL = 'http://127.0.0.1:' + address.port + fixturePath
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => { errors = []; page = await browser.newPage({ viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1.25 }); page.on('pageerror', error => errors.push(error.message)); await page.goto(baseURL, { waitUntil: 'commit', timeout: 90_000 }); await page.waitForFunction(() => !!window.documentTableFixture, undefined, { timeout: 90_000 }); await expect(page.locator('textarea.document-input-bridge, .document-input-bridge textarea')).toBeAttached({ timeout: 90_000 }) }, 120_000)

afterEach(async () => { await page?.close(); assert.deepEqual(errors, []) })

const rect = (startRow, startColumn, endRow = startRow, endColumn = startColumn) => ({ startRow, endRow, startColumn, endColumn })
const snapshot = () => page.evaluate(() => window.documentTableFixture.snapshot())
const history = () => page.evaluate(() => window.documentTableFixture.history())
const selected = range => page.evaluate(range => window.documentTableFixture.select(range), range)
async function hoverCell(row = 0, column = 0, pageIndex) { await page.waitForFunction(() => window.documentTableFixture.ready()); const point = await page.evaluate(({ row, column, pageIndex }) => window.documentTableFixture.point(row, column, pageIndex), { row, column, pageIndex }); await page.mouse.move(point.x, point.y); return point }
async function contextProperty(title, row = 0, column = 0) { const point = await hoverCell(row, column); await page.mouse.click(point.x, point.y, { button: 'right' }); await page.getByRole('menuitem', { name: title, exact: true }).click(); return page.getByRole('dialog') }
const rowSource = document => document.blocks.find(block => block.id === 'table').metadata.table

test.each([[false, 'classic', 'permission'], [true, 'grid', 'permission'], [false, 'classic', 'composition'], [true, 'grid', 'composition']])('the table insert dialog follows live disabled state in dark %s, %s, %s', async (dark, variant, trigger) => {
  await page.evaluate(({ dark, variant }) => window.documentTableFixture.appearance(dark, variant), { dark, variant })
  await page.evaluate(() => window.documentTableFixture.selectText(0, 0, 2))
  await page.getByRole('tab', { name: /^插\s*入$/ }).click()
  await page.locator('[data-ribbon-item="doc-table"]:visible button, .ribbon-grid-group:not(.is-hidden) [data-ribbon-item="doc-table"] button').click()
  await page.getByRole('menuitem', { name: '插入表格', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '插入表格', exact: true })
  await dialog.getByRole('switch', { name: '指定表格宽度', exact: true }).click()
  await dialog.getByLabel('表格宽度（px）', { exact: true }).fill('600')
  const input = page.locator('textarea.document-input-bridge, .document-input-bridge textarea')
  if (trigger === 'permission') await page.evaluate(() => window.documentTableFixture.permission([{ id: 'insert-denied', scope: 'document', action: 'edit', effect: 'deny', userIds: [] }]))
  if (trigger === 'composition') await input.dispatchEvent('compositionstart', { data: '' })
  const before = await snapshot(), beforeHistory = await history(), beforeCommands = await page.evaluate(() => window.documentTableFixture.commands())
  for (const field of ['行数', '列数', '表格宽度（px）', '最小行高（px）', '重复表头行数']) await expect(dialog.getByLabel(field, { exact: true })).toBeDisabled()
  for (const field of ['指定表格宽度', '合并首行为标题']) await expect(dialog.getByRole('switch', { name: field, exact: true })).toBeDisabled()
  await expect(dialog.getByRole('textbox', { name: '初始数据（制表符分列，换行分行）', exact: true })).toBeDisabled()
  await expect(dialog.getByRole('button', { name: /^插\s*入$/ })).toBeDisabled()
  await expect(dialog.getByRole('button', { name: /^取\s*消$/ })).toBeEnabled()
  await expect(dialog.getByRole('status')).toHaveCount(0)
  await dialog.locator('form').dispatchEvent('submit', { bubbles: true, cancelable: true })
  await expect(dialog).toBeVisible()
  assert.deepEqual(await snapshot(), before)
  assert.deepEqual(await history(), beforeHistory)
  assert.deepEqual(await page.evaluate(() => window.documentTableFixture.commands()), beforeCommands)
  if (trigger === 'permission') await page.evaluate(() => window.documentTableFixture.permission([]))
  if (trigger === 'composition') await input.dispatchEvent('compositionend', { data: '' })
  await expect(dialog.getByLabel('表格宽度（px）', { exact: true })).toBeEnabled()
  await expect(dialog.getByLabel('表格宽度（px）', { exact: true })).toHaveValue('600')
  await expect(dialog.getByRole('button', { name: /^插\s*入$/ })).toBeEnabled()
  const recovered = await snapshot(), recoveredHistory = await history()
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(dialog).toBeHidden()
  assert.deepEqual(await snapshot(), recovered)
  assert.deepEqual(await history(), recoveredHistory)
})

test.each([[false, 'classic', 'composition'], [true, 'grid', 'composition'], [false, 'classic', 'deactivation'], [true, 'grid', 'deactivation']])('table context and delayed content callbacks follow the workbench input session in dark %s, %s, %s', async (dark, variant, trigger) => {
  await page.evaluate(({ dark, variant }) => window.documentTableFixture.appearance(dark, variant), { dark, variant })
  await page.evaluate(() => window.documentTableFixture.selectText(0, 0, 2))
  const input = page.locator('textarea.document-input-bridge, .document-input-bridge textarea')
  await input.focus()
  await page.getByRole('tab', { name: /^表\s*格$/ }).click()
  const ribbon = await page.locator('[data-testid="workbench-ribbon"]').elementHandle()
  const point = await hoverCell()
  await page.mouse.click(point.x, point.y, { button: 'right' })
  const insertRow = page.getByRole('menuitem', { name: '在上方插入行', exact: true })
  await expect(insertRow).toBeEnabled()
  const before = await snapshot(), beforeHistory = await history(), beforeCommands = await page.evaluate(() => window.documentTableFixture.commands())
  if (trigger === 'composition') await input.dispatchEvent('compositionstart', { data: '' })
  if (trigger === 'deactivation') {
    await page.evaluate(() => window.documentTableFixture.show(false))
    await expect(page.locator('.fixture-away')).toBeVisible()
  }
  await expect.poll(() => ribbon.evaluate(element => element.__vueParentComponent.props.tabs
    .flatMap(tab => tab.groups).flatMap(group => group.items)
    .filter(item => ['doc-table-background', 'doc-table-border-color', 'doc-table-border-width', 'doc-table-border-style', 'doc-table-insert', 'doc-table-delete'].includes(item.id))
    .map(item => item.disabled))).toEqual([true, true, true, true, true, true])
  if (trigger === 'composition') {
    for (const name of ['在上方插入行', '在下方插入行', '在左侧插入列', '在右侧插入列', '删除所选行', '删除所选列', '删除表格', '行高与跨页', '单元格边距']) {
      await expect(page.getByRole('menuitem', { name, exact: true })).toBeDisabled()
    }
  }
  await ribbon.evaluate(element => {
    const range = { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }
    element.__vueParentComponent.emit('execute', 'doc.command.create-table', { rowCount: 2, colCount: 2 })
    element.__vueParentComponent.emit('execute', 'doc.command.insert-table', { rows: 2, cols: 2 })
    element.__vueParentComponent.emit('execute', 'doc.command.table-insert-row', { tableId: 'table', range, row: 0, position: 'before', count: 1 })
    element.__vueParentComponent.emit('execute', 'doc.command.table-set-background', { tableId: 'table', range, color: '#123456' })
  })
  assert.deepEqual(await snapshot(), before)
  assert.deepEqual(await history(), beforeHistory)
  assert.deepEqual(await page.evaluate(() => window.documentTableFixture.commands()), beforeCommands)
  if (trigger === 'composition') await input.dispatchEvent('compositionend', { data: '' })
  if (trigger === 'deactivation') {
    await page.evaluate(() => window.documentTableFixture.show(true))
    await expect(page.locator('.fixture-away')).toBeHidden()
  }
  await expect.poll(() => ribbon.evaluate(element => element.__vueParentComponent.props.tabs
    .flatMap(tab => tab.groups).flatMap(group => group.items)
    .filter(item => ['doc-table-background', 'doc-table-border-color', 'doc-table-border-width', 'doc-table-border-style', 'doc-table-insert', 'doc-table-delete'].includes(item.id))
    .map(item => item.disabled))).toEqual([false, false, false, false, false, false])
  await input.focus()
  await hoverCell()
  await page.mouse.click(point.x, point.y, { button: 'right' })
  await expect(insertRow).toBeEnabled()
  await insertRow.click()
  await expect.poll(async () => rowSource(await snapshot()).rows.length).toBe(11)
  assert.equal(rowSource(await snapshot()).rows[1].cells[0].id, rowSource(before).rows[0].cells[0].id)
  assert.deepEqual(await history(), { undo: beforeHistory.undo + 1, redo: 0 })
  await expect(input).toBeFocused()
  await input.press('Control+z')
  await expect.poll(async () => (await snapshot()).blocks).toEqual(before.blocks)
  await input.press('Control+y')
  await expect.poll(async () => rowSource(await snapshot()).rows.length).toBe(11)
  const edited = await snapshot()
  await page.evaluate(() => window.documentTableFixture.saveReopen())
  await expect.poll(async () => (await snapshot()).blocks).toEqual(edited.blocks)
  assert.deepEqual(await history(), { undo: 0, redo: 0 })
})

test.each([
  [false, 'classic', 'table', '表格属性', '表格宽度（px）', '500'],
  [true, 'grid', 'table', '表格属性', '表格宽度（px）', '500'],
  [false, 'classic', 'row', '行高与跨页', '行高（px）', '90'],
  [true, 'grid', 'row', '行高与跨页', '行高（px）', '90'],
  [false, 'classic', 'cell', '单元格边距', '左内边距（px）', '12'],
  [true, 'grid', 'cell', '单元格边距', '左内边距（px）', '12'],
  [false, 'classic', 'background', '单元格背景', '', ''],
  [true, 'grid', 'background', '单元格背景', '', ''],
])('table property drafts disable explicit controls and resume in dark %s, %s, %s', async (dark, variant, kind, title, field, value) => {
  for (const trigger of ['composition', 'deactivation']) {
    await page.goto(baseURL)
    await page.evaluate(({ dark, variant }) => { window.documentTableFixture.appearance(dark, variant); window.documentTableFixture.selectText(0, 0, 2) }, { dark, variant })
    const dialog = await contextProperty(title)
    if (kind === 'table') await dialog.getByRole('switch', { name: '更改表格背景', exact: true }).click()
    if (kind === 'table' || kind === 'background') {
      await dialog.locator('.ant-color-picker-trigger').click()
      await page.locator('.ant-color-picker-hex-input input, input.ant-color-picker-hex-input').fill('123456')
      await dialog.locator('.ant-modal-header').click()
    }
    if (field) await dialog.getByLabel(field, { exact: true }).fill(value)
    const controls = await dialog.locator(kind === 'table' || kind === 'background' ? '.ant-color-picker-trigger' : '.ant-input-number-input').elementHandles()
    assert.equal(controls.length, kind === 'cell' ? 4 : 1)
    const input = await page.locator('textarea.document-input-bridge, .document-input-bridge textarea').elementHandle()
    const form = await dialog.locator('form').elementHandle()
    const apply = await dialog.getByRole('button', { name: /^应\s*用$/ }).elementHandle()
    const cancel = await dialog.getByRole('button', { name: /^取\s*消$/ }).elementHandle()
    await expect(dialog.getByRole('button', { name: /^应\s*用$/ })).toBeEnabled()
    const before = await snapshot(), beforeHistory = await history(), beforeCommands = await page.evaluate(() => window.documentTableFixture.commands())
    if (trigger === 'composition') await input.dispatchEvent('compositionstart', { data: '' })
    if (trigger === 'deactivation') {
      await page.evaluate(() => window.documentTableFixture.show(false))
      await expect(page.locator('.fixture-away')).toBeVisible()
    }
    for (const control of controls) await expect.poll(() => control.evaluate(element => element instanceof HTMLInputElement ? element.disabled : element.classList.contains('ant-color-picker-trigger-disabled'))).toBe(true)
    await expect.poll(() => apply.evaluate(element => element.disabled)).toBe(true)
    await expect.poll(() => cancel.evaluate(element => element.disabled)).toBe(false)
    await form.dispatchEvent('submit', { bubbles: true, cancelable: true })
    assert.deepEqual(await snapshot(), before)
    assert.deepEqual(await history(), beforeHistory)
    assert.deepEqual(await page.evaluate(() => window.documentTableFixture.commands()), beforeCommands)
    if (trigger === 'composition') await input.dispatchEvent('compositionend', { data: '' })
    if (trigger === 'deactivation') {
      await page.evaluate(() => window.documentTableFixture.show(true))
      await expect(page.locator('.fixture-away')).toBeHidden()
    }
    for (const control of controls) await expect.poll(() => control.evaluate(element => element instanceof HTMLInputElement ? element.disabled : element.classList.contains('ant-color-picker-trigger-disabled'))).toBe(false)
    await expect(dialog.getByRole('button', { name: /^应\s*用$/ })).toBeEnabled()
    await dialog.getByRole('button', { name: /^应\s*用$/ }).click()
    await expect(dialog).toBeHidden()
    const edited = await snapshot()
    assert.notDeepEqual(edited.blocks, before.blocks)
    assert.deepEqual(await history(), { undo: beforeHistory.undo + 1, redo: 0 })
    await expect(page.locator('textarea.document-input-bridge, .document-input-bridge textarea')).toBeFocused()
    await page.locator('textarea.document-input-bridge, .document-input-bridge textarea').press('Control+z')
    await expect.poll(async () => (await snapshot()).blocks).toEqual(before.blocks)
    await page.locator('textarea.document-input-bridge, .document-input-bridge textarea').press('Control+y')
    await expect.poll(async () => (await snapshot()).blocks).toEqual(edited.blocks)
    await page.evaluate(() => window.documentTableFixture.saveReopen())
    await expect.poll(async () => (await snapshot()).blocks).toEqual(edited.blocks)
  }
})

test.each([[false, 'classic', 'composition'], [true, 'grid', 'composition'], [false, 'classic', 'deactivation'], [true, 'grid', 'deactivation']])('delayed table UI operations guard sessions and keep the readonly floating preference in dark %s, %s, %s', async (dark, variant, trigger) => {
  await page.evaluate(({ dark, variant }) => { window.documentTableFixture.appearance(dark, variant); window.documentTableFixture.selectText(0, 0, 2) }, { dark, variant })
  const input = page.locator('textarea.document-input-bridge, .document-input-bridge textarea')
  await input.focus()
  const ribbon = await page.locator('[data-testid="workbench-ribbon"]').elementHandle()
  const before = await snapshot(), beforeHistory = await history(), beforeCommands = await page.evaluate(() => window.documentTableFixture.commands())
  if (trigger === 'composition') await input.dispatchEvent('compositionstart', { data: '' })
  if (trigger === 'deactivation') {
    await page.evaluate(() => window.documentTableFixture.show(false))
    await expect(page.locator('.fixture-away')).toBeVisible()
  }
  await ribbon.evaluate(element => {
    element.__vueParentComponent.emit('execute', 'doc.operation.open-table-properties', { tableId: 'table', range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }, kind: 'row' })
    element.__vueParentComponent.emit('execute', 'doc.operation.create-table')
    element.__vueParentComponent.emit('execute', 'doc.operation.open-table')
    element.__vueParentComponent.emit('execute', 'doc.operation.toggle-table-floating-toolbar')
  })
  await expect.poll(() => ribbon.evaluate(element => element.__vueParentComponent.props.tabs.flatMap(tab => tab.groups).flatMap(group => group.items).find(item => item.id === 'doc-table-floating-toolbar').activated)).toBe(trigger === 'composition')
  assert.deepEqual(await snapshot(), before)
  assert.deepEqual(await history(), beforeHistory)
  assert.deepEqual(await page.evaluate(() => window.documentTableFixture.commands()), beforeCommands)
  if (trigger === 'composition') await input.dispatchEvent('compositionend', { data: '' })
  if (trigger === 'deactivation') {
    await page.evaluate(() => window.documentTableFixture.show(true))
    await expect(page.locator('.fixture-away')).toBeHidden()
  }
  await expect(page.getByRole('dialog')).toHaveCount(0)
  await ribbon.evaluate(element => element.__vueParentComponent.emit('execute', 'doc.operation.create-table'))
  const dialog = page.getByRole('dialog', { name: '插入表格', exact: true })
  await expect(dialog).toBeVisible()
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
  await page.evaluate(() => window.documentTableFixture.permission([{ id: 'readonly-floating', scope: 'document', action: 'edit', effect: 'deny', userIds: [] }]))
  const readonly = await snapshot(), readonlyHistory = await history(), readonlyCommands = await page.evaluate(() => window.documentTableFixture.commands())
  await ribbon.evaluate(element => {
    element.__vueParentComponent.emit('execute', 'doc.operation.create-table')
    element.__vueParentComponent.emit('execute', 'doc.operation.open-table')
    element.__vueParentComponent.emit('execute', 'doc.operation.toggle-table-floating-toolbar')
  })
  await expect(page.getByRole('dialog')).toHaveCount(0)
  await expect.poll(() => ribbon.evaluate(element => element.__vueParentComponent.props.tabs.flatMap(tab => tab.groups).flatMap(group => group.items).find(item => item.id === 'doc-table-floating-toolbar').activated)).toBe(trigger !== 'composition')
  assert.deepEqual(await snapshot(), readonly)
  assert.deepEqual(await history(), readonlyHistory)
  assert.deepEqual(await page.evaluate(() => window.documentTableFixture.commands()), readonlyCommands)
})

test('row and column handles select real structural ranges and insert dots create one history item', async () => {
  await selected(rect(0, 0)); await hoverCell()
  await page.getByRole('button', { name: '选择第 1 列', exact: true }).first().click()
  await expect(page.getByRole('tab', { name: /^表\s*格$/ })).toBeVisible()
  const before = await snapshot()
  await hoverCell()
  await page.getByRole('button', { name: '在第 1 行上方插入', exact: true }).first().click()
  await expect.poll(async () => rowSource(await snapshot()).rows.length).toBe(11)
  assert.equal((await history()).undo, 1)
  assert.equal(rowSource(await snapshot()).rows[1].cells[0].id, rowSource(before).rows[0].cells[0].id)
})

test('resize previews defer publication, commit once, and Escape cancels a later drag', async () => {
  await selected(rect(0, 0)); await hoverCell()
  const source = rowSource(await snapshot()), button = page.getByRole('button', { name: '调整第 1 列宽度', exact: true }).first(), box = await button.boundingBox()
  await page.mouse.move(box.x + box.width / 2, box.y + 30); await page.mouse.down(); await page.mouse.move(box.x + box.width / 2 + 30, box.y + 30, { steps: 5 })
  assert.deepEqual(rowSource(await snapshot()).columnWidths, source.columnWidths)
  await page.mouse.up()
  await expect.poll(async () => rowSource(await snapshot()).columnWidths[0]).toBe(source.columnWidths[0] + 30)
  assert.equal((await history()).undo, 1)
  await hoverCell()
  const second = await button.boundingBox(), saved = await snapshot()
  await page.mouse.move(second.x + second.width / 2, second.y + 30); await page.mouse.down(); await page.mouse.move(second.x + 50, second.y + 30, { steps: 4 }); await page.keyboard.press('Escape'); await page.mouse.up()
  assert.deepEqual(await snapshot(), saved); assert.equal((await history()).undo, 1)
})

test('dragging at the viewport edge scrolls across pages and cancellation retains the table model', async () => {
  await selected(rect(0, 0, 0, 2)); await hoverCell()
  const before = await snapshot(), handle = await page.getByRole('button', { name: '移动第 1 行', exact: true }).first().boundingBox(), viewport = await page.locator('.document-scroll').boundingBox()
  const scrollTop = await page.locator('.document-scroll').evaluate(element => element.scrollTop)
  await page.mouse.move(handle.x + handle.width / 2, handle.y + handle.height / 2); await page.mouse.down(); await page.mouse.move(viewport.x + viewport.width / 2, viewport.y + viewport.height - 5, { steps: 10 })
  await expect.poll(() => page.locator('.document-scroll').evaluate(element => element.scrollTop)).toBeGreaterThan(scrollTop)
  await page.keyboard.press('Escape'); await page.mouse.up()
  assert.deepEqual(await snapshot(), before)
})

test('a row move across physical pages preserves paragraph IDs and creates one content transaction', async () => {
  await selected(rect(1, 0, 1, 2)); await hoverCell(1, 0)
  const before = rowSource(await snapshot()), handle = await page.getByRole('button', { name: '移动第 2 行', exact: true }).first().boundingBox()
  await page.mouse.move(handle.x + handle.width / 2, handle.y + handle.height / 2); await page.mouse.down()
  await page.evaluate(() => window.documentTableFixture.scrollTo(7, 0))
  const point = await page.evaluate(() => window.documentTableFixture.point(7, 0))
  await page.mouse.move(point.x, point.y + 10, { steps: 8 }); await page.mouse.up()
  await expect.poll(async () => rowSource(await snapshot()).rows[1].id).not.toBe(before.rows[1].id)
  const moved = rowSource(await snapshot()).rows.find(row => row.id === before.rows[1].id)
  assert.deepEqual(moved.cells.map(cell => cell.blocks[0].id), before.rows[1].cells.map(cell => cell.blocks[0].id))
  assert.equal((await history()).undo, 1)
})

test('mixed row and cell properties edit only the changed field and return focus to the input bridge', async () => {
  await selected(rect(0, 0, 1, 1))
  const before = rowSource(await snapshot()), dialog = await contextProperty('行高与跨页')
  await expect(dialog.getByLabel('行高（px）', { exact: true })).toHaveAttribute('placeholder', '混合值（保持）')
  await expect(dialog.getByText('混合值（保持）', { exact: true })).toBeVisible()
  await dialog.getByLabel('行高（px）', { exact: true }).fill('90')
  await dialog.getByRole('button', { name: /^应\s*用$/ }).click()
  await expect(dialog).toBeHidden()
  assert.deepEqual(rowSource(await snapshot()).rows.slice(0, 2).map(row => [row.height, row.heightRule, row.allowSplit]), before.rows.slice(0, 2).map(row => [90, row.heightRule, row.allowSplit]))
  await expect(page.locator('textarea.document-input-bridge, .document-input-bridge textarea')).toBeFocused()
  await selected(rect(0, 0, 1, 1))
  const marginDialog = await contextProperty('单元格边距')
  await marginDialog.getByLabel('左内边距（px）', { exact: true }).fill('12')
  await marginDialog.getByRole('button', { name: /^应\s*用$/ }).click()
  const result = rowSource(await snapshot())
  for (let r = 0; r < 2; r++) for (let c = 0; c < 2; c++) assert.deepEqual(result.rows[r].cells[c].style.margin, { ...before.rows[r].cells[c].style.margin, left: 12 })
})

test('duplicate dropdown labels retain option IDs and theme changes keep the ant overlay interactive', async () => {
  await selected(rect(1, 2)); await hoverCell(1, 2)
  await page.locator('.table-cell-choice-action').filter({ has: page.getByRole('combobox', { name: '第 2 行下拉选项，当前 同名', exact: true }) }).click()
  await page.locator('.ant-select-dropdown:visible .ant-select-item-option-content').filter({ hasText: /^同\s*名$/ }).nth(1).click()
  await expect.poll(async () => rowSource(await snapshot()).rows[1].cells[2].style.selectedDropdownOptionId).toBe('second')
  const before = await snapshot(), handle = page.getByRole('button', { name: '选择整个表格', exact: true }).first()
  const light = await handle.evaluate(element => getComputedStyle(element).backgroundColor)
  await page.evaluate(() => window.documentTableFixture.appearance(true, 'grid')); await hoverCell(0, 2)
  await expect.poll(() => handle.evaluate(element => getComputedStyle(element).backgroundColor)).not.toBe(light)
  await handle.click(); await expect(page.getByRole('tab', { name: /^表\s*格$/ })).toBeVisible()
  assert.deepEqual(await snapshot(), before)
})

test('table copy emits TSV and HTML and rich paste commits a merged table footprint with independent continuation text', async () => {
  await selected(rect(0, 0, 1, 1))
  const copied = await page.evaluate(() => window.documentTableFixture.clipboard('copy'))
  assert.equal(copied.prevented, true); assert.match(copied.text, /R0C0/); assert.match(copied.html, /<table/)
  const html = '<table><tbody><tr><td rowspan="2"><p>Owner</p><div data-office-table-continuation="v1" data-office-row-offset="1"><p>Continued</p></div></td><td><p>Right</p><table><tr><td><p>Nested</p></td></tr></table></td></tr><tr><td><p>Bottom</p></td></tr></tbody></table>'
  await selected(rect(0, 0)); await page.evaluate(html => window.documentTableFixture.clipboard('paste', '', html), html)
  await expect.poll(async () => rowSource(await snapshot()).rows[0].cells[0].rowSpan).toBe(2)
  const result = rowSource(await snapshot()), owner = result.rows[0].cells[0]
  assert.equal(owner.style.nativeContinuationContent[1].blocks[0].runs[0].text, 'Continued')
  assert.equal(owner.style.nativeContinuationContent[1].rowId, result.rows[1].id)
  assert.equal(result.rows[0].cells[1].blocks.some(block => block.type === 'table'), true)
  assert.equal((await history()).undo, 1)
  const saved = await page.evaluate(() => window.documentTableFixture.saveReopen())
  assert.deepEqual((await snapshot()).blocks, saved.blocks)
})

test('HTML rowspan zero, multiple paragraphs and wrapped nested content survive the HTML model roundtrip', async () => {
  const html = '<table><colgroup><col style="width:80px"><col style="width:120px"></colgroup><tbody><tr><td rowspan="0" style="padding-left:6px;border-top:2px dashed #123456"><div><p>A</p><p>B</p><table><tr><td>Nested</td></tr></table><p>C</p></div></td><td>D</td></tr><tr><td>E</td></tr></tbody></table>'
  const result = await page.evaluate(html => window.documentTableFixture.htmlRoundtrip(html), html)
  assert.equal(result.source.rows[0].cells[0].rowSpan, 2)
  assert.deepEqual(result.source.rows[0].cells[0].blocks.map(block => block.type), ['paragraph', 'paragraph', 'table', 'paragraph'])
  assert.deepEqual(result.reopened.columnWidths, [80, 120])
  assert.equal(result.reopened.rows[0].cells[0].style.margin.left, 6)
  assert.deepEqual(result.reopened.rows[0].cells[0].style.borders.top, result.source.rows[0].cells[0].style.borders.top)
})

test('disabled table handles retain their idle colors while hovered during composition in both themes', async () => {
  await page.addStyleTag({ content: '.table-overlay-handle, .table-overlay-resize { transition: none !important; }' })
  await page.evaluate(() => window.documentTableFixture.selectText(0, 0, 2))
  const input = page.locator('textarea.document-input-bridge, .document-input-bridge textarea')
  await input.focus()
  const before = await snapshot()
  await input.dispatchEvent('compositionstart', { data: '' })
  const handle = page.getByRole('button', { name: '在第 1 行上方插入', exact: true }).first()
  const resize = page.getByRole('button', { name: '调整第 1 列宽度', exact: true }).first()
  await expect(handle).toBeDisabled()
  await expect(resize).toBeDisabled()
  for (const dark of [false, true]) {
    await page.evaluate(value => window.documentTableFixture.appearance(value, 'classic'), dark)
    await page.mouse.move(1400, 800)
    const idle = await handle.evaluate(element => [getComputedStyle(element).color, getComputedStyle(element).borderColor])
    await handle.hover()
    await expect.poll(() => handle.evaluate(element => [getComputedStyle(element).color, getComputedStyle(element).borderColor])).toEqual(idle)
    await resize.hover()
    await expect.poll(() => resize.evaluate(element => getComputedStyle(element).backgroundColor)).toBe('rgba(0, 0, 0, 0)')
  }
  await input.dispatchEvent('compositionend', { data: '' })
  assert.deepEqual(await snapshot(), before)
  assert.deepEqual(await history(), { undo: 0, redo: 0 })
  assert.deepEqual(await page.evaluate(() => window.documentTableFixture.commands()), [])
})

test('synthetic composition in a cell produces one committed edit and restores the Canvas input focus', async () => {
  await page.evaluate(() => window.documentTableFixture.selectText(0, 0, 2))
  const input = page.locator('textarea.document-input-bridge, .document-input-bridge textarea'); await input.focus()
  await input.evaluate(element => { element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' })); element.dispatchEvent(new CompositionEvent('compositionupdate', { bubbles: true, data: '中' })); element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '中文' })) })
  await expect.poll(async () => rowSource(await snapshot()).rows[0].cells[0].blocks[0].runs.map(run => run.text).join('')).toBe('R0中文C0')
  assert.equal((await history()).undo, 1)
  await expect(input).toBeFocused()
})

// Batch 13: use the real shared workbench and Ant context menu in every story.
// Existing declarations above are not recounted as newly added drafts.
test.each(['header', 'footer', 'firstPageHeader', 'firstPageFooter', 'evenPageHeader', 'evenPageFooter']
  .flatMap(story => [[story, false, 'classic'], [story, true, 'grid']]))('%s scoped bulk deletion, undo, redo and public reopen in dark %s / %s', async (story, dark, variant) => {
  const setup = await page.evaluate(({ story, dark, variant }) => window.documentTableFixture.hostSetup(story, dark, variant), { story, dark, variant })
  await selected(rect(1, 0, 2, 1))
  const original = await page.evaluate(() => window.documentTableFixture.hostSource()), point = await hoverCell(1, 0)
  await page.mouse.click(point.x, point.y, { button: 'right' })
  await page.getByRole('menuitem', { name: '删除所选行', exact: true }).click()
  await expect.poll(() => page.evaluate(() => window.documentTableFixture.hostSource().rows.length)).toBe(1)
  assert.deepEqual((await snapshot()).blocks, setup.body)
  assert.deepEqual(await history(), { undo: 1, redo: 0 })
  const input = page.locator('textarea.document-input-bridge, .document-input-bridge textarea'); await expect(input).toBeFocused()
  await input.press('Control+z')
  await expect.poll(() => page.evaluate(() => window.documentTableFixture.hostSource())).toEqual(original)
  await input.press('Control+y')
  await expect.poll(() => page.evaluate(() => window.documentTableFixture.hostSource().rows.length)).toBe(1)
  const edited = await page.evaluate(() => window.documentTableFixture.hostSource())
  await page.evaluate(() => window.documentTableFixture.saveReopen())
  await expect.poll(() => page.evaluate(() => window.documentTableFixture.hostSource())).toEqual(edited)
  assert.deepEqual((await snapshot()).blocks, setup.body); assert.deepEqual(await history(), { undo: 0, redo: 0 })
})

// Batch 14: the real Ant insert dialog must not replace a note/cell width with
// the complete physical page width before submitting its ordinary command.
test.each([['footnote', false, 'classic'], ['footnote', true, 'grid'], ['endnote', false, 'classic'], ['endnote', true, 'grid']])('%s table insertion uses its actual note column and cell in dark %s / %s', async (story, dark, variant) => {
  const setup = await page.evaluate(({ story, dark, variant }) => window.documentTableFixture.hostSetup(story, dark, variant), { story, dark, variant })
  await page.evaluate(() => window.documentTableFixture.selectText(0, 0, 0))
  const before = await page.evaluate(() => window.documentTableFixture.hostTables())
  await page.getByRole('tab', { name: /^插\s*入$/ }).click()
  await page.locator('[data-ribbon-item="doc-table"]:visible button, .ribbon-grid-group:not(.is-hidden) [data-ribbon-item="doc-table"] button').click()
  await page.getByRole('menuitem', { name: '插入表格', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '插入表格', exact: true })
  await dialog.getByLabel('行数', { exact: true }).fill('1'); await dialog.getByLabel('列数', { exact: true }).fill('2')
  await dialog.getByRole('button', { name: /^插\s*入$/ }).click(); await expect(dialog).toBeHidden()
  const tables = await page.evaluate(() => window.documentTableFixture.hostTables()), inserted = tables.find(table => !before.some(previous => previous.id === table.id))
  assert.ok(inserted); assert.ok(Math.abs(inserted.source.columnWidths.reduce((sum, width) => sum + width, 0) - setup.expectedNestedWidth) < 1e-6)
  const fragments = await page.evaluate(() => window.documentTableFixture.hostFragments()), fragment = fragments.find(fragment => fragment.tableId === inserted.id)
  assert.ok(fragment); assert.ok(Math.abs(fragment.width - setup.expectedNestedWidth) < 1e-6)
  assert.deepEqual((await snapshot()).blocks, setup.body); assert.deepEqual(await history(), { undo: 1, redo: 0 })
  const input = page.locator('textarea.document-input-bridge, .document-input-bridge textarea'); await expect(input).toBeFocused()
  await input.press('Control+z'); await expect.poll(() => page.evaluate(() => window.documentTableFixture.hostTables().map(table => table.id))).toEqual(before.map(table => table.id))
  await input.press('Control+y'); await expect.poll(() => page.evaluate(id => window.documentTableFixture.hostTables().some(table => table.id === id), inserted.id)).toBe(true)
})
