import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { resolve } from 'node:path'
import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

// Deferred DOC-06 browser drafts. ClipboardEvent and CompositionEvent assertions
// cover event wiring only; system clipboard permissions and real Windows IME need separate acceptance.
const fixturePath = '/__document-table-workbench-test__'


let server, browser, page, baseURL, errors
beforeAll(async () => {
  const fixture = await readFile(new URL('./fixtures/document-table-workbench.html', import.meta.url), 'utf8')
  server = await createServer({ configFile: false, optimizeDeps: { entries: ['packages/office-studio/tests/fixtures/document-table-workbench.html'], include: ['vue', 'pinia', 'antdv-next'] }, cacheDir: 'node_modules/.vite-docs/' + fixturePath.slice(1), root: process.cwd(), plugins: [vue(), {
    name: 'document-table-workbench-fixture',
    configureServer(vite) { vite.middlewares.use(fixturePath, async (_req, res, next) => { try { res.setHeader('Content-Type', 'text/html; charset=utf-8'); res.end(await vite.transformIndexHtml(fixturePath, fixture)) } catch (error) { next(error) } }) },
  }], server: { host: '127.0.0.1', port: 0, hmr: false, watch: null }, logLevel: 'error' })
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
const tableContextItem = name => {
  const menu = page.locator('.document-context-menu:visible')
  if (name === '插入' || name === '删除') {
    return menu.locator('[data-menu-id$="doc.menu.table-' + (name === '插入' ? 'insert' : 'delete') + '"]').filter({ hasText: name })
  }
  return menu.getByRole('menuitem', { name, exact: true })
}
const rowSource = document => document.blocks.find(block => block.id === 'table').metadata.table
const textAnchorArtifacts = resolve('.codex-artifacts/validation-20261208-cont/docs-floating-table-text-office')
const floatingNotesArtifacts = resolve('.codex-artifacts/validation-20261208-cont/docs-floating-table-notes-office')
async function chooseProperty(dialog, label, option) {
  await dialog.getByRole('combobox', { name: label, exact: true }).click()
  await page.locator('.ant-select-dropdown:visible .ant-select-item-option-content').getByText(option, { exact: true }).click()
  await expect(page.locator('.ant-select-dropdown:visible')).toHaveCount(0)
}

async function verifyFloatingNativeReopen(bytes, expected, reportPath) {
  const reopened = await page.evaluate(bytes => window.documentTableFixture.nativeReopen(bytes), bytes)
  await writeFile(reportPath, JSON.stringify(reopened, null, 2), 'utf8')
  assert.deepEqual(reopened.summary.positioning, expected.positioning)
  assert.deepEqual(reopened.summary.body, expected.body)
  assert.deepEqual(reopened.summary.rows, expected.rows)
  assert.equal(reopened.summary.headerRows, expected.headerRows)
  assert.ok(Math.abs(reopened.summary.width - expected.width) <= 1 / 15)
  assert.equal(reopened.summary.columns.length, expected.columns.length)
  reopened.summary.columns.forEach((width, index) => assert.ok(Math.abs(width - expected.columns[index]) <= 1 / 15))
  await page.waitForFunction(() => window.documentTableFixture.ready())
  await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeVisible()
  return reopened
}

async function verifyFloatingTextAnchor(bytes, source, report) {
  const position = source.positioning
  const verticalTwips = Math.round(position.vertical.offset * 15)
  const expected = { ...source, positioning: { ...position, vertical: { anchor: 'text', offset: verticalTwips / 15 } } }
  const reopened = await verifyFloatingNativeReopen(bytes, expected, resolve(textAnchorArtifacts, report))
  assert.deepEqual(reopened.nativePositioning, {
    horzAnchor: 'page', vertAnchor: 'text', tblpX: '975', tblpY: String(verticalTwips),
    topFromText: '120', rightFromText: '150', bottomFromText: '180', leftFromText: '210', overlap: 'never',
  })
}

test('floating table native DOCX retains anchors, spacing and every cell through the production Worker roundtrip', async () => {
  const directory = resolve('.codex-artifacts/validation-20261208-cont/docs-floating-table-office')
  await mkdir(directory, { recursive: true })
  const wordPath = process.env.OFFICE_DOCS_FLOATING_WORD_FILE
  const exported = wordPath
    ? JSON.parse(await readFile(resolve(directory, 'contract.json'), 'utf8'))
    : await page.evaluate(() => window.documentTableFixture.floatingNativeExport({ preparePageAnchor: true }))
  const bytes = wordPath ? [...await readFile(wordPath)] : exported.bytes
  if (!wordPath) {
    assert.equal(exported.unchanged, true, 'native output must not rewrite the editor model')
    await writeFile(resolve(directory, 'exported-floating-table.docx'), Buffer.from(bytes))
    const { bytes: _bytes, ...contract } = exported
    await writeFile(resolve(directory, 'contract.json'), JSON.stringify(contract, null, 2), 'utf8')
  }
  await verifyFloatingNativeReopen(bytes, exported.source, resolve(directory, wordPath ? 'word-reimport.json' : 'native-reimport.json'))
})

// ONLYOFFICE web-apps f79972a4 TableSettingsAdvanced.js:502-869 exposes wrapping,
// separate page-relative axes, text distances and overlap in one table edit.
test.each([[false, 'classic'], [true, 'grid']])('floating table positioning fields preserve physical anchors, one history and reopening in dark %s, %s', async (dark, variant) => {
  await page.evaluate(({ dark, variant }) => window.documentTableFixture.appearance(dark, variant), { dark, variant })
  const before = await snapshot(), depth = (await history()).undo
  const dialog = await contextProperty('表格属性')
  await chooseProperty(dialog, '文字环绕', '文字环绕')
  await dialog.getByLabel('表格宽度（px）', { exact: true }).fill('260')
  await chooseProperty(dialog, '水平参考位置', '页面')
  await chooseProperty(dialog, '垂直参考位置', '页面')
  await dialog.getByLabel('水平偏移（px）', { exact: true }).fill('80')
  await dialog.getByLabel('垂直偏移（px）', { exact: true }).fill('90')
  for (const [side, distance] of [['上', 8], ['右', 10], ['下', 12], ['左', 14]]) {
    await dialog.getByLabel(side + '侧文字间距（px）', { exact: true }).fill(String(distance))
  }
  await dialog.getByRole('checkbox', { name: '允许表格重叠', exact: true }).uncheck()
  await dialog.getByRole('button', { name: /^应\s*用$/ }).click()
  await expect(dialog).toBeHidden()
  await page.waitForFunction(() => window.documentTableFixture.ready())
  const after = await snapshot(), table = rowSource(after)
  assert.deepEqual(table.style.positioning, { horizontal: { anchor: 'page', offset: 80 }, vertical: { anchor: 'page', offset: 90 },
    distances: { top: 8, right: 10, bottom: 12, left: 14 }, allowOverlap: false })
  assert.equal(table.style.width, 260)
  assert.deepEqual(after.blocks.filter(block => block.id !== 'table'), before.blocks.filter(block => block.id !== 'table'))
  assert.deepEqual(table.rows, rowSource(before).rows)
  assert.equal((await history()).undo, depth + 1)
  const geometry = await page.evaluate(() => window.documentTableFixture.tableLayout())
  assert.ok(geometry.fragments.some(fragment => fragment.page > 0), 'the positioned source retains real continuation fragments')
  assert.ok(geometry.fragments.every(fragment => Math.abs(fragment.x - geometry.pages[fragment.page].x - 80) < 1e-6))
  assert.equal(geometry.fragments[0].y - geometry.pages[geometry.fragments[0].page].y, 90)
  const input = page.getByRole('textbox', { name: '文档文字输入', exact: true })
  await expect(input).toBeFocused()
  await input.press('Control+z')
  await expect.poll(async () => (await snapshot()).blocks).toEqual(before.blocks)
  await input.press('Control+y')
  await expect.poll(async () => (await snapshot()).blocks).toEqual(after.blocks)
  await page.evaluate(() => window.documentTableFixture.saveReopen())
  await page.waitForFunction(() => window.documentTableFixture.ready())
  assert.deepEqual((await snapshot()).blocks, after.blocks)
  const reopened = await contextProperty('表格属性')
  await expect(reopened.getByLabel('水平偏移（px）', { exact: true })).toHaveValue('80')
  await expect(reopened.getByLabel('垂直偏移（px）', { exact: true })).toHaveValue('90')
  await expect(reopened.getByRole('checkbox', { name: '允许表格重叠', exact: true })).not.toBeChecked()
  await reopened.getByRole('button', { name: /^取\s*消$/ }).click()
})

test('floating table offset and move with text keep measured anchors until an offset is authored', async () => {
  const initial = { horizontal: { anchor: 'page', align: 'right' }, vertical: { anchor: 'page', offset: 90 },
    distances: { top: 8, right: 10, bottom: 12, left: 14 }, allowOverlap: false }
  assert.equal(await page.evaluate(positioning => window.documentTableFixture.tableStyle({ width: 260, positioning }), initial), true)
  const before = await snapshot(), depth = (await history()).undo
  const dialog = await contextProperty('表格属性')
  const layout = await page.evaluate(() => window.documentTableFixture.tableLayout())
  const fragment = layout.fragments[0], paper = layout.pages[fragment.page]
  const horizontal = dialog.getByRole('spinbutton', { name: '水平偏移（px）', exact: true })
  const vertical = dialog.getByRole('spinbutton', { name: '垂直偏移（px）', exact: true })
  await chooseProperty(dialog, '水平定位方式', '绝对偏移')
  await expect(horizontal).toHaveValue(String(fragment.x - paper.x))
  await chooseProperty(dialog, '水平参考位置', '页边距')
  await expect(horizontal).toHaveValue(String(fragment.x - paper.content.x))
  await horizontal.fill('65')
  await chooseProperty(dialog, '水平参考位置', '页面')
  await expect(horizontal).toHaveValue('65')
  await chooseProperty(dialog, '水平定位方式', '居中')
  await chooseProperty(dialog, '水平定位方式', '绝对偏移')
  await expect(horizontal).toHaveValue('65')
  const move = dialog.getByRole('checkbox', { name: '随文字移动', exact: true })
  await expect(move).not.toBeChecked()
  await move.check()
  await expect(move).toBeChecked()
  const textOffset = Number(await vertical.inputValue())
  assert.ok(Number.isFinite(textOffset) && textOffset !== 90, 'a different origin needs a new offset')
  await move.uncheck()
  await expect(vertical).toHaveValue('90')
  await chooseProperty(dialog, '垂直参考位置', '文字')
  await expect(move).toBeChecked()
  assert.equal(Number(await vertical.inputValue()), textOffset)
  assert.deepEqual((await snapshot()).blocks, before.blocks)
  assert.equal((await history()).undo, depth)
  await dialog.getByRole('button', { name: /^应\s*用$/ }).click()
  await expect(dialog).toBeHidden()
  await page.waitForFunction(() => window.documentTableFixture.ready())
  const changed = await snapshot(), positioned = rowSource(changed).style.positioning
  assert.deepEqual(positioned, { ...initial, horizontal: { anchor: 'page', offset: 65 }, vertical: { anchor: 'text', offset: textOffset } })
  assert.deepEqual(rowSource(changed).rows, rowSource(before).rows)
  assert.deepEqual(changed.blocks.filter(block => block.id !== 'table'), before.blocks.filter(block => block.id !== 'table'))
  const nextLayout = await page.evaluate(() => window.documentTableFixture.tableLayout())
  assert.equal(nextLayout.fragments[0].y - nextLayout.pages[fragment.page].y, 90)
  assert.equal((await history()).undo, depth + 1)
  await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeFocused()
  await page.evaluate(() => window.documentTableFixture.saveReopen())
  assert.deepEqual((await snapshot()).blocks, changed.blocks)
  const { bytes, ...contract } = await page.evaluate(() => window.documentTableFixture.floatingNativeExport())
  assert.equal(contract.unchanged, true)
  assert.deepEqual(contract.source.positioning, positioned)
  await mkdir(textAnchorArtifacts, { recursive: true })
  await writeFile(resolve(textAnchorArtifacts, 'exported-floating-table.docx'), Buffer.from(bytes))
  await writeFile(resolve(textAnchorArtifacts, 'contract.json'), JSON.stringify(contract, null, 2), 'utf8')
  await verifyFloatingTextAnchor(bytes, contract.source, 'native-reimport.json')
})

if (process.env.OFFICE_DOCS_FLOATING_TEXT_WORD_FILE) test('Word resaves an authored floating table with its text anchor and spacing', async () => {
  const contract = JSON.parse(await readFile(resolve(textAnchorArtifacts, 'contract.json'), 'utf8'))
  const bytes = await readFile(process.env.OFFICE_DOCS_FLOATING_TEXT_WORD_FILE)
  await verifyFloatingTextAnchor([...bytes], contract.source, 'word-reimport.json')
})

const floatingNotesLayout = () => page.evaluate(() => window.documentTableFixture.floatingNotesLayout())
function assertFloatingNotesLayout(layout, expectNativeRule) {
  const { table, footnote, endnote, divider, separator, later } = layout
  assert.equal(table.column, 1)
  assert.equal(footnote.page, table.page)
  assert.equal(footnote.column, 0)
  assert.equal(endnote.page, table.page)
  assert.equal(endnote.column, table.column)
  assert.equal(endnote.sectionId, table.sectionId)
  assert.equal(separator.page, table.page)
  if (expectNativeRule) assert.ok(divider, 'the authored horizontal separator must render')
  assert.ok((divider ?? separator).y >= table.bottom - 1e-6, 'the endnote separator must be below the floating table')
  assert.ok(endnote.y >= (divider ?? separator).bottom - 1e-6)
  assert.ok(later.page > endnote.page || later.y >= endnote.bottom - 1e-6)
  assert.notEqual(later.sectionId, endnote.sectionId)
  assert.equal(layout.footnoteText.trim(), 'Preserved footnote')
  assert.equal(layout.endnoteText.trim(), 'Preserved endnote')
  assert.deepEqual(layout.references, [{ kind: 'footnote', page: footnote.page, column: 0 },
    { kind: 'endnote', page: endnote.page, column: 1 }])
  assert.equal(layout.continuous, true)
  assert.ok(!layout.diagnostics.includes('DOCUMENT_NOTE_LAYOUT_NOT_CONVERGED'))
}

test('continuous section floating table and notes retain Canvas placement through edit history and DOCX roundtrip', async () => {
  await page.evaluate(() => window.documentTableFixture.floatingNotesSetup())
  const before = await snapshot(), depth = (await history()).undo
  const dialog = await contextProperty('表格属性')
  await chooseProperty(dialog, '文字环绕', '文字环绕')
  await chooseProperty(dialog, '水平参考位置', '文字')
  await chooseProperty(dialog, '水平定位方式', '左对齐')
  await chooseProperty(dialog, '垂直参考位置', '页边距')
  await chooseProperty(dialog, '垂直定位方式', '绝对偏移')
  await dialog.getByRole('spinbutton', { name: '垂直偏移（px）', exact: true }).fill('28')
  await dialog.getByRole('button', { name: /^应\s*用$/ }).click()
  await expect(dialog).toBeHidden()
  await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeFocused()
  const changed = await snapshot(), authored = rowSource(changed).style.positioning
  assert.deepEqual(authored.vertical, { anchor: 'margin', offset: 28 })
  assert.deepEqual(changed.footnotes, before.footnotes)
  assert.deepEqual(changed.endnotes, before.endnotes)
  assert.equal((await history()).undo, depth + 1)
  await page.waitForFunction(() => window.documentTableFixture.ready())
  assertFloatingNotesLayout(await floatingNotesLayout(), true)
  await page.getByRole('textbox', { name: '文档文字输入', exact: true }).press('Control+z')
  await expect.poll(async () => rowSource(await snapshot()).style.positioning).toBeUndefined()
  await page.getByRole('textbox', { name: '文档文字输入', exact: true }).press('Control+y')
  await expect.poll(async () => rowSource(await snapshot()).style.positioning).toEqual(authored)
  assert.equal((await history()).undo, depth + 1)
  const { bytes, ...contract } = await page.evaluate(() => window.documentTableFixture.floatingNativeExport())
  assert.equal(contract.unchanged, true)
  await mkdir(floatingNotesArtifacts, { recursive: true })
  await writeFile(resolve(floatingNotesArtifacts, 'exported-floating-table.docx'), Buffer.from(bytes))
  await writeFile(resolve(floatingNotesArtifacts, 'contract.json'), JSON.stringify(contract, null, 2), 'utf8')
  await verifyFloatingNativeReopen(bytes, contract.source, resolve(floatingNotesArtifacts, 'native-reimport.json'))
  const reopened = await floatingNotesLayout()
  await writeFile(resolve(floatingNotesArtifacts, 'native-layout.json'), JSON.stringify(reopened, null, 2), 'utf8')
  assertFloatingNotesLayout(reopened, false)
}, 120_000)

if (process.env.OFFICE_DOCS_FLOATING_NOTES_WORD_FILE) test('Word resaves a continuous section floating table with both note bodies', async () => {
  const contract = JSON.parse(await readFile(resolve(floatingNotesArtifacts, 'contract.json'), 'utf8'))
  const bytes = await readFile(process.env.OFFICE_DOCS_FLOATING_NOTES_WORD_FILE)
  await verifyFloatingNativeReopen([...bytes], contract.source, resolve(floatingNotesArtifacts, 'word-reimport.json'))
  const reopened = await floatingNotesLayout()
  await writeFile(resolve(floatingNotesArtifacts, 'word-layout.json'), JSON.stringify(reopened, null, 2), 'utf8')
  assertFloatingNotesLayout(reopened, false)
}, 120_000)

test.each([[false, 'classic', 'permission'], [true, 'grid', 'permission'], [false, 'classic', 'composition'], [true, 'grid', 'composition']])('the table insert dialog follows live disabled state in dark %s, %s, %s', async (dark, variant, trigger) => {
  await page.evaluate(({ dark, variant }) => window.documentTableFixture.appearance(dark, variant), { dark, variant })
  await page.evaluate(() => window.documentTableFixture.selectText(0, 0, 2))
  await page.getByRole('tab', { name: /^插\s*入$/ }).click()
  await page.locator('[data-ribbon-item="doc-table"]:visible button, .ribbon-grid-group:not(.is-hidden) [data-ribbon-item="doc-table"] button').click()
  await page.locator('[data-document-table-picker]:visible').getByRole('button', { name: '扩展插入选项', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '插入表格', exact: true })
  await dialog.getByRole('switch', { name: '扩展插入选项' }).click()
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
  await tableContextItem('插入').hover()
  const insertRow = tableContextItem('在上方插入行')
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
    for (const name of ['插入', '删除', '行高与跨页', '单元格边距']) {
      await expect(tableContextItem(name)).toBeDisabled()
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
  await tableContextItem('插入').hover()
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

test('moving the caret while the insert dialog is open cannot insert into the new cell', async () => {
  await page.evaluate(() => window.documentTableFixture.selectText(0, 0, 1))
  const ribbon = page.locator('[data-testid="workbench-ribbon"]')
  await ribbon.evaluate(element => element.__vueParentComponent.emit('execute', 'doc.operation.create-table'))
  const dialog = page.getByRole('dialog')
  await expect(dialog).toBeVisible()
  const before = await snapshot(), historyBefore = await history()
  await page.evaluate(() => window.documentTableFixture.selectText(0, 1, 0))
  await expect(dialog).toBeHidden()
  assert.deepEqual(await snapshot(), before)
  assert.deepEqual(await history(), historyBefore)
})

test('Home print follows the live print permission without creating content history', async () => {
  const disabled = () => page.locator('[data-testid="workbench-ribbon"]').evaluate(element =>
    !!element.__vueParentComponent.props.tabs.flatMap(tab => tab.groups).flatMap(group => group.items).find(item => item.id === 'doc-print').disabled)
  await expect.poll(disabled).toBe(false)
  await page.evaluate(() => window.documentTableFixture.permission([{ id: 'no-print', scope: 'document', action: 'print', effect: 'deny', userIds: [] }]))
  await expect.poll(disabled).toBe(true)
  const historyBefore = await history()
  await page.locator('[data-testid="workbench-ribbon"]').evaluate(element => element.__vueParentComponent.emit('execute', 'doc.command.print'))
  await expect(page.getByRole('dialog')).toHaveCount(0)
  assert.deepEqual(await history(), historyBefore)
  await page.evaluate(() => window.documentTableFixture.permission([]))
  await expect.poll(disabled).toBe(false)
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

test('row headers drag a continuous selection, then reorder the selected single row once across pages', async () => {
  const view = () => page.evaluate(() => window.documentTableFixture.structuralSelection())
  const before = rowSource(await snapshot()), depth = (await history()).undo
  await hoverCell(1, 0)
  const handle = page.getByRole('button', { name: '选择第 2 行', exact: true }).first()
  const start = await handle.boundingBox()
  assert.ok(start)
  await page.mouse.move(start.x + start.width / 2, start.y + start.height / 2)
  await page.mouse.down()
  await expect.poll(async () => (await view())?.range).toEqual(rect(1, 0, 1, 2))
  const third = page.getByRole('button', { name: '选择第 3 行', exact: true }).first()
  const target = await third.boundingBox()
  assert.ok(target)
  await page.mouse.move(target.x + target.width / 2, target.y + target.height / 2)
  await page.mouse.up()
  await expect.poll(async () => (await view())?.range).toEqual(rect(1, 0, 2, 2))
  assert.equal((await history()).undo, depth)
  assert.deepEqual(rowSource(await snapshot()), before)

  await handle.click()
  await expect.poll(async () => (await view())?.range).toEqual(rect(1, 0, 1, 2))
  const single = await handle.boundingBox()
  assert.ok(single)
  const position = { x: single.x + single.width / 2, y: single.y + single.height / 2 }
  await page.mouse.move(position.x, position.y)
  await page.mouse.down()
  await page.mouse.move(position.x + 2, position.y)
  await page.mouse.up()
  assert.equal((await history()).undo, depth)
  await page.mouse.move(position.x, position.y)
  await page.mouse.down()
  const drop = await page.evaluate(() => window.documentTableFixture.point(7, 0))
  await page.mouse.move(drop.x, drop.y + 10, { steps: 6 })
  assert.deepEqual(rowSource(await snapshot()), before)
  await page.mouse.up()
  await expect.poll(async () => rowSource(await snapshot()).rows[1].id).not.toBe(before.rows[1].id)
  assert.equal((await history()).undo, depth + 1)
  const moved = rowSource(await snapshot())
  assert.ok(moved.rows.some(row => row.id === before.rows[1].id && row.cells[0].blocks[0].id === before.rows[1].cells[0].blocks[0].id))
  assert.deepEqual(rowSource(await page.evaluate(() => window.documentTableFixture.saveReopen())).rows, moved.rows)
})

test('column headers select a range and Escape cancels a selected column reorder before publication', async () => {
  const view = () => page.evaluate(() => window.documentTableFixture.structuralSelection())
  await hoverCell(1, 0)
  const first = page.getByRole('button', { name: '选择第 1 列', exact: true }).first()
  const second = page.getByRole('button', { name: '选择第 2 列', exact: true }).first()
  const before = rowSource(await snapshot()), depth = (await history()).undo
  const from = await first.boundingBox(), to = await second.boundingBox()
  assert.ok(from && to)
  await page.mouse.move(from.x + from.width / 2, from.y + from.height / 2)
  await page.mouse.down()
  await page.mouse.move(to.x + to.width / 2, to.y + to.height / 2, { steps: 3 })
  await page.mouse.up()
  await expect.poll(async () => (await view())?.range).toEqual(rect(0, 0, 9, 1))
  await first.click()
  await expect.poll(async () => (await view())?.range).toEqual(rect(0, 0, 9, 0))
  const start = await first.boundingBox(), drop = await second.boundingBox()
  assert.ok(start && drop)
  await page.mouse.move(start.x + start.width / 2, start.y + start.height / 2)
  await page.mouse.down()
  await page.mouse.move(drop.x + drop.width / 2 + 12, drop.y + drop.height / 2, { steps: 4 })
  await page.keyboard.press('Escape')
  await page.mouse.up()
  assert.equal((await history()).undo, depth)
  assert.deepEqual(rowSource(await snapshot()), before)
})

test('the final table fragment exposes the append-row control for the last logical row', async () => {
  await hoverCell(9, 0)
  const command = page.getByRole('button', { name: '在表格末尾插入行', exact: true })
  await expect(command).toHaveCount(1)
  const before = rowSource(await snapshot()), depth = (await history()).undo
  await command.click()
  await expect.poll(async () => rowSource(await snapshot()).rows.length).toBe(before.rows.length + 1)
  assert.equal((await history()).undo, depth + 1)
  assert.deepEqual(rowSource(await snapshot()).rows.slice(0, before.rows.length).map(row => row.id), before.rows.map(row => row.id))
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
  await hoverCell()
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
  await tableContextItem('删除').hover()
  const remove = tableContextItem(/^(删除行|删除所选行)$/)
  await expect(remove).toBeVisible()
  await expect(remove).toBeEnabled()
  await expect(remove).toBeInViewport()
  await remove.click()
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
  await page.locator('[data-document-table-picker]:visible').getByRole('button', { name: '扩展插入选项', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '插入表格', exact: true })
  await dialog.getByLabel('行数', { exact: true }).fill('1'); await dialog.getByLabel('列数', { exact: true }).fill('2')
  await dialog.getByRole('button', { name: /^插\s*入$/ }).click(); await expect(dialog).toBeHidden()
  const tables = await page.evaluate(() => window.documentTableFixture.hostTables()), inserted = tables.find(table => !before.some(previous => previous.id === table.id))
  assert.ok(inserted)
  const authorWidth = inserted.source.columnWidths.reduce((sum, width) => sum + width, 0)
  assert.ok(Math.abs(authorWidth - setup.expectedNestedWidth) < 1e-6, `nested table width: ${authorWidth}, expected ${setup.expectedNestedWidth}`)
  const fragments = await page.evaluate(() => window.documentTableFixture.hostFragments()), fragment = fragments.find(fragment => fragment.tableId === inserted.id)
  assert.ok(fragment); assert.ok(Math.abs(fragment.width - setup.expectedNestedWidth) < 1e-6)
  assert.deepEqual((await snapshot()).blocks, setup.body); assert.deepEqual(await history(), { undo: 1, redo: 0 })
  const input = page.locator('textarea.document-input-bridge, .document-input-bridge textarea'); await expect(input).toBeFocused()
  await input.press('Control+z'); await expect.poll(() => page.evaluate(() => window.documentTableFixture.hostTables().map(table => table.id))).toEqual(before.map(table => table.id))
  await input.press('Control+y'); await expect.poll(() => page.evaluate(id => window.documentTableFixture.hostTables().some(table => table.id === id), inserted.id)).toBe(true)
})
