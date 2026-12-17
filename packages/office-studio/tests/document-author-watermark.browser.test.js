// Deferred real Ant editor -> history -> public snapshot -> Canvas/print/Office contracts.
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'
const fixturePath = '/__document-author-watermark-test__'
let server, browser, page, url, errors
beforeAll(async () => {
  const fixture = await readFile(new URL('./fixtures/document-watermark.html', import.meta.url), 'utf8')
  server = await createServer({ configFile: false, optimizeDeps: { entries: ['packages/office-studio/src/components/DocumentWorkbench.vue'], include: ['vue', 'pinia', 'antdv-next'] }, cacheDir: 'node_modules/.vite-docs/' + fixturePath.slice(1), root: process.cwd(), plugins: [vue(), { name: 'document-author-watermark-fixture', configureServer(vite) {
    vite.middlewares.use(fixturePath, async (_request, response, next) => {
      try { response.setHeader('Content-Type', 'text/html; charset=utf-8'); response.end(await vite.transformIndexHtml(fixturePath, fixture)) } catch (error) { next(error) }
    })
  } }], server: { host: '127.0.0.1', port: 0, hmr: false, watch: null }, logLevel: 'error' })
  await server.listen(); const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('No fixture server port')
  url = 'http://127.0.0.1:' + address.port + fixturePath; browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => {
  errors = []; page = await browser.newPage({ viewport: { width: 1440, height: 960 }, deviceScaleFactor: 1.25 })
  page.on('pageerror', error => errors.push(error.message)); await page.goto(url, { waitUntil: 'commit', timeout: 90_000 })
  await page.waitForFunction(() => !!window.documentWatermarkFixture, undefined, { timeout: 90_000 })
  await expect(page.locator('.document-surface canvas').first()).toHaveAttribute('data-render-backend', /canvas2d|webgpu/)
}, 120_000)

afterEach(async () => { await page?.close(); assert.deepEqual(errors, []) })
const manager = () => page.getByRole('dialog', { name: '文档作者水印', exact: true })
const content = () => page.getByRole('dialog', { name: '水印内容', exact: true })
const author = () => page.evaluate(() => window.documentWatermarkFixture.author())
const history = () => page.evaluate(() => window.documentWatermarkFixture.history())
const authorPages = () => page.evaluate(() => window.documentWatermarkFixture.authorPages())
async function expectAuthorRaster() {
  try { await expect.poll(async () => (await authorPages()).flatMap(page => page.images).length).toBeGreaterThan(0) }
  catch (error) { throw new Error(error.message + '\n' + JSON.stringify(await page.evaluate(() => window.documentWatermarkFixture.authorDiagnostics()))) }
}
async function open() { await page.evaluate(() => window.documentWatermarkFixture.authorOpen()); await expect(manager()).toBeVisible() }
async function addText(value) {
  await manager().getByRole('button', { name: '新增水印', exact: true }).click()
  await manager().getByRole('button', { name: '编辑水印内容', exact: true }).click(); await expect(content()).toBeVisible()
  await content().getByRole('textbox', { name: '水印文字', exact: true }).fill(value)
  await content().getByRole('button', { name: /^应\s*用$/ }).click(); await expect(content()).toBeHidden()
}
test.each(['classic', 'grid'])('author manager in %s creates one transaction and preserves real text editing, undo/redo and public reopen', async variant => {
  await page.evaluate(value => window.documentWatermarkFixture.appearance(false, value), variant)
  const before = await history(); await open(); await addText('作者 机密中文😀')
  assert.equal((await history()).undo, before.undo)
  await manager().getByRole('button', { name: /^应\s*用$/ }).click(); await expect(manager()).toBeHidden()
  assert.equal((await history()).undo, before.undo + 1); assert.equal((await author()).rules[0].watermark.config.text.content, '作者 机密中文😀')
  await expectAuthorRaster()
  await expect(page.getByLabel('文档文字输入', { exact: true })).toBeFocused()
  await page.evaluate(() => window.documentWatermarkFixture.undo()); assert.equal(await author(), undefined)
  await page.evaluate(() => window.documentWatermarkFixture.redo()); assert.equal((await author()).rules.length, 1)
  const saved = await page.evaluate(() => window.documentWatermarkFixture.publicSave()); assert.deepEqual(saved.officeStudio.watermark, await author())
  await page.evaluate(() => window.documentWatermarkFixture.publicReopen()); await expect.poll(async () => (await author()).rules.length).toBe(1)
  const point = await page.evaluate(() => window.documentWatermarkFixture.point()), text = await page.evaluate(() => window.documentWatermarkFixture.text())
  await page.mouse.click(point.x, point.y); await page.keyboard.insertText('继续编辑😀')
  await expect.poll(() => page.evaluate(() => window.documentWatermarkFixture.text())).not.toBe(text)
})
test('nested Ant upload, physical page scope and foreground layer publish together after a real image decode', async () => {
  const initial = await history(); await open(); await addText('temporary')
  await manager().getByLabel('作者水印范围', { exact: true }).click(); await page.locator('.ant-select-dropdown:visible .ant-select-item-option-content').filter({ hasText: /^物理页范围$/ }).click()
  await manager().getByRole('spinbutton', { name: '水印起始物理页', exact: true }).fill('2')
  await manager().getByRole('spinbutton', { name: '水印结束物理页', exact: true }).fill('2')
  await manager().getByLabel('作者水印层级', { exact: true }).click(); await page.locator('.ant-select-dropdown:visible .ant-select-item-option-content').filter({ hasText: /^文字上方$/ }).click()
  await manager().getByRole('button', { name: '编辑水印内容', exact: true }).click()
  await content().getByRole('combobox', { name: '水印类型', exact: true }).click(); await page.locator('.ant-select-dropdown:visible .ant-select-item-option-content').filter({ hasText: /^图片水印$/ }).click()
  const png = await page.evaluate(() => { const canvas = document.createElement('canvas'); canvas.width = 32; canvas.height = 16; const context = canvas.getContext('2d'); context.fillStyle = '#ff0000'; context.fillRect(0, 0, 32, 16); return canvas.toDataURL('image/png').split(',')[1] })
  await content().locator('input[type=file]').setInputFiles({ name: 'author.png', mimeType: 'image/png', buffer: Buffer.from(png, 'base64') })
  await expect(content().getByRole('textbox', { name: '水印图片地址', exact: true })).toHaveValue('author.png')
  await content().getByRole('button', { name: /^应\s*用$/ }).click(); await expect(content()).toBeHidden()
  await manager().getByRole('button', { name: /^应\s*用$/ }).click(); await expect(manager()).toBeHidden()
  const result = (await author()).rules[0]
  assert.deepEqual(result.scope, { kind: 'pages', startPage: 2, endPage: 2 }); assert.equal(result.layer, 'inFrontOfText'); assert.equal(result.watermark.type, 'image')
  assert.equal(result.watermark.config.image.resource.width, 32); assert.equal((await history()).undo, initial.undo + 1)
  await expect.poll(async () => (await authorPages()).map(page => page.page)).toEqual([1])
})
test('IME, cancelled drafts and readonly content inspection cannot publish author changes', async () => {
  const before = await history(); await open(); await addText('Saved')
  await manager().getByRole('button', { name: /^应\s*用$/ }).click(); await expect(manager()).toBeHidden()
  const saved = await author(); await open(); await manager().getByRole('button', { name: '编辑水印内容', exact: true }).click()
  const input = content().getByRole('textbox', { name: '水印文字', exact: true })
  await input.dispatchEvent('compositionstart'); await input.fill('拼写')
  await expect(content().getByRole('button', { name: /^应\s*用$/ })).toBeDisabled(); await page.keyboard.press('Escape'); await expect(content()).toBeVisible()
  await input.dispatchEvent('compositionend', { data: '拼' }); await content().getByRole('button', { name: /^取\s*消$/ }).click()
  await manager().getByRole('button', { name: /^取\s*消$/ }).click(); await expect(manager()).toBeHidden(); assert.deepEqual(await author(), saved)
  await page.evaluate(() => window.documentWatermarkFixture.permissions([{ id: 'readonly', scope: 'document', action: 'edit', effect: 'deny', userIds: [] }]))
  await open(); await expect(manager().getByRole('button', { name: /^应\s*用$/ })).toBeDisabled()
  await manager().getByRole('button', { name: '查看水印内容', exact: true }).click(); await expect(input).toBeDisabled()
  assert.equal((await history()).undo, before.undo + 2)
})

test('Enter in the shared watermark image URL validates the draft and retains the author transaction boundary', async () => {
  await open(); await addText('Enter field')
  await manager().getByRole('button', { name: '编辑水印内容', exact: true }).click()
  await content().getByRole('combobox', { name: '水印类型', exact: true }).click()
  await page.locator('.ant-select-dropdown:visible .ant-select-item-option-content').filter({ hasText: /^图片水印$/ }).click()
  const url = content().getByRole('textbox', { name: '水印图片地址', exact: true })
  await url.fill(''); await url.press('Enter'); await expect(content()).toBeVisible()
  await expect(content().getByText('请选择图片或输入图片地址。', { exact: true })).toBeVisible()
  const png = await page.evaluate(() => { const canvas = document.createElement('canvas'); canvas.width = 24; canvas.height = 12; return canvas.toDataURL('image/png') })
  await url.fill(png); await url.press('Enter'); await expect(content()).toBeHidden()
  assert.equal((await history()).undo, 0)
  await manager().getByRole('button', { name: /^应\s*用$/ }).click(); await expect(manager()).toBeHidden()
  assert.equal((await author()).rules[0].watermark.type, 'image')
  assert.equal((await author()).rules[0].watermark.config.image.url, png)
  assert.equal((await history()).undo, 1)
})
test('global null keeps authored page layers and owner/KeepAlive changes reject old manager drafts', async () => {
  await open(); await addText('Owner A'); await manager().getByRole('button', { name: /^应\s*用$/ }).click(); await expect(manager()).toBeHidden()
  const saved = await author(); await page.evaluate(() => window.documentWatermarkFixture.hide())
  assert.deepEqual(await author(), saved); await expectAuthorRaster()
  await open(); await addText('Cancelled owner'); await page.evaluate(() => window.documentWatermarkFixture.show(false)); await expect(manager()).toBeHidden()
  await page.evaluate(() => window.documentWatermarkFixture.switch('second')); await page.evaluate(() => window.documentWatermarkFixture.show(true)); assert.equal(await author(), undefined)
  await page.evaluate(() => window.documentWatermarkFixture.switch('first')); assert.deepEqual(await author(), saved)
})
for (const backend of ['canvas2d', 'webgpu']) test(`the actual ${backend} print renderer consumes author page rasters and ordinary text`, async context => {
  await open(); await addText('Printed author'); await manager().getByRole('button', { name: /^应\s*用$/ }).click(); await expect(manager()).toBeHidden()
  const before = await history(), result = await page.evaluate(backend => window.documentWatermarkFixture.printTrial(backend), backend)
  if (backend === 'webgpu' && result.backend !== 'webgpu') context.skip()
  assert.equal(result.backend, backend); assert.equal(result.pages.length, 2)
  for (const physical of result.pages) { assert.ok(physical.images > 0); assert.ok(physical.texts > 0); assert.ok(physical.fingerprint) }
  assert.deepEqual(await history(), before)
})
test.each(['color', 'grayscale'])('isolated actual %s print output captures content in reverse physical order and releases the frame', async color => {
  const before = await history()
  const result = await page.evaluate(color => window.documentWatermarkFixture.printOutput({ scope: 'pages', startPage: 1, endPage: 2, reverse: true, color, dpr: 1 }), color)
  assert.equal(result.invoked, true)
  assert.match(result.capture.backend, /^(canvas2d|webgpu)$/)
  if (process.env.OFFICE_DOCS_PRINT_REQUIRE_WEBGPU === '1') assert.equal(result.capture.backend, 'webgpu')
  assert.deepEqual(result.capture.pages.map(page => page.physical), [2, 1])
  for (const page of result.capture.pages) {
    assert.equal(page.loaded, true)
    assert.ok(page.ink > 100, 'the encoded page contains visible document text')
    if (color === 'color') assert.ok(page.red > 100, 'the encoded color page retains the authored red text')
    else assert.equal(page.red, 0, 'grayscale conversion removes the authored red')
  }
  assert.equal(result.remainingFrames, 0); assert.deepEqual(await history(), before)
  await page.evaluate(() => window.documentWatermarkFixture.printOpen({ scope: 'current' }))
  const dialog = page.getByRole('dialog', { name: '打印文档', exact: true }); await expect(dialog).toBeVisible()
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click(); await expect(dialog).toBeHidden(); await expect(page.getByLabel('文档文字输入', { exact: true })).toBeFocused()
})
test('Docs print dialog validates and outputs unique nonconsecutive physical pages in reverse for each copy', async () => {
  await page.waitForFunction(() => window.documentWatermarkFixture.ready())
  const before = await history()
  await page.evaluate(() => {
    window.docsCustomPrintFrames = []
    const observer = new MutationObserver(records => {
      for (const record of records) for (const node of record.addedNodes) {
        if (!(node instanceof HTMLIFrameElement) || !node.title.endsWith(' — 打印')) continue
        const output = node.contentWindow
        output.print = () => {
          window.docsCustomPrintFrames.push(Array.from(node.contentDocument.querySelectorAll('.office-print-page'),
            element => Number(element.dataset.physicalPage)))
          output.dispatchEvent(new Event('afterprint'))
          observer.disconnect()
        }
      }
    })
    observer.observe(document.body, { childList: true })
  })
  assert.equal(await page.evaluate(() => window.documentWatermarkFixture.printOpen({ copies: 2, reverse: true, dpr: 1 })), true)
  const dialog = page.getByRole('dialog', { name: '打印文档', exact: true })
  await dialog.getByLabel('文档打印范围', { exact: true }).click()
  await page.locator('.ant-select-dropdown:visible .ant-select-item-option-content').filter({ hasText: /^自定义页码$/ }).click()
  const ranges = dialog.getByRole('textbox', { name: '文档打印物理页码' })
  const print = dialog.getByRole('button', { name: /^打\s*印$/ })
  await ranges.fill('1,40000')
  await print.click()
  await expect(dialog.getByText('打印页码超出当前文档的物理页数。')).toBeVisible()
  expect(await page.evaluate(() => window.docsCustomPrintFrames)).toEqual([])
  await ranges.fill('3,1,3')
  await print.click()
  await expect.poll(() => page.evaluate(() => window.docsCustomPrintFrames)).toEqual([[3, 1, 3, 1]])
  await expect(dialog).toBeHidden()
  await expect(page.getByRole('textbox', { name: '文档文字输入', exact: true })).toBeFocused()
  assert.deepEqual(await history(), before)
}, 60_000)

test('Docs Facade exports authorized custom PDF pages even with printing denied and retains its save point', async () => {
  const result = await page.evaluate(() => window.documentWatermarkFixture.exportPdfRanges())
  assert.equal(result.pdf, true)
  assert.equal(result.mime, 'application/pdf')
  assert.equal(result.name, 'print-range-fixture.pdf')
  assert.deepEqual(result.mediaBoxes, [[420, 315], [300, 225], [420, 315], [300, 225]])
  assert.deepEqual(result.permissions, { print: false, export: true })
  assert.equal(result.before.dirty, true)
  assert.deepEqual(result.after, result.before)
}, 60_000)
test('real writer/parser Worker/WASM roundtrip preserves authored objects and live history', async () => {
  await open(); await addText('Native DOCX 中文😀'); await manager().getByRole('button', { name: /^应\s*用$/ }).click(); await expect(manager()).toBeHidden()
  const before = await history(), snapshot = await page.evaluate(() => window.documentWatermarkFixture.snapshot())
  const result = await page.evaluate(() => window.documentWatermarkFixture.authorOffice())
  assert.ok(result.bytes > 0); assert.deepEqual(result.author, result.before); assert.deepEqual(result.live, snapshot); assert.deepEqual(await history(), before)
  assert.ok(result.body.includes('editable text'))
}, 60_000)
