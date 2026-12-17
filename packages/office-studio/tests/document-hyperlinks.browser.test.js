import { readFile } from 'node:fs/promises'
import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

const fixturePath = '/__document-hyperlinks__'


let server, browser, page, baseURL, errors
beforeAll(async () => {
  const fixture = await readFile(new URL('./fixtures/document-hyperlinks.html', import.meta.url), 'utf8')
  server = await createServer({ configFile: false, optimizeDeps: { entries: ['packages/office-studio/tests/fixtures/document-hyperlinks.html'], include: ['vue', 'pinia', 'antdv-next'] }, cacheDir: 'node_modules/.vite-docs/' + fixturePath.slice(1), root: process.cwd(), plugins: [vue(), {
    name: 'document-hyperlinks-fixture',
    configureServer(vite) {
      vite.middlewares.use(fixturePath, async (_request, response, next) => {
        try { response.setHeader('Content-Type', 'text/html; charset=utf-8'); response.end(await vite.transformIndexHtml(fixturePath, fixture)) } catch (error) { next(error) }
      })
    },
  }], server: { host: '127.0.0.1', port: 0, hmr: false, watch: null }, logLevel: 'error' })
  await server.listen()
  const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('Vite did not allocate an HTTP port')
  baseURL = 'http://127.0.0.1:' + address.port + fixturePath
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => {
  errors = []; page = await browser.newPage({ viewport: { width: 1440, height: 900 } })
  page.on('pageerror', error => errors.push(error.message))
  await Promise.race([page.goto(baseURL, { waitUntil: 'domcontentloaded', timeout: 90_000 }),
    page.waitForEvent('pageerror', { timeout: 90_000 }).then(error => { throw error })])
  await expect(bridge()).toBeVisible({ timeout: 90_000 })
}, 120_000)
afterEach(async () => { try { assert.deepEqual(errors, []) } finally { await page?.close() } })

const bridge = () => page.getByLabel('文档文字输入', { exact: true })
const dialog = () => page.getByRole('dialog', { name: /插入链接|编辑链接/ })
const links = () => page.evaluate(() => window.documentHyperlinkFixture.links())
const snapshot = () => page.evaluate(() => window.documentHyperlinkFixture.snapshot())
const history = () => page.evaluate(() => window.documentHyperlinkFixture.history())
const authoredRuns = model => model.blocks[0].runs.map(({ id, text, bold, italic, underline, color, fontFamily, fontSize }) => ({ id, text, bold, italic, underline, color, fontFamily, fontSize }))
async function linkButton() {
  await page.getByRole('tab', { name: /^插\s*入$/ }).click()
  const selector = '[data-ribbon-item="doc-link"]'
  const visible = page.locator('.ribbon-visible-groups ' + selector + ', .ribbon-grid-group:not(.is-hidden) ' + selector)
  if (await visible.count()) return visible.getByRole('button')
  await page.locator('.ribbon-more-button:visible, .ribbon-grid-more-button:visible').click()
  return page.locator('.ribbon-overflow-panel:visible ' + selector).getByRole('button')
}
async function openByShortcut() {
  await bridge().focus(); await bridge().press('Control+k')
  await expect(dialog()).toBeVisible()
}
async function submit(target) {
  await dialog().getByRole('textbox', { name: '链接地址', exact: true }).fill(target)
  await dialog().getByRole('button', { name: /^应\s*用$/ }).click()
}

test('hyperlink shortcut requires one modifier and respects the public switch without disabling the toolbar', async () => {
  await page.evaluate(() => window.documentHyperlinkFixture.select(0, 5))
  await bridge().focus()
  await bridge().dispatchEvent('keydown', { key: 'k', keyCode: 75, ctrlKey: true, metaKey: true, bubbles: true })
  await expect(dialog()).toBeHidden()
  await page.evaluate(() => window.documentHyperlinkFixture.enableShortcuts(false))
  await bridge().press('Control+k'); await expect(dialog()).toBeHidden()
  await (await linkButton()).click(); await expect(dialog()).toBeVisible()
  await dialog().getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(dialog()).toBeHidden()
  await expect(bridge()).toBeFocused()
  await page.evaluate(() => window.documentHyperlinkFixture.enableShortcuts(true))
  await openByShortcut()
  assert.deepEqual(await history(), { undo: 0, redo: 0 })
})

for (const variant of ['classic', 'grid']) test(`${variant} toolbar and Ctrl+K edit one real hyperlink with history, style preservation and reopen`, async () => {
  await page.evaluate(value => { window.documentHyperlinkFixture.appearance(false, value); window.documentHyperlinkFixture.select(0, 10) }, variant)
  const original = authoredRuns(await snapshot())
  await (await linkButton()).click(); await expect(dialog()).toBeVisible()
  await submit('example.org/first')
  await expect(dialog()).toBeHidden(); await expect(bridge()).toBeFocused()
  assert.deepEqual(authoredRuns(await snapshot()), original)
  const first = (await links())[0]
  assert.equal(first.target, 'https://example.org/first'); assert.equal(first.label, 'Alpha Beta')
  assert.deepEqual(await history(), { undo: 1, redo: 0 })
  await page.evaluate(() => window.documentHyperlinkFixture.select(3))
  await openByShortcut()
  await expect(dialog().getByRole('textbox', { name: '显示文字', exact: true })).toHaveValue('Alpha Beta')
  await submit('person@example.org')
  await expect(dialog()).toBeHidden(); await expect(bridge()).toBeFocused()
  assert.equal((await links())[0].id, first.id); assert.equal((await links())[0].target, 'mailto:person@example.org')
  assert.deepEqual(authoredRuns(await snapshot()), original)
  await page.evaluate(() => window.documentHyperlinkFixture.saveReopen())
  assert.equal((await links())[0].id, first.id)
  await page.evaluate(() => window.documentHyperlinkFixture.select(2))
  await openByShortcut(); await dialog().getByRole('button', { name: '移除链接', exact: true }).click()
  await expect(dialog()).toBeHidden(); await expect(bridge()).toBeFocused()
  assert.deepEqual(await links(), []); assert.deepEqual(authoredRuns(await snapshot()), original)
  await page.getByRole('tab', { name: /^开\s*始$/ }).click()
  await page.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(links).toHaveLength(1)
  await page.getByRole('button', { name: /^重\s*做$/ }).click()
  await expect.poll(links).toEqual([])
  assert.deepEqual(await page.evaluate(() => window.documentHyperlinkFixture.commands()), [
    'docs.command.add-hyper-link', 'docs.command.update-hyper-link', 'docs.command.delete-hyper-link',
  ])
})

test('an edited label replaces the full entity and keeps a single undo transaction', async () => {
  await page.evaluate(() => { window.documentHyperlinkFixture.add('example.org'); window.documentHyperlinkFixture.select(3, 5) })
  await openByShortcut()
  await dialog().getByRole('textbox', { name: '显示文字', exact: true }).fill('新显示文字😀')
  await submit('new.example.org')
  await expect(dialog()).toBeHidden()
  assert.equal((await links())[0].label, '新显示文字😀')
  assert.equal((await snapshot()).blocks[0].runs.map(run => run.text).join(''), '新显示文字😀')
  assert.deepEqual(await history(), { undo: 2, redo: 0 })
  await page.getByRole('button', { name: /^撤\s*销$/ }).click()
  assert.equal((await links())[0].label, 'Alpha Beta'); assert.equal((await links())[0].target, 'https://example.org')
})

test('blank and unsafe targets and missing anchors leave the popup and the document unchanged', async () => {
  await page.evaluate(() => window.documentHyperlinkFixture.select(0, 10))
  const before = await snapshot()
  await openByShortcut()
  for (const target of ['', 'javascript:alert(1)', '#missing-target']) {
    await submit(target)
    await expect(dialog()).toBeVisible(); await expect(dialog().getByRole('alert')).toBeVisible()
    assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), { undo: 0, redo: 0 })
  }
  await dialog().getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(bridge()).toBeFocused()
})

for (const target of ['#bookmark-alias', '#heading-alias']) test(`${target} navigates to the retained public target without creating an external page`, async () => {
  await page.evaluate(value => { window.documentHyperlinkFixture.add(value); window.documentHyperlinkFixture.select(2) }, target)
  await page.waitForFunction(() => window.documentHyperlinkFixture.ready())
  const before = await history(), pages = page.context().pages().length
  const point = await page.evaluate(() => window.documentHyperlinkFixture.point())
  await page.keyboard.down('Control'); await page.mouse.click(point.x, point.y); await page.keyboard.up('Control')
  const blockId = target === '#bookmark-alias' ? 'bookmark-target' : 'heading-target'
  await expect.poll(() => page.evaluate(() => window.documentHyperlinkFixture.input().location.selection.focus.blockId)).toBe(blockId)
  assert.deepEqual(await history(), before); assert.equal(page.context().pages().length, pages)
  await expect(bridge()).toBeFocused()
})

test('an external Canvas link opens a real browser page through the shared operation', async () => {
  await page.evaluate(target => window.documentHyperlinkFixture.add(target), baseURL)
  await page.waitForFunction(() => window.documentHyperlinkFixture.ready())
  const before = await history(), point = await page.evaluate(() => window.documentHyperlinkFixture.point())
  const opened = page.waitForEvent('popup')
  await page.keyboard.down('Control'); await page.mouse.click(point.x, point.y); await page.keyboard.up('Control')
  const popup = await opened
  await popup.waitForURL(baseURL)
  assert.equal(await popup.evaluate(() => window.opener === null), true)
  await popup.close(); assert.deepEqual(await history(), before)
})

for (const change of ['selection', 'same-document', 'rebind', 'new-document', 'deactivate']) test(`${change} invalidates an open link edit without writing the old range`, async () => {
  await page.evaluate(() => window.documentHyperlinkFixture.select(0, 10))
  await openByShortcut()
  await dialog().getByRole('textbox', { name: '链接地址', exact: true }).fill('example.org')
  await page.evaluate(value => {
    if (value === 'selection') { window.documentHyperlinkFixture.select(2); return }
    if (value === 'same-document') { window.documentHyperlinkFixture.replaceSame(); return }
    if (value === 'rebind') { window.documentHyperlinkFixture.rebind(); return }
    if (value === 'new-document') { window.documentHyperlinkFixture.replaceId(); return }
    window.documentHyperlinkFixture.show(false)
  }, change)
  await expect(dialog()).toBeHidden(); assert.deepEqual(await links(), [])
  assert.deepEqual(await history(), { undo: 0, redo: 0 })
})

test('collapsed insertion and a protected existing link disable both toolbar and shortcut edits', async () => {
  await page.evaluate(() => window.documentHyperlinkFixture.select(2))
  await expect(await linkButton()).toBeDisabled()
  await bridge().focus(); await bridge().press('Control+k'); await expect(dialog()).toBeHidden()
  await page.evaluate(() => { window.documentHyperlinkFixture.add('example.org'); window.documentHyperlinkFixture.select(2); window.documentHyperlinkFixture.denyTail() })
  await expect(await linkButton()).toBeDisabled()
  await bridge().focus(); await bridge().press('Control+k'); await expect(dialog()).toBeHidden()
  assert.equal((await links())[0].target, 'https://example.org')
  assert.deepEqual(await history(), { undo: 1, redo: 0 })
})

test('legacy header links use the existing host and survive a real snapshot reopen', async () => {
  await page.evaluate(() => window.documentHyperlinkFixture.selectStory(0, 11))
  await page.getByLabel('编辑页眉', { exact: true }).focus()
  await page.getByLabel('编辑页眉', { exact: true }).press('Control+k')
  try { await expect(dialog()).toBeVisible() }
  catch (error) { throw new Error(error.message + '\n' + JSON.stringify(await page.evaluate(() => window.documentHyperlinkFixture.diagnose()))) }
  await submit('header.example.org')
  await expect(dialog()).toBeHidden()
  const host = { kind: 'story', sectionId: 'first', story: 'header' }
  const headerLinks = () => page.evaluate(value => window.documentHyperlinkFixture.links(value), host)
  assert.equal((await headerLinks())[0].label, 'Header link'); assert.deepEqual(await links(), [])
  assert.deepEqual(await history(), { undo: 1, redo: 0 })
  await page.evaluate(() => window.documentHyperlinkFixture.saveReopen())
  assert.equal((await headerLinks())[0].target, 'https://header.example.org')
})

test('link forms follow the theme and synthetic composition blocks confirmation and dismissal', async () => {
  await page.evaluate(() => window.documentHyperlinkFixture.select(0, 10))
  await openByShortcut()
  const light = await dialog().locator('.ant-modal-container').evaluate(element => getComputedStyle(element).backgroundColor)
  await page.evaluate(() => window.documentHyperlinkFixture.appearance(true, 'grid'))
  await expect.poll(() => dialog().locator('.ant-modal-container').evaluate(element => getComputedStyle(element).backgroundColor)).not.toBe(light)
  const input = dialog().getByRole('textbox', { name: '链接地址', exact: true })
  await input.fill('example.org'); await input.dispatchEvent('compositionstart')
  await expect(dialog().getByRole('button', { name: /^应\s*用$/ })).toBeDisabled()
  await input.press('Escape'); await expect(dialog()).toBeVisible()
  assert.deepEqual(await history(), { undo: 0, redo: 0 })
  await input.dispatchEvent('compositionend'); await input.press('Enter')
  await expect(dialog()).toBeHidden(); await expect(bridge()).toBeFocused()
})

for (const variant of [
  { layout: 'classic', dark: false, field: '链接地址' },
  { layout: 'grid', dark: true, field: '显示文字' },
]) test(`${variant.layout} delayed link opens preserve a composing ${variant.field} and its body target`, async () => {
  await page.evaluate(value => {
    window.documentHyperlinkFixture.appearance(value.dark, value.layout)
    window.documentHyperlinkFixture.add('example.org')
  }, variant)
  // Wait for the resulting layout separately; never retry the already applied edit.
  await page.waitForFunction(() => window.documentHyperlinkFixture.ready())
  await page.evaluate(() => window.documentHyperlinkFixture.selectStory(0, 11))
  await page.getByLabel('编辑页眉', { exact: true }).focus()
  await page.getByLabel('编辑页眉', { exact: true }).press('Control+k')
  await expect(dialog()).toBeVisible(); await submit('header.example.org')
  await expect(dialog()).toBeHidden()
  const host = { kind: 'story', sectionId: 'first', story: 'header' }
  const requests = await page.evaluate(host => {
    const header = window.documentHyperlinkFixture.publicLink(host)
    window.documentHyperlinkFixture.select(3)
    return { body: window.documentHyperlinkFixture.publicLink(), header }
  }, host)
  await openByShortcut()
  const address = dialog().getByRole('textbox', { name: '链接地址', exact: true })
  const label = dialog().getByRole('textbox', { name: '显示文字', exact: true })
  await address.fill('draft.example.org'); await label.fill('Draft label 😀')
  const input = dialog().getByRole('textbox', { name: variant.field, exact: true })
  await input.focus(); await input.dispatchEvent('compositionstart')
  await expect(dialog().getByRole('button', { name: /^应\s*用$/ })).toBeDisabled()
  const before = await snapshot(), inputState = await page.evaluate(() => window.documentHyperlinkFixture.input())
  const headerLink = (await page.evaluate(host => window.documentHyperlinkFixture.links(host), host))[0]
  const count = await history(), commands = await page.evaluate(() => window.documentHyperlinkFixture.commands())
  assert.deepEqual(count, { undo: 2, redo: 0 })
  for (const operation of [
    { id: 'doc.operation.show-hyper-link-edit-popup' },
    { id: 'doc.operation.open-link' },
    { id: 'doc.operation.show-hyper-link-edit-popup', params: { link: requests.body } },
    { id: 'doc.operation.show-hyper-link-edit-popup', params: { link: requests.header } },
  ]) {
    await page.evaluate(request => window.documentHyperlinkFixture.operation(request.id, request.params), operation)
    await expect(dialog()).toBeVisible(); await expect(address).toHaveValue('draft.example.org')
    await expect(label).toHaveValue('Draft label 😀'); await expect(input).toBeFocused(); await expect(input).toBeEnabled()
    await expect(dialog().getByRole('button', { name: /^应\s*用$/ })).toBeDisabled()
    await expect(dialog().getByRole('button', { name: /^取\s*消$/ })).toBeDisabled()
    assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), count)
    assert.deepEqual(await page.evaluate(() => window.documentHyperlinkFixture.input()), inputState)
    assert.deepEqual(await page.evaluate(() => window.documentHyperlinkFixture.commands()), commands)
  }
  await input.dispatchEvent('compositionend')
  await expect(dialog().getByRole('button', { name: /^应\s*用$/ })).toBeEnabled()
  await dialog().getByRole('button', { name: /^应\s*用$/ }).click()
  await expect(dialog()).toBeHidden(); await expect(bridge()).toBeFocused()
  assert.equal((await links())[0].id, requests.body.linkId)
  assert.equal((await links())[0].target, 'https://draft.example.org')
  assert.equal((await links())[0].label, 'Draft label 😀')
  assert.deepEqual((await page.evaluate(host => window.documentHyperlinkFixture.links(host), host))[0], headerLink)
  assert.deepEqual(await history(), { undo: 3, redo: 0 })
  await page.getByRole('tab', { name: /^开\s*始$/ }).click()
  await page.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(snapshot).toEqual(before)
  await page.getByRole('button', { name: /^重\s*做$/ }).click()
  await expect.poll(async () => (await links())[0].label).toBe('Draft label 😀')
  assert.deepEqual(await history(), { undo: 3, redo: 0 })
  await page.evaluate(() => window.documentHyperlinkFixture.saveReopen())
  assert.equal((await links())[0].id, requests.body.linkId)
  assert.equal((await links())[0].target, 'https://draft.example.org')
  assert.equal((await links())[0].label, 'Draft label 😀')
  assert.deepEqual((await page.evaluate(host => window.documentHyperlinkFixture.links(host), host))[0], headerLink)
})

test('explicit public edit opens the complete link from an unrelated caret and commits one transaction', async () => {
  const request = await page.evaluate(() => {
    window.documentHyperlinkFixture.add('example.org')
    const request = window.documentHyperlinkFixture.publicLink()
    window.documentHyperlinkFixture.select(2, 2, 'bookmark-target')
    window.documentHyperlinkFixture.operation('doc.operation.show-hyper-link-edit-popup', { link: request })
    return request
  })
  await expect(dialog()).toBeVisible()
  await expect(dialog().getByRole('textbox', { name: '显示文字', exact: true })).toHaveValue('Alpha Beta')
  assert.deepEqual(await page.evaluate(() => window.documentHyperlinkFixture.input().location.selection), {
    anchor: { blockId: 'link-text', offset: 0 }, focus: { blockId: 'link-text', offset: 10 },
  })
  assert.deepEqual(await history(), { undo: 1, redo: 0 })
  await submit('updated.example.org')
  await expect(dialog()).toBeHidden(); await expect(bridge()).toBeFocused()
  assert.equal((await links())[0].id, request.linkId)
  assert.equal((await links())[0].target, 'https://updated.example.org')
  assert.deepEqual(await history(), { undo: 2, redo: 0 })
  await page.evaluate(() => window.documentHyperlinkFixture.saveReopen())
  assert.equal((await links())[0].id, request.linkId)
  assert.equal((await links())[0].target, 'https://updated.example.org')
})

test('invalid explicit operation identities and stale inclusive ranges do not fall back to the active link', async () => {
  const request = await page.evaluate(() => {
    window.documentHyperlinkFixture.add('example.org'); window.documentHyperlinkFixture.select(3)
    return window.documentHyperlinkFixture.publicLink()
  })
  const before = await snapshot(), input = await page.evaluate(() => window.documentHyperlinkFixture.input()), count = await history()
  for (const patch of [{ unitId: 'another-document' }, { linkId: 'missing-link' }, { segmentId: 'missing-story' },
    { startIndex: request.startIndex + 1 }, { endIndex: request.endIndex + 1 }]) {
    await page.evaluate(link => window.documentHyperlinkFixture.operation('doc.operation.show-hyper-link-edit-popup', { link }), { ...request, ...patch })
    await expect(dialog()).toBeHidden()
    assert.deepEqual(await snapshot(), before)
    assert.deepEqual(await page.evaluate(() => window.documentHyperlinkFixture.input()), input)
    assert.deepEqual(await history(), count)
  }
})

for (const target of ['#bookmark-alias', '#heading-alias']) test(`public ID click ${target} navigates independently of the active caret and Edit permission`, async () => {
  const request = await page.evaluate(target => {
    window.documentHyperlinkFixture.add(target); window.documentHyperlinkFixture.denyTail()
    window.documentHyperlinkFixture.select(1, 1, 'heading-target')
    return window.documentHyperlinkFixture.publicLink()
  }, target)
  const before = await snapshot(), count = await history(), pages = page.context().pages().length
  await page.evaluate(request => window.documentHyperlinkFixture.operation('doc.operation.click-hyper-link', {
    unitId: request.unitId, linkId: request.linkId,
  }), request)
  await expect.poll(() => page.evaluate(() => window.documentHyperlinkFixture.input().location.selection.focus.blockId))
    .toBe(target === '#bookmark-alias' ? 'bookmark-target' : 'heading-target')
  await expect(bridge()).toBeFocused()
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), count)
  assert.equal(page.context().pages().length, pages)
})

test('public header segment edit activates its real host from a body caret and preserves the link ID', async () => {
  await page.evaluate(() => window.documentHyperlinkFixture.selectStory(0, 11))
  await page.getByLabel('编辑页眉', { exact: true }).focus()
  await page.getByLabel('编辑页眉', { exact: true }).press('Control+k')
  await expect(dialog()).toBeVisible(); await submit('header.example.org'); await expect(dialog()).toBeHidden()
  const host = { kind: 'story', sectionId: 'first', story: 'header' }
  const request = await page.evaluate(host => {
    const request = window.documentHyperlinkFixture.publicLink(host)
    window.documentHyperlinkFixture.select(2)
    window.documentHyperlinkFixture.operation('doc.operation.show-hyper-link-edit-popup', { link: { ...request, segmentPage: 0 } })
    return request
  }, host)
  await expect(dialog()).toBeVisible()
  await expect(dialog().getByRole('textbox', { name: '显示文字', exact: true })).toHaveValue('Header link')
  assert.deepEqual(await page.evaluate(() => window.documentHyperlinkFixture.input().location.host), host)
  await submit('changed-header.example.org'); await expect(dialog()).toBeHidden()
  const headerLinks = await page.evaluate(host => window.documentHyperlinkFixture.links(host), host)
  assert.equal(headerLinks[0].id, request.linkId); assert.equal(headerLinks[0].target, 'https://changed-header.example.org')
  assert.deepEqual(await links(), []); assert.deepEqual(await history(), { undo: 2, redo: 0 })
  await page.evaluate(() => window.documentHyperlinkFixture.saveReopen())
  assert.equal((await page.evaluate(host => window.documentHyperlinkFixture.links(host), host))[0].id, request.linkId)
})

test('Canvas hyperlink hover after reopen preserves the untouched input session and history', async () => {
  await page.evaluate(() => {
    window.documentHyperlinkFixture.add('https://example.org/hover')
    window.documentHyperlinkFixture.saveReopen()
  })
  await page.waitForFunction(() => window.documentHyperlinkFixture.ready())
  const point = await page.evaluate(() => window.documentHyperlinkFixture.point())
  const input = await page.evaluate(() => window.documentHyperlinkFixture.input()), count = await history()
  const before = await snapshot()
  await page.mouse.move(point.x, point.y)
  const popup = page.locator('[data-document-hyperlink-info]')
  await expect(popup).toBeVisible()
  await expect(popup.locator('.hyperlink-target')).toHaveText('https://example.org/hover')
  assert.deepEqual(await page.evaluate(() => window.documentHyperlinkFixture.input()), input)
  assert.deepEqual(await snapshot(), before)
  assert.deepEqual(await history(), count)
  await page.evaluate(() => window.documentHyperlinkFixture.select(1, 1, 'bookmark-target'))
  await expect(popup).toBeHidden()
})

test('Canvas Ctrl click rejects a link whose actual source paragraph denies View', async () => {
  await page.evaluate(() => window.documentHyperlinkFixture.add('#bookmark-alias'))
  await page.waitForFunction(() => window.documentHyperlinkFixture.ready())
  const point = await page.evaluate(() => window.documentHyperlinkFixture.point())
  await page.evaluate(() => { window.documentHyperlinkFixture.denyView(); window.documentHyperlinkFixture.select(2) })
  const before = await snapshot(), input = await page.evaluate(() => window.documentHyperlinkFixture.input()), count = await history()
  await page.keyboard.down('Control'); await page.mouse.click(point.x, point.y); await page.keyboard.up('Control')
  assert.deepEqual(await page.evaluate(() => window.documentHyperlinkFixture.input()), input)
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), count)
  await expect(dialog()).toBeHidden()
})

test('real HTML styled hyperlink runs resolve one complete public entity and survive public body decode', async () => {
  await page.evaluate(() => window.documentHyperlinkFixture.importHtml('<p><a href="https://html.example"><b>A</b><i>B</i></a></p>'))
  const imported = await snapshot(), original = authoredRuns(imported), blockId = imported.blocks[0].id
  assert.equal(imported.blocks[0].runs.length, 2)
  assert.equal(imported.blocks[0].runs[0].bold, true); assert.equal(imported.blocks[0].runs[1].italic, true)
  const request = await page.evaluate(() => window.documentHyperlinkFixture.publicLink())
  assert.equal(request.linkId, 'hyperlink:' + imported.blocks[0].runs[0].id)
  assert.equal((await links()).length, 1); assert.equal((await links())[0].label, 'AB')
  for (const caret of [0, 1]) {
    const resolved = await page.evaluate(({ request, caret, blockId }) => {
      window.documentHyperlinkFixture.select(caret, caret, blockId)
      return window.documentHyperlinkFixture.resolveOperation('doc.operation.show-hyper-link-edit-popup', { link: request })
    }, { request, caret, blockId })
    assert.equal(resolved.id, request.linkId); assert.equal(resolved.label, 'AB')
    assert.deepEqual(resolved.selection, { anchor: { blockId, offset: 0 }, focus: { blockId, offset: 2 } })
  }
  assert.equal(await page.evaluate(linkId => window.documentHyperlinkFixture.resolveOperation('doc.operation.click-hyper-link', {
    unitId: window.documentHyperlinkFixture.snapshot().id, linkId,
  }), 'hyperlink:' + imported.blocks[0].runs[1].id), undefined)
  const body = await page.evaluate(() => window.documentHyperlinkFixture.publicReopen())
  assert.deepEqual(body.customRanges.filter(range => range.rangeType === 0).map(range => range.rangeId), [request.linkId])
  assert.deepEqual(authoredRuns(await snapshot()), original)
  assert.equal((await links())[0].id, request.linkId); assert.deepEqual(await history(), { undo: 0, redo: 0 })
})
