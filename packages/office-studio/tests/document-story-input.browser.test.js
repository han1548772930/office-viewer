import { readFile } from 'node:fs/promises'
import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

// Real ant TextArea / Workbench drafts. DOM composition events below do not
// claim coverage of a real Windows Chinese IME. Validation status is tracked
// in docs/PROJECT_FEATURES.md; historical results do not validate new changes.
const fixturePath = '/__document-story-input-test__'


let server, browser, page, baseURL, errors
beforeAll(async () => {
  const fixture = await readFile(new URL('./fixtures/document-story-input.html', import.meta.url), 'utf8')
  server = await createServer({ configFile: false, optimizeDeps: { entries: ['packages/office-studio/tests/fixtures/document-story-input.html'], include: ['vue', 'pinia', 'antdv-next'] }, cacheDir: 'node_modules/.vite-docs/' + fixturePath.slice(1), root: process.cwd(), plugins: [vue(), {
    name: 'document-story-input-fixture',
    configureServer(vite) {
      vite.middlewares.use(fixturePath, async (_req, res, next) => {
        try { res.setHeader('Content-Type', 'text/html; charset=utf-8'); res.end(await vite.transformIndexHtml(fixturePath, fixture)) } catch (error) { next(error) }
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
  errors = []
  page = await browser.newPage({ viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1.25 })
  page.on('pageerror', error => errors.push(error.message))
  await page.goto(baseURL, { waitUntil: 'commit', timeout: 90_000 })
  await page.waitForFunction(() => window.documentStoryFixture?.ready(), undefined, { timeout: 90_000 })
  await expect(page.getByRole('region', { name: '文档画布编辑区', exact: true })).toBeVisible({ timeout: 90_000 })
}, 120_000)
afterEach(async ({ task }) => {
  try {
    if (task.result?.state === 'fail') console.log('DOCS_STORY_FAILURE', task.name,
      JSON.stringify(await page.evaluate(() => {
        const describe = element => {
          const { x, y, width, height } = element.getBoundingClientRect()
          return { text: element.textContent, x, y, width, height,
            pointerEvents: getComputedStyle(element).pointerEvents,
            visibility: getComputedStyle(element).visibility,
            display: getComputedStyle(element).display }
        }
        return { tooltips: [...document.querySelectorAll('[role="tooltip"]')].map(describe),
          indentButtons: [...document.querySelectorAll('[data-ribbon-item="doc-indent-less"] button, [data-ribbon-item="doc-indent-more"] button')].map(describe),
          active: document.activeElement?.outerHTML.slice(0, 400) }
      }).catch(error => ({ error: error.message }))))
    assert.deepEqual(errors, [])
  } finally { await page?.close() }
})

const snapshot = () => page.evaluate(() => window.documentStoryFixture.snapshot())
const history = () => page.evaluate(() => window.documentStoryFixture.history())
// A debounced spelling diagnostic can finish between assertions without editing
// the document. Keep every input/format/history command in these guard checks.
const interactionCommands = () => page.evaluate(() => window.documentStoryFixture.commands().filter(event => event.id !== 'doc.operation.check-spelling'))
const inputState = () => page.evaluate(() => window.documentStoryFixture.inputState())
const storyBridge = () => page.getByLabel('编辑页眉', { exact: true })
const bodyBridge = () => page.locator('.document-input-bridge')
const buffer = 'A😀\uFFFC word\nTail'
async function homeItem(id) {
  const selector = '[data-ribbon-item="' + id + '"]'
  const visible = page.locator('.ribbon-visible-groups ' + selector + ', .ribbon-grid-group:not(.is-hidden) ' + selector)
  if (await visible.count()) return visible
  const panel = page.locator('.ribbon-overflow-panel:visible')
  if (!await panel.isVisible()) {
    const more = page.locator('.ribbon-more-button:visible, .ribbon-grid-more-button:visible')
    if (!await more.count()) throw new Error('Missing Home item ' + id + ': ' + JSON.stringify(await page.locator('[role="tab"][aria-selected="true"]').allTextContents()))
    await more.click()
  }
  return panel.locator(selector)
}
async function openHeader(expected = buffer) {
  await expect.poll(() => page.evaluate(() => window.documentStoryFixture.ready())).toBe(true)
  await (await homeItem('doc-header-footer')).getByRole('button').click()
  await expect(storyBridge()).toBeFocused()
  await expect(storyBridge()).toHaveValue(expected)
  await expect(storyBridge()).toHaveClass(/ant-input/)
}
async function nativeSelection(start, end = start) {
  await storyBridge().evaluate((element, value) => {
    element.setSelectionRange(value.start, value.end)
    element.dispatchEvent(new Event('select', { bubbles: true }))
  }, { start, end })
}
async function dragStory(start, end) {
  await expect.poll(() => page.evaluate(() => window.documentStoryFixture.ready())).toBe(true)
  const from = await page.evaluate(offset => window.documentStoryFixture.point('header', offset), start)
  const to = await page.evaluate(offset => window.documentStoryFixture.point('header', offset), end)
  await page.mouse.move(from.x, from.y); await page.mouse.down()
  await page.mouse.move(to.x, to.y, { steps: 6 }); await page.mouse.up()
  await expect.poll(() => storyBridge().evaluate(element => [element.selectionStart, element.selectionEnd])).toEqual([Math.min(start, end), Math.max(start, end)])
}
async function startComposition(start = 5, end = 9, text = '拼') {
  await nativeSelection(start, end)
  await storyBridge().evaluate((element, value) => {
    window.staleStoryElement = element
    element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' }))
    element.dispatchEvent(new InputEvent('beforeinput', { bubbles: true, cancelable: true, inputType: 'insertCompositionText', data: value.text, isComposing: true }))
    element.value = element.value.slice(0, value.start) + value.text + element.value.slice(value.end)
    const caret = value.start + value.text.length
    element.setSelectionRange(caret, caret)
    element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertCompositionText', data: value.text, isComposing: true }))
  }, { start, end, text })
}
async function characterControl(id) {
  await page.getByRole('tab', { name: /^开\s*始$/ }).click()
  return (await homeItem(id)).getByRole('combobox')
}
async function setCharacterControl(id, value) {
  const control = await characterControl(id)
  await control.fill(String(value)); await control.press('Enter')
}
async function staleStoryEvents() {
  await page.evaluate(() => {
    const element = window.staleStoryElement
    element.value = 'stale corrupt input'
    element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' }))
    element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '错误' }))
    element.dispatchEvent(new InputEvent('beforeinput', { bubbles: true, cancelable: true, inputType: 'historyUndo' }))
    element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: '错误' }))
    element.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'Enter' }))
    element.dispatchEvent(new Event('select', { bubbles: true }))
    element.dispatchEvent(new FocusEvent('focus', { bubbles: false }))
    element.dispatchEvent(new FocusEvent('blur', { bubbles: false }))
  })
}

test.each(['classic', 'grid'])('header/footer owner binds before the first input session and public ribbon operations retain the story in %s', async variant => {
  await page.evaluate(layout => window.documentStoryFixture.appearance(false, layout), variant)
  assert.equal(await inputState(), undefined)
  const before = await snapshot(), previousHistory = await history()
  assert.equal(await page.evaluate(() => window.documentStoryFixture.headerFooterOperation('doc.command.open-header-footer-panel')), true)
  await expect(storyBridge()).toBeFocused()
  await expect.poll(async () => (await inputState()).location.kind).toBe('story')
  await expect(page.getByRole('tab', { name: '页眉和页脚', exact: true })).toBeVisible()
  const session = await inputState()
  assert.equal(await page.evaluate(() => window.documentStoryFixture.headerFooterOperation('sidebar.operation.doc-header-footer-panel', { value: 'close' })), true)
  await expect(page.getByRole('tab', { name: '页眉和页脚', exact: true })).toHaveCount(0)
  assert.deepEqual(await inputState(), session)
  assert.equal(await page.evaluate(() => window.documentStoryFixture.headerFooterOperation('sidebar.operation.doc-header-footer-panel', { value: 'open' })), true)
  await expect(page.getByRole('tab', { name: '页眉和页脚', exact: true })).toBeVisible()
  assert.equal(await page.evaluate(() => window.documentStoryFixture.headerFooterOperation('doc.command.close-header-footer')), true)
  await expect(bodyBridge()).toBeFocused()
  await expect.poll(async () => (await inputState()).location.kind).toBe('body')
  assert.deepEqual(await snapshot(), before)
  assert.deepEqual(await history(), previousHistory)
})

for (const variant of ['classic', 'grid']) test('rich header and footer navigation switches the real block host without editing content and restores the body range in ' + variant, async () => {
  await page.evaluate(layout => {
    window.documentStoryFixture.richStories()
    window.documentStoryFixture.appearance(layout === 'grid', layout)
    window.documentStoryFixture.externalBodySelection(2, 6)
  }, variant)
  const before = await snapshot(), previousHistory = await history()
  await (await homeItem('doc-header-footer')).getByRole('button').click()
  await expect.poll(async () => (await inputState()).location.host).toEqual({ kind: 'story', sectionId: 'first', story: 'header' })
  await expect(bodyBridge()).toBeFocused()
  const footer = page.getByRole('button', { name: '转到页脚', exact: true })
  await expect(footer).toBeEnabled()
  await footer.click()
  await expect.poll(async () => (await inputState()).location.host).toEqual({ kind: 'story', sectionId: 'first', story: 'footer' })
  await expect(footer).toBeDisabled()
  await expect(bodyBridge()).toBeFocused()
  const header = page.getByRole('button', { name: '转到页眉', exact: true })
  await expect(header).toBeEnabled()
  await header.click()
  await expect.poll(async () => (await inputState()).location.host).toEqual({ kind: 'story', sectionId: 'first', story: 'header' })
  await expect(header).toBeDisabled()
  assert.deepEqual(await snapshot(), before)
  assert.deepEqual(await history(), previousHistory)
  await page.getByRole('button', { name: '关闭页眉和页脚', exact: true }).click()
  await expect.poll(async () => (await inputState()).location).toEqual({
    kind: 'body', selection: { anchor: { blockId: 'body', offset: 2 }, focus: { blockId: 'body', offset: 6 } },
  })
  await expect(bodyBridge()).toBeFocused()
  const saved = await page.evaluate(() => window.documentStoryFixture.saveReopen())
  assert.deepEqual(saved.sectionHeaderFooters, before.sectionHeaderFooters)
  await (await homeItem('doc-header-footer')).getByRole('button').click()
  await expect.poll(async () => (await inputState()).location.host).toEqual({ kind: 'story', sectionId: 'first', story: 'header' })
  await page.getByRole('button', { name: '转到页脚', exact: true }).click()
  await expect.poll(async () => (await inputState()).location.host).toEqual({ kind: 'story', sectionId: 'first', story: 'footer' })
  assert.deepEqual((await snapshot()).sectionHeaderFooters, saved.sectionHeaderFooters)
  assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
})

test.each([['flat', 'classic', false], ['flat', 'grid', true], ['rich', 'classic', false], ['rich', 'grid', true]])('header composition disables Home character formats and clear in %s, %s, dark %s', async (kind, variant, dark) => {
  await page.evaluate(({ kind, variant, dark }) => {
    if (kind === 'rich') window.documentStoryFixture.richStories()
    window.documentStoryFixture.appearance(dark, variant)
  }, { kind, variant, dark })
  await (await homeItem('doc-header-footer')).getByRole('button').click()
  const input = kind === 'flat' ? storyBridge() : bodyBridge()
  await expect(input).toBeFocused()
  await input.focus()
  await page.getByRole('tab', { name: /^开\s*始$/ }).click()
  if (kind === 'rich') await input.press('Control+A')
  const before = await snapshot(), previousCommands = await interactionCommands()
  if (kind === 'flat') {
    await startComposition()
    const state = await page.evaluate(() => window.documentStoryFixture.diagnose())
    assert.equal(state.composing, true, JSON.stringify(state))
  }
  if (kind === 'rich') await input.evaluate(element => {
    element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' }))
    element.value = '拼'
    element.dispatchEvent(new CompositionEvent('compositionupdate', { bubbles: true, data: '拼' }))
    element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertCompositionText', data: '拼', isComposing: true }))
  })
  await input.evaluate(element => {
    element.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: ',', code: 'Comma', ctrlKey: true }))
    element.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: '.', code: 'Period', metaKey: true }))
    for (const [code, key] of [['KeyX', 'X'], ['KeyL', 'L'], ['KeyE', 'E'], ['KeyR', 'R'], ['KeyJ', 'J'], ['Digit7', '&'], ['Digit8', '*']]) {
      for (const modifier of ['ctrlKey', 'metaKey']) element.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key, code, shiftKey: true, [modifier]: true }))
    }
  })
  for (const id of ['doc-bold', 'doc-italic', 'doc-underline', 'doc-strike', 'doc-subscript', 'doc-superscript', 'doc-clear-format']) {
    await expect((await homeItem(id)).getByRole('button')).toBeDisabled()
  }
  for (const id of ['doc-font-family', 'doc-font-size']) await expect((await homeItem(id)).getByRole('combobox')).toBeDisabled()
  for (const id of ['doc-align', 'doc-numbered', 'doc-bullet']) {
    for (const button of await (await homeItem(id)).getByRole('button').all()) await expect(button).toBeDisabled()
  }
  for (const id of ['doc-indent-less', 'doc-indent-more', 'doc-paragraph-spacing', 'doc-line-height']) await expect((await homeItem(id)).getByRole('button')).toBeDisabled()
  for (const id of ['doc-text-color', 'doc-highlight']) for (const selector of ['.document-color-main', '.document-color-arrow button']) {
    await expect((await homeItem(id)).locator(selector)).toBeDisabled()
  }
  await page.locator('[data-testid="workbench-ribbon"]').evaluate(element => {
    element.__vueParentComponent.emit('execute', 'doc.command.format-text', { patch: { bold: true } })
    element.__vueParentComponent.emit('execute', 'doc.command.format-paragraph', { patch: { align: 'center' } })
    element.__vueParentComponent.emit('execute', 'doc.command.set-block-type', { type: 'numbered' })
    element.__vueParentComponent.emit('execute', 'doc.command.change-list-type', { listType: 'BULLET_LIST' })
    element.__vueParentComponent.emit('execute', 'doc.command.restart-list-numbering', { start: 7 })
    element.__vueParentComponent.emit('execute', 'doc.command.continue-list-numbering')
    element.__vueParentComponent.emit('execute', 'doc.command.change-paragraph-indent', { direction: 1 })
    element.__vueParentComponent.emit('execute', 'doc.command.change-paragraph-indent', { direction: -1 })
    element.__vueParentComponent.emit('execute', 'doc.command.format-paragraph', { patch: { spacingRule: 'auto', lineHeight: 2 } })
    element.__vueParentComponent.emit('execute', 'doc.command.format-paragraph', { patch: { spaceBefore: 18, spaceAfter: 24 } })
    for (const id of ['doc.command.horizontal-line', 'doc.command.insert-divider', 'doc.command.insert-horizontal-line-bellow']) {
      element.__vueParentComponent.emit('execute', id)
    }
    element.__vueParentComponent.emit('execute', 'ui.command.clear-formatting')
  })
  assert.deepEqual(await snapshot(), before)
  assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
  assert.deepEqual(await page.evaluate(() => window.documentStoryFixture.commands().filter(event => event.id !== 'doc.operation.set-input-selection' && event.id !== 'doc.operation.check-spelling')), previousCommands.filter(event => event.id !== 'doc.operation.set-input-selection' && event.id !== 'doc.operation.check-spelling'))
  await expect(input).toBeFocused()
  await input.evaluate((element, rich) => {
    element.value = rich ? '中文' : 'A😀\uFFFC 中文\nTail'
    element.setSelectionRange(rich ? 2 : 7, rich ? 2 : 7)
    element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertCompositionText', data: '中文', isComposing: true }))
    element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '中文' }))
    element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: '中文' }))
  }, kind === 'rich')
  await expect.poll(async () => (await snapshot()).sectionHeaderFooters.first.header).toBe(kind === 'rich' ? '中文' : 'A😀 中文\nTail')
  assert.deepEqual((await snapshot()).blocks, before.blocks)
  assert.deepEqual(await history(), { undo: 1, redo: 0, dirty: true })
  for (const id of ['doc-bold', 'doc-italic', 'doc-underline', 'doc-strike', 'doc-subscript', 'doc-superscript', 'doc-clear-format']) {
    await expect((await homeItem(id)).getByRole('button')).toBeEnabled()
  }
  await expect(input).toBeFocused()
  const state = await inputState()
  assert.equal(state.location.kind, kind === 'flat' ? 'story' : 'body')
  if (kind === 'rich') assert.deepEqual(state.location.host, { kind: 'story', sectionId: 'first', story: 'header' })
  if (kind === 'flat') await nativeSelection(5, 7)
  if (kind === 'rich') await input.press('Control+A')
  await (await homeItem('doc-subscript')).getByRole('button').click()
  await expect.poll(async () => (await snapshot()).sectionHeaderFooters.first.storyContent.header.runs.some(run => run.text.includes('中文') && run.verticalAlign === 'subscript')).toBe(true)
  await expect(input).toBeFocused()
  await (await homeItem('doc-clear-format')).getByRole('button').click()
  await expect.poll(async () => (await snapshot()).sectionHeaderFooters.first.storyContent.header.runs.some(run => run.text.includes('中文') && run.verticalAlign === undefined && run.italic === false)).toBe(true)
  assert.deepEqual((await snapshot()).blocks, before.blocks)
  assert.deepEqual(await history(), { undo: 3, redo: 0, dirty: true })
  await expect(input).toBeFocused()
})

test.each([['flat', 'classic', false], ['flat', 'grid', true], ['rich', 'classic', false], ['rich', 'grid', true]])('numbering capabilities use the active header and keep restart, continuation and delayed composition callbacks in %s, %s, dark %s', async (kind, variant, dark) => {
  await page.evaluate(({ kind, variant, dark }) => {
    window.documentStoryFixture.numberingStory(kind, true, false)
    window.documentStoryFixture.appearance(dark, variant)
  }, { kind, variant, dark })
  await (await homeItem('doc-header-footer')).getByRole('button').click()
  const initialInput = kind === 'flat' ? storyBridge() : bodyBridge()
  await expect(initialInput).toBeFocused()
  await page.getByRole('tab', { name: /^开\s*始$/ }).click()
  await initialInput.focus()
  if (kind === 'flat') await nativeSelection(13)
  if (kind === 'rich') await initialInput.press('Control+End')
  const plainHeader = await snapshot()
  await (await homeItem('doc-numbered')).locator('.ribbon-split-arrow').click()
  const unavailable = page.locator('.doc-list-picker:visible')
  await expect(unavailable.getByRole('spinbutton', { name: '起始编号', exact: true })).toBeDisabled()
  await expect(unavailable.getByRole('button', { name: '重新编号', exact: true })).toBeDisabled()
  await expect(unavailable.getByRole('button', { name: '继续前一编号', exact: true })).toBeDisabled()
  assert.deepEqual(await snapshot(), plainHeader)
  assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })

  await page.goto(baseURL)
  await page.evaluate(({ kind, variant, dark }) => {
    window.documentStoryFixture.numberingStory(kind, false, true)
    window.documentStoryFixture.appearance(dark, variant)
  }, { kind, variant, dark })
  await (await homeItem('doc-header-footer')).getByRole('button').click()
  await expect(initialInput).toBeFocused()
  await page.getByRole('tab', { name: /^开\s*始$/ }).click()
  await initialInput.focus()
  if (kind === 'flat') await nativeSelection(13)
  if (kind === 'rich') await initialInput.press('Control+End')
  const before = await snapshot()
  await (await homeItem('doc-numbered')).locator('.ribbon-split-arrow').click()
  const picker = page.locator('.doc-list-picker:visible')
  const start = picker.getByRole('spinbutton', { name: '起始编号', exact: true })
  await expect(start).toBeEnabled()
  await expect(start).toHaveClass(/ant-input-number-input/)
  await expect(picker.locator('.doc-list-card')).toHaveCount(6)
  await expect(picker.getByRole('button', { name: '继续前一编号', exact: true })).toBeEnabled()
  await start.fill('7')
  await picker.getByRole('button', { name: '重新编号', exact: true }).click()
  await expect.poll(async () => (await snapshot()).sectionHeaderFooters.first.storyContent.header.blocks[2].metadata.numberingDefinition.instance.levelStartOverrides['0']).toBe(7)
  await expect.poll(async () => (await inputState()).location.host).toEqual({ kind: 'story', sectionId: 'first', story: 'header' })
  await expect(bodyBridge()).toBeFocused()
  assert.deepEqual((await snapshot()).blocks, before.blocks)
  assert.equal((await snapshot()).sectionHeaderFooters.first.header, before.sectionHeaderFooters.first.header)
  assert.equal((await snapshot()).sectionHeaderFooters.first.footer, before.sectionHeaderFooters.first.footer)
  assert.deepEqual(await history(), { undo: 1, redo: 0, dirty: true })
  await bodyBridge().press('Control+z')
  await expect.poll(async () => (await snapshot()).sectionHeaderFooters).toEqual(before.sectionHeaderFooters)
  await bodyBridge().press('Control+y')
  await expect.poll(async () => (await snapshot()).sectionHeaderFooters.first.storyContent.header.blocks[2].metadata.numberingDefinition.instance.levelStartOverrides['0']).toBe(7)
  await (await homeItem('doc-numbered')).locator('.ribbon-split-arrow').click()
  await expect(picker.getByRole('button', { name: '继续前一编号', exact: true })).toBeEnabled()
  await picker.getByRole('button', { name: '继续前一编号', exact: true }).click()
  await expect.poll(async () => {
    const blocks = (await snapshot()).sectionHeaderFooters.first.storyContent.header.blocks
    return blocks[2].metadata.numberingListId === blocks[0].metadata.numberingListId
  }).toBe(true)
  await expect(bodyBridge()).toBeFocused()
  assert.deepEqual(await history(), { undo: 2, redo: 0, dirty: true })
  const numbered = await snapshot(), previousHistory = await history(), previousCommands = await interactionCommands()
  await bodyBridge().dispatchEvent('compositionstart', { data: '' })
  for (const button of await (await homeItem('doc-numbered')).getByRole('button').all()) await expect(button).toBeDisabled()
  await page.locator('[data-testid="workbench-ribbon"]').evaluate(element => {
    element.__vueParentComponent.emit('execute', 'doc.command.restart-list-numbering', { start: 11 })
    element.__vueParentComponent.emit('execute', 'doc.command.continue-list-numbering')
  })
  assert.deepEqual(await snapshot(), numbered)
  assert.deepEqual(await history(), previousHistory)
  assert.deepEqual(await interactionCommands(), previousCommands)
  await expect(bodyBridge()).toBeFocused()
  await bodyBridge().dispatchEvent('compositionend', { data: '' })
  await (await homeItem('doc-numbered')).locator('.ribbon-split-arrow').click()
  await expect(picker.getByRole('button', { name: '继续前一编号', exact: true })).toBeDisabled()
  const saved = await page.evaluate(() => window.documentStoryFixture.saveReopen())
  assert.deepEqual(saved.blocks, before.blocks)
  assert.deepEqual(saved.sectionHeaderFooters, numbered.sectionHeaderFooters)
  assert.deepEqual((await snapshot()).sectionHeaderFooters, saved.sectionHeaderFooters)
  assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
})

test.each([['flat', 'classic', false], ['flat', 'grid', true], ['rich', 'classic', false], ['rich', 'grid', true]])('paragraph indent and spacing use the active header, real menus, history and internal reopen in %s, %s, dark %s', async (kind, variant, dark) => {
  await page.evaluate(({ kind, variant, dark }) => {
    window.documentStoryFixture.paragraphStory(kind)
    window.documentStoryFixture.appearance(dark, variant)
  }, { kind, variant, dark })
  await (await homeItem('doc-header-footer')).getByRole('button').click()
  const initialInput = kind === 'flat' ? storyBridge() : bodyBridge()
  await expect(initialInput).toBeFocused()
  await page.getByRole('tab', { name: /^开\s*始$/ }).click()
  await initialInput.focus()
  if (kind === 'flat') await nativeSelection(13)
  if (kind === 'rich') await initialInput.press('Control+End')
  const before = await snapshot()
  await expect((await homeItem('doc-indent-more')).getByRole('button')).toBeEnabled()
  await expect((await homeItem('doc-indent-less')).getByRole('button')).toBeEnabled()
  await (await homeItem('doc-line-height')).getByRole('button').hover()
  await expect(page.getByRole('tooltip').getByText(/固定值 24 px/)).toBeVisible()
  await (await homeItem('doc-indent-more')).getByRole('button').click()
  await expect.poll(async () => (await snapshot()).sectionHeaderFooters.first.storyContent.header.blocks[2].style.indentStart).toBe(2 * (12.5 * 96 / 25.4))
  await expect.poll(async () => (await inputState()).location.host).toEqual({ kind: 'story', sectionId: 'first', story: 'header' })
  await expect(bodyBridge()).toBeFocused()
  assert.deepEqual(await history(), { undo: 1, redo: 0, dirty: true })
  await bodyBridge().press('Control+z')
  await expect.poll(async () => (await snapshot()).sectionHeaderFooters).toEqual(before.sectionHeaderFooters)
  await bodyBridge().press('Control+y')
  await expect.poll(async () => (await snapshot()).sectionHeaderFooters.first.storyContent.header.blocks[2].style.indentStart).toBe(2 * (12.5 * 96 / 25.4))
  await (await homeItem('doc-indent-less')).getByRole('button').click()
  await expect.poll(async () => (await snapshot()).sectionHeaderFooters.first.storyContent.header.blocks[2].style.indentFirstLine).toBe(20)
  await (await homeItem('doc-line-height')).getByRole('button').click()
  await page.getByRole('menuitem', { name: '1.5', exact: true }).click()
  await expect.poll(async () => {
    const style = (await snapshot()).sectionHeaderFooters.first.storyContent.header.blocks[2].style
    return [style.spacingRule, style.lineHeight]
  }).toEqual(['auto', 1.5])
  for (const [key, title, value] of [['spaceBefore', '段前间距', 18], ['spaceAfter', '段后间距', 24]]) {
    await (await homeItem('doc-paragraph-spacing')).getByRole('button').click()
    await page.getByRole('menuitem', { name: title, exact: true }).click()
    await page.locator('[data-ribbon-item="doc-' + key + '-' + value + '"]:visible').click()
    await expect.poll(async () => (await snapshot()).sectionHeaderFooters.first.storyContent.header.blocks[2].style[key]).toBe(value)
    await expect(bodyBridge()).toBeFocused()
  }
  const formatted = await snapshot(), previousHistory = await history(), previousCommands = await interactionCommands()
  assert.deepEqual(previousHistory, { undo: 5, redo: 0, dirty: true })
  assert.deepEqual(formatted.blocks, before.blocks)
  assert.equal(formatted.sectionHeaderFooters.first.header, before.sectionHeaderFooters.first.header)
  assert.equal(formatted.sectionHeaderFooters.first.footer, before.sectionHeaderFooters.first.footer)
  assert.deepEqual(formatted.sectionHeaderFooters.first.storyContent.header.paragraphs.slice(0, 2).map(paragraph => paragraph.style),
    before.sectionHeaderFooters.first.storyContent.header.paragraphs.slice(0, 2).map(paragraph => paragraph.style))
  await bodyBridge().dispatchEvent('compositionstart', { data: '' })
  for (const id of ['doc-indent-less', 'doc-indent-more', 'doc-paragraph-spacing', 'doc-line-height']) await expect((await homeItem(id)).getByRole('button')).toBeDisabled()
  await page.locator('[data-testid="workbench-ribbon"]').evaluate(element => {
    element.__vueParentComponent.emit('execute', 'doc.command.change-paragraph-indent', { direction: 1 })
    element.__vueParentComponent.emit('execute', 'doc.command.change-paragraph-indent', { direction: -1 })
    element.__vueParentComponent.emit('execute', 'doc.command.format-paragraph', { patch: { spacingRule: 'auto', lineHeight: 2 } })
    element.__vueParentComponent.emit('execute', 'doc.command.format-paragraph', { patch: { spaceBefore: 0, spaceAfter: 0 } })
  })
  assert.deepEqual(await snapshot(), formatted)
  assert.deepEqual(await history(), previousHistory)
  assert.deepEqual(await interactionCommands(), previousCommands)
  await expect(bodyBridge()).toBeFocused()
  await bodyBridge().dispatchEvent('compositionend', { data: '' })
  await expect((await homeItem('doc-indent-more')).getByRole('button')).toBeEnabled()
  await expect((await homeItem('doc-line-height')).getByRole('button')).toBeEnabled()
  const saved = await page.evaluate(() => window.documentStoryFixture.saveReopen())
  assert.deepEqual(saved.blocks, before.blocks)
  assert.deepEqual(saved.sectionHeaderFooters, formatted.sectionHeaderFooters)
  assert.deepEqual((await snapshot()).sectionHeaderFooters, saved.sectionHeaderFooters)
  assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
})

test.each([['flat', 'classic', false], ['flat', 'grid', true], ['rich', 'classic', false], ['rich', 'grid', true]])('fixed strike, alignment and list shortcuts retain the active header host, history and internal reopen in %s, %s, dark %s', async (kind, variant, dark) => {
  await page.evaluate(({ kind, variant, dark }) => {
    if (kind === 'rich') window.documentStoryFixture.richStories()
    window.documentStoryFixture.appearance(dark, variant)
  }, { kind, variant, dark })
  await (await homeItem('doc-header-footer')).getByRole('button').click()
  const initialInput = kind === 'flat' ? storyBridge() : bodyBridge()
  await expect(initialInput).toBeFocused()
  await page.getByRole('tab', { name: /^开\s*始$/ }).click()
  await initialInput.focus()
  if (kind === 'flat') await nativeSelection(5, 9)
  if (kind === 'rich') await initialInput.press('Control+A')
  const before = await snapshot(), selectedText = kind === 'flat' ? 'word' : 'Rich header'
  const previousCommands = await interactionCommands()
  await initialInput.evaluate(element => {
    for (const key of ['b', 'i', 'u']) {
      for (const modifiers of [{ ctrlKey: true, altKey: true }, { metaKey: true, shiftKey: true }]) {
        element.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, cancelable: true, key, code: 'Key' + key.toUpperCase(), ...modifiers }))
      }
    }
    for (const [code, key] of [['KeyX', 'X'], ['KeyL', 'L'], ['KeyE', 'E'], ['KeyR', 'R'], ['KeyJ', 'J'], ['Digit7', '&'], ['Digit8', '*']]) {
      element.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key, code, ctrlKey: true }))
      element.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key, code, ctrlKey: true, shiftKey: true, altKey: true }))
      element.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key, code, ctrlKey: true, shiftKey: true, metaKey: true }))
    }
  })
  await page.getByRole('tab', { name: /^开\s*始$/ }).focus()
  await initialInput.evaluate(element => {
    for (const [code, key] of [['KeyX', 'X'], ['KeyL', 'L'], ['KeyE', 'E'], ['KeyR', 'R'], ['KeyJ', 'J'], ['Digit7', '&'], ['Digit8', '*']]) element.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key, code, metaKey: true, shiftKey: true }))
  })
  assert.deepEqual(await snapshot(), before)
  assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
  assert.deepEqual(await interactionCommands(), previousCommands)
  await initialInput.focus()
  await initialInput.evaluate(element => { window.storyNativeKeys = []; element.addEventListener('keydown', event => window.storyNativeKeys.push({ key: event.key, code: event.code, ctrl: event.ctrlKey, meta: event.metaKey, shift: event.shiftKey, composing: event.isComposing, focused: document.activeElement === element })) })
  for (const [shortcut, strike] of [['Control+Shift+X', true], ['Meta+Shift+X', false]]) {
    await expect.poll(() => page.evaluate(() => window.documentStoryFixture.ready())).toBe(true)
    await initialInput.press(shortcut)
    await expect.poll(async () => (await snapshot()).sectionHeaderFooters.first.storyContent.header.runs.some(run => run.text === selectedText && run.strike === strike), { message: JSON.stringify(await page.evaluate(() => ({ state: window.documentStoryFixture.diagnose(), commands: window.documentStoryFixture.commands().map(event => ({ id: event.id, command: event.params?.command })) }))) }).toBe(true)
    await expect(initialInput).toBeFocused()
  }
  for (const [index, [shortcut, align]] of [['Control+Shift+R', 'right'], ['Meta+Shift+L', 'left'], ['Control+Shift+E', 'center'], ['Meta+Shift+J', 'justify']].entries()) {
    await (index === 0 ? initialInput : bodyBridge()).press(shortcut)
    await expect.poll(async () => (await snapshot()).sectionHeaderFooters.first.storyContent.header.blocks[0].style.align).toBe(align)
    await expect.poll(async () => (await inputState()).location.host).toEqual({ kind: 'story', sectionId: 'first', story: 'header' })
    await expect(bodyBridge()).toBeFocused()
  }
  const aligned = await snapshot()
  await bodyBridge().press('Control+Shift+J')
  assert.deepEqual(await snapshot(), aligned)
  assert.deepEqual(await history(), { undo: 6, redo: 0, dirty: true })
  for (const [shortcut, type, preset] of [['Control+Shift+7', 'numbered', 'ORDER_LIST'], ['Meta+Shift+7', 'paragraph', undefined], ['Meta+Shift+8', 'bullet', 'BULLET_LIST'], ['Control+Shift+8', 'paragraph', undefined]]) {
    await bodyBridge().press(shortcut)
    await expect.poll(async () => (await snapshot()).sectionHeaderFooters.first.storyContent.header.blocks[0].type).toBe(type)
    const block = (await snapshot()).sectionHeaderFooters.first.storyContent.header.blocks[0]
    if (preset) assert.equal(block.list.preset, preset)
    if (!preset) assert.equal(block.list, undefined)
    await expect(bodyBridge()).toBeFocused()
  }
  const formatted = await snapshot()
  assert.deepEqual(formatted.blocks, before.blocks)
  assert.equal(formatted.sectionHeaderFooters.first.header, before.sectionHeaderFooters.first.header)
  assert.equal(formatted.sectionHeaderFooters.first.footer, before.sectionHeaderFooters.first.footer)
  assert.deepEqual(formatted.sectionHeaderFooters.first.storyContent.footer, before.sectionHeaderFooters.first.storyContent.footer)
  assert.deepEqual(formatted.sectionHeaderFooters.first.storyContent.header.paragraphs.slice(1).map(paragraph => paragraph.style), before.sectionHeaderFooters.first.storyContent.header.paragraphs.slice(1).map(paragraph => paragraph.style))
  for (const [index, field] of formatted.sectionHeaderFooters.first.pageFields.entries()) {
    const original = before.sectionHeaderFooters.first.pageFields[index]
    assert.deepEqual([field.story, field.field, field.offset, field.cachedResult, field.textStyle.fontFamily, field.textStyle.fontSize], [original.story, original.field, original.offset, original.cachedResult, original.textStyle.fontFamily, original.textStyle.fontSize])
  }
  assert.equal(formatted.sectionHeaderFooters.first.storyContent.header.runs.some(run => run.text === selectedText && run.fontSize === before.sectionHeaderFooters.first.storyContent.header.runs[0].fontSize), true)
  assert.deepEqual(await history(), { undo: 10, redo: 0, dirty: true })
  await bodyBridge().press('Control+z')
  await expect.poll(async () => (await snapshot()).sectionHeaderFooters.first.storyContent.header.blocks[0].type).toBe('bullet')
  await bodyBridge().press('Control+y')
  await expect.poll(async () => (await snapshot()).sectionHeaderFooters.first.storyContent.header.blocks[0].type).toBe('paragraph')
  await bodyBridge().press('Meta+z')
  await expect.poll(async () => (await snapshot()).sectionHeaderFooters.first.storyContent.header.blocks[0].type).toBe('bullet')
  assert.deepEqual(await history(), { undo: 9, redo: 1, dirty: true })
  await page.evaluate(() => window.documentStoryFixture.readonly())
  const readonly = await snapshot(), readonlyHistory = await history(), readonlyCommands = await interactionCommands()
  await bodyBridge().focus()
  await bodyBridge().evaluate(element => {
    for (const [code, key] of [['KeyX', 'X'], ['KeyL', 'L'], ['KeyE', 'E'], ['KeyR', 'R'], ['KeyJ', 'J'], ['Digit7', '&'], ['Digit8', '*']]) element.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key, code, ctrlKey: true, shiftKey: true }))
  })
  assert.deepEqual(await snapshot(), readonly)
  assert.deepEqual(await history(), readonlyHistory)
  assert.deepEqual(await interactionCommands(), readonlyCommands)
  const saved = await page.evaluate(() => window.documentStoryFixture.saveReopen())
  assert.deepEqual(saved.blocks, before.blocks)
  assert.equal(saved.sectionHeaderFooters.first.storyContent.header.blocks[0].type, 'bullet')
  assert.equal(saved.sectionHeaderFooters.first.storyContent.header.blocks[0].list.preset, 'BULLET_LIST')
  assert.equal(saved.sectionHeaderFooters.first.storyContent.header.blocks[0].style.align, 'justify')
  assert.deepEqual((await snapshot()).sectionHeaderFooters, saved.sectionHeaderFooters)
  assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
})

test.each([['flat', 'classic', false], ['flat', 'grid', true], ['rich', 'classic', false], ['rich', 'grid', true]])('fixed vertical shortcuts keep the active header, body, history and saved input format in %s, %s, dark %s', async (kind, variant, dark) => {
  await page.evaluate(({ kind, variant, dark }) => {
    if (kind === 'rich') window.documentStoryFixture.richStories()
    window.documentStoryFixture.appearance(dark, variant)
  }, { kind, variant, dark })
  await (await homeItem('doc-header-footer')).getByRole('button').click()
  const input = kind === 'flat' ? storyBridge() : bodyBridge()
  await expect(input).toBeFocused()
  await page.getByRole('tab', { name: /^开\s*始$/ }).click()
  await input.focus()
  if (kind === 'flat') await nativeSelection(5, 9)
  if (kind === 'rich') await input.press('Control+A')
  const before = await snapshot(), selectedText = kind === 'flat' ? 'word' : 'Rich header'
  for (const [shortcut, verticalAlign] of [['Control+Comma', 'subscript'], ['Meta+Period', 'superscript'], ['Control+Period', undefined], ['Meta+Comma', 'subscript'], ['Control+Comma', undefined]]) {
    await expect.poll(() => page.evaluate(() => window.documentStoryFixture.ready())).toBe(true)
    await input.press(shortcut)
    await expect.poll(async () => (await snapshot()).sectionHeaderFooters.first.storyContent.header.runs.some(run => run.text === selectedText && run.verticalAlign === verticalAlign), { message: JSON.stringify(await page.evaluate(() => ({ state: window.documentStoryFixture.diagnose(), commands: window.documentStoryFixture.commands().map(event => ({ id: event.id, command: event.params?.command })) }))) }).toBe(true)
    await expect(input).toBeFocused()
  }
  assert.deepEqual((await snapshot()).blocks, before.blocks)
  assert.deepEqual((await snapshot()).sectionHeaderFooters.first.pageFields, before.sectionHeaderFooters.first.pageFields)
  assert.deepEqual(await history(), { undo: 5, redo: 0, dirty: true })
  const formatted = await snapshot(), previousCommands = await interactionCommands()
  await input.evaluate(element => {
    element.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: '<', code: 'Comma', ctrlKey: true, shiftKey: true }))
    element.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: '.', code: 'Period', ctrlKey: true, altKey: true }))
  })
  await page.getByRole('tab', { name: /^开\s*始$/ }).focus()
  await input.evaluate(element => element.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: '.', code: 'Period', ctrlKey: true })))
  assert.deepEqual(await snapshot(), formatted)
  assert.deepEqual(await interactionCommands(), previousCommands)
  assert.deepEqual(await history(), { undo: 5, redo: 0, dirty: true })
  await input.focus()
  await input.press('Control+z')
  await expect.poll(async () => (await snapshot()).sectionHeaderFooters.first.storyContent.header.runs.some(run => run.text === selectedText && run.verticalAlign === 'subscript')).toBe(true)
  await input.press('Control+y')
  await expect.poll(async () => (await snapshot()).sectionHeaderFooters.first.storyContent.header.runs.some(run => run.text === selectedText && run.verticalAlign === undefined)).toBe(true)
  await input.press('ArrowRight')
  const collapsed = await snapshot()
  await input.press('Control+Comma')
  assert.deepEqual(await snapshot(), collapsed)
  assert.deepEqual(await history(), { undo: 5, redo: 0, dirty: true })
  await input.press('!')
  await expect.poll(async () => (await snapshot()).sectionHeaderFooters.first.header).toBe(kind === 'flat' ? 'A😀 word!\nTail' : 'Rich header!')
  assert.equal((await snapshot()).sectionHeaderFooters.first.storyContent.header.runs.some(run => run.text === '!' && run.verticalAlign === 'subscript'), true)
  assert.deepEqual((await snapshot()).blocks, before.blocks)
  assert.deepEqual(await history(), { undo: 6, redo: 0, dirty: true })
  await page.evaluate(() => window.documentStoryFixture.readonly())
  await expect((await homeItem('doc-subscript')).getByRole('button')).toBeDisabled()
  const readonly = await snapshot(), readonlyHistory = await history(), readonlyCommands = await interactionCommands()
  await input.focus()
  await input.press('Control+Period')
  assert.deepEqual(await snapshot(), readonly)
  assert.deepEqual(await history(), readonlyHistory)
  assert.deepEqual(await interactionCommands(), readonlyCommands)
  const saved = await page.evaluate(() => window.documentStoryFixture.saveReopen())
  assert.deepEqual(saved.blocks, before.blocks)
  assert.equal(saved.sectionHeaderFooters.first.storyContent.header.runs.some(run => run.text === '!' && run.verticalAlign === 'subscript'), true)
  assert.deepEqual((await snapshot()).sectionHeaderFooters, saved.sectionHeaderFooters)
  assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
})

for (const variant of ['classic', 'grid']) test('legacy header named styles use the story selection, real history and saved reopen in ' + variant, async () => {
  await page.evaluate(layout => { window.documentStoryFixture.namedStyles(); window.documentStoryFixture.appearance(false, layout) }, variant)
  await openHeader()
  await nativeSelection(11, 12)
  await page.getByRole('tab', { name: /^开\s*始$/ }).click()
  const style = await homeItem('doc-block-style')
  await expect(style.locator('.ant-select-content')).toHaveText('标题 4')
  await nativeSelection(1, 9)
  await expect(style.locator('.ant-select-content')).toHaveText('标题')
  const before = await snapshot()
  assert.equal((await inputState()).location.kind, 'story')
  await style.getByRole('combobox').click()
  await page.locator('.ant-select-dropdown:visible').getByText('标题 3', { exact: true }).last().click()
  await expect.poll(() => snapshot().then(value => value.sectionHeaderFooters.first.storyContent.header.paragraphs.map(paragraph => paragraph.metadata.namedStyleType))).toEqual(['heading3', 'heading4'])
  await expect(bodyBridge()).toBeFocused()
  const applied = await snapshot(), field = applied.sectionHeaderFooters.first.pageFields[0]
  assert.deepEqual(applied.blocks, before.blocks)
  assert.equal(applied.sectionHeaderFooters.first.header, before.sectionHeaderFooters.first.header)
  assert.equal(applied.sectionHeaderFooters.first.footer, before.sectionHeaderFooters.first.footer)
  assert.deepEqual([field.field, field.offset, field.cachedResult], ['PAGE', 3, before.sectionHeaderFooters.first.pageFields[0].cachedResult])
  assert.deepEqual((await inputState()).location.host, { kind: 'story', sectionId: 'first', story: 'header' })
  assert.deepEqual(await history(), { undo: 1, redo: 0, dirty: true })
  assert.equal((await page.evaluate(() => window.documentStoryFixture.commands().filter(event => event.id === 'doc.command.set-paragraph-named-style'))).length, 1)
  await page.keyboard.press('Control+z')
  await expect.poll(() => snapshot().then(value => value.sectionHeaderFooters)).toEqual(before.sectionHeaderFooters)
  await page.keyboard.press('Control+y')
  await expect.poll(() => snapshot().then(value => value.sectionHeaderFooters)).toEqual(applied.sectionHeaderFooters)
  const saved = await page.evaluate(() => window.documentStoryFixture.saveReopen())
  assert.deepEqual(saved.sectionHeaderFooters, applied.sectionHeaderFooters)
  assert.deepEqual((await snapshot()).sectionHeaderFooters, applied.sectionHeaderFooters)
  assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
})

for (const variant of ['classic', 'grid']) test('legacy header paragraph settings migrate the selected story and preserve body, history and saved reopen in ' + variant, async () => {
  await page.evaluate(layout => window.documentStoryFixture.appearance(layout === 'grid', layout), variant)
  await openHeader()
  await nativeSelection(1, 9)
  const before = await snapshot(), point = await page.evaluate(() => window.documentStoryFixture.point('header', 1))
  await page.mouse.click(point.x, point.y, { button: 'right' })
  await page.locator('.document-context-menu').getByRole('menuitem', { name: '段落设置', exact: true }).click()
  const panel = page.locator('[data-document-paragraph-settings]')
  await expect(panel.getByRole('button', { name: /^居\s*中$/ })).toHaveAttribute('aria-pressed', 'true')
  await expect(panel.getByRole('spinbutton', { name: '首行缩进 (px)', exact: true })).toBeEnabled()
  assert.deepEqual(await snapshot(), before)
  assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
  assert.deepEqual((await inputState()).location.host, { kind: 'story', sectionId: 'first', story: 'header' })
  await panel.getByRole('spinbutton', { name: '段前 (px)', exact: true }).fill('6')
  await panel.getByRole('spinbutton', { name: '段前 (px)', exact: true }).press('Tab')
  await expect.poll(() => snapshot().then(value => value.sectionHeaderFooters.first.storyContent.header.paragraphs[0].style.spaceBefore)).toBe(6)
  const applied = await snapshot()
  assert.deepEqual(applied.blocks, before.blocks)
  assert.equal(applied.sectionHeaderFooters.first.header, before.sectionHeaderFooters.first.header)
  assert.equal(applied.sectionHeaderFooters.first.footer, before.sectionHeaderFooters.first.footer)
  assert.deepEqual(await history(), { undo: 1, redo: 0, dirty: true })
  await panel.getByRole('button', { name: '关闭段落设置', exact: true }).click()
  await expect(bodyBridge()).toBeFocused()
  await page.keyboard.press('Control+z')
  await expect.poll(() => snapshot().then(value => value.sectionHeaderFooters)).toEqual(before.sectionHeaderFooters)
  await page.keyboard.press('Control+y')
  await expect.poll(() => snapshot().then(value => value.sectionHeaderFooters)).toEqual(applied.sectionHeaderFooters)
  const saved = await page.evaluate(() => window.documentStoryFixture.saveReopen())
  assert.deepEqual(saved.sectionHeaderFooters, applied.sectionHeaderFooters)
  assert.deepEqual((await snapshot()).sectionHeaderFooters, applied.sectionHeaderFooters)
  assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
})

test('legacy header composition disables named paragraph styles without adding history', async () => {
  await openHeader()
  await startComposition()
  await page.getByRole('tab', { name: /^开\s*始$/ }).click()
  await expect((await homeItem('doc-block-style')).locator('.ant-select')).toHaveClass(/ant-select-disabled/)
  assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
})

for (const variant of ['classic', 'grid']) test('Canvas drag, clear, focus and internal reopen with the real story TextArea in ' + variant, async () => {
  const before = await snapshot()
  await page.evaluate(layout => window.documentStoryFixture.appearance(layout === 'grid', layout), variant)
  await openHeader(); await dragStory(5, 9); await dragStory(9, 5)
  await page.getByRole('tab', { name: /^开\s*始$/ }).click()
  await (await homeItem('doc-clear-format')).getByRole('button').click()
  await expect(storyBridge()).toBeFocused()
  await expect.poll(() => storyBridge().evaluate(element => [element.selectionStart, element.selectionEnd])).toEqual([5, 9])
  const cleared = await snapshot()
  assert.deepEqual(cleared.blocks, before.blocks)
  assert.deepEqual(cleared.sectionHeaderFooters.first.pageFields, before.sectionHeaderFooters.first.pageFields)
  assert.deepEqual(cleared.sectionHeaderFooters.first.storyContent.header.runs.map(run => [run.text, run.bold, run.fontSize]), [['A😀 ', true, 22], ['word', false, 9], ['\nTail', true, 22]])
  assert.deepEqual(await history(), { undo: 1, redo: 0, dirty: true })
  await storyBridge().press('Control+z'); await expect.poll(() => snapshot().then(value => value.sectionHeaderFooters)).toEqual(before.sectionHeaderFooters)
  await storyBridge().press('Control+y'); await expect.poll(() => snapshot().then(value => value.sectionHeaderFooters)).toEqual(cleared.sectionHeaderFooters)
  assert.deepEqual(await page.evaluate(() => window.documentStoryFixture.historyRequests()), [{ direction: 'undo', unitId: 'story-browser' }, { direction: 'redo', unitId: 'story-browser' }])
  const saved = await page.evaluate(() => window.documentStoryFixture.saveReopen())
  assert.deepEqual((await snapshot()).sectionHeaderFooters, saved.sectionHeaderFooters)
  assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
  assert.deepEqual(await page.evaluate(() => window.documentStoryFixture.commands().filter(event => event.id === 'doc.command.clear-formatting').map(event => [event.unitId, event.kind])), [['story-browser', 'document']])
  assert.equal(await inputState(), undefined)
  await openHeader(); await nativeSelection(5, 9)
  await expect.poll(() => storyBridge().evaluate(element => [element.selectionStart, element.selectionEnd])).toEqual([5, 9])
  await page.keyboard.insertText('新词')
  await expect(storyBridge()).toHaveValue('A😀\uFFFC 新词\nTail')
  const reopenedInput = await snapshot(), typed = reopenedInput.sectionHeaderFooters.first.storyContent.header.runs.find(run => run.text === '新词')
  assert.deepEqual([typed.fontFamily, typed.fontSize, typed.bold, typed.color], ['Georgia', 9, false, 'auto'])
  assert.equal(typed.metadata.officeStoryTextFormatCleared, true)
  assert.deepEqual(reopenedInput.blocks, before.blocks)
  assert.deepEqual((await inputState()).location.range, { sectionId: 'first', story: 'header', start: 7, end: 7 })
  assert.deepEqual((await inputState()).marks, {})
  assert.deepEqual(await history(), { undo: 1, redo: 0, dirty: true })
})

test('a rejected native replacement restores buffer and selection and permits an identical retry', async () => {
  await openHeader(); await nativeSelection(5, 9)
  const before = await snapshot()
  await page.evaluate(() => window.documentStoryFixture.cancelEdits(true))
  await page.keyboard.insertText('新词')
  await expect(storyBridge()).toHaveValue(buffer)
  await expect.poll(() => storyBridge().evaluate(element => [element.selectionStart, element.selectionEnd])).toEqual([5, 9])
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
  await page.evaluate(() => window.documentStoryFixture.cancelEdits(false))
  await page.keyboard.insertText('新词')
  await expect(storyBridge()).toHaveValue('A😀\uFFFC 新词\nTail')
  assert.equal((await snapshot()).sectionHeaderFooters.first.header, 'A😀 新词\nTail')
  assert.deepEqual(await history(), { undo: 1, redo: 0, dirty: true })
  assert.deepEqual(await page.evaluate(() => window.documentStoryFixture.notices()), [])
})

test('synthetic composition on the real TextArea previews without history and commits once at compositionend', async () => {
  await openHeader()
  const before = await snapshot(); await startComposition()
  await expect(storyBridge()).toHaveValue('A😀\uFFFC 拼\nTail')
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
  await storyBridge().evaluate(element => {
    element.value = 'A😀\uFFFC 中文\nTail'; element.setSelectionRange(7, 7)
    element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertCompositionText', data: '中文', isComposing: true }))
    element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '中文' }))
    element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: '中文', isComposing: false }))
  })
  await expect(storyBridge()).toHaveValue('A😀\uFFFC 中文\nTail')
  assert.equal((await snapshot()).sectionHeaderFooters.first.header, 'A😀 中文\nTail')
  assert.deepEqual(await history(), { undo: 1, redo: 0, dirty: true })
  assert.equal((await page.evaluate(() => window.documentStoryFixture.commands().filter(event => event.id === 'doc.command.set-section-header-footer'))).length, 1)
  await storyBridge().press('Control+z'); await expect(storyBridge()).toHaveValue(buffer)
})

test('a story composition renews its invalidated session after clear without moving the restored range', async () => {
  await openHeader(); await nativeSelection(5, 9)
  await page.getByRole('tab', { name: /^开\s*始$/ }).click()
  await (await homeItem('doc-clear-format')).getByRole('button').click()
  await expect(storyBridge()).toBeFocused()
  const cleared = await snapshot()
  assert.equal((await inputState()).valid, false)
  await startComposition()
  const source = await inputState()
  assert.equal(source.valid, true)
  assert.deepEqual(source.location.range, { sectionId: 'first', story: 'header', start: 5, end: 9 })
  assert.deepEqual(await snapshot(), cleared); assert.deepEqual(await history(), { undo: 1, redo: 0, dirty: true })
  await storyBridge().evaluate(element => {
    element.value = 'A😀\uFFFC 中文\nTail'; element.setSelectionRange(7, 7)
    element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertCompositionText', data: '中文', isComposing: true }))
    element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '中文' }))
    element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: '中文' }))
  })
  await expect(storyBridge()).toHaveValue('A😀\uFFFC 中文\nTail')
  const after = await snapshot(), typed = after.sectionHeaderFooters.first.storyContent.header.runs.find(run => run.text === '中文'), state = await inputState()
  assert.deepEqual([typed.fontFamily, typed.fontSize, typed.bold, typed.color], ['Georgia', 9, false, 'auto'])
  assert.deepEqual(after.blocks, cleared.blocks)
  assert.equal(state.valid, true); assert.equal(state.modelRevision, source.modelRevision + 1); assert.equal(state.generation, source.generation + 1, JSON.stringify(await page.evaluate(() => ({ trace: window.documentStoryFixture.inputTrace(), state: window.documentStoryFixture.diagnose(), commands: window.documentStoryFixture.commands().map(event => ({ id: event.id, story: event.params?.story, input: event.params?.command?.input })) }))))
  assert.deepEqual(state.location.range, { sectionId: 'first', story: 'header', start: 7, end: 7 }, JSON.stringify(await page.evaluate(() => ({ trace: window.documentStoryFixture.inputTrace(), state: window.documentStoryFixture.diagnose(), commands: window.documentStoryFixture.commands().map(event => ({ id: event.id, story: event.params?.story, input: event.params?.command?.input })) }))))
  assert.deepEqual(await history(), { undo: 2, redo: 0, dirty: true })
})

for (const area of ['body', 'header']) test('a composition begun before Canvas receives a newer model blocks its old native events in ' + area, async () => {
  if (area === 'header') await openHeader()
  await page.evaluate(target => {
    const element = document.querySelector(target === 'body' ? '.document-input-bridge textarea, textarea.document-input-bridge' : '.document-story-bridge textarea, textarea.document-story-bridge')
    if (!(element instanceof HTMLTextAreaElement)) throw new Error('Fixture did not find the native TextArea')
    window.rejectedCompositionElement = element
    if (target === 'body') {
      window.documentStoryFixture.externalBodySelection(0, 4)
      window.documentStoryFixture.formatBody({ fontSize: 32 })
    } else {
      element.setSelectionRange(5, 9)
      window.documentStoryFixture.externalStorySelection(5, 9)
      window.documentStoryFixture.formatStory({ fontSize: 32 })
    }
    element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' }))
    element.dispatchEvent(new CompositionEvent('compositionupdate', { bubbles: true, data: '错误' }))
    element.value = '错误'
    element.dispatchEvent(new InputEvent('beforeinput', { bubbles: true, cancelable: true, inputType: 'insertCompositionText', data: '错误', isComposing: true }))
    element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertCompositionText', data: '错误', isComposing: true }))
    element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '错误' }))
    element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: '错误' }))
    element.dispatchEvent(new InputEvent('beforeinput', { bubbles: true, cancelable: true, inputType: 'historyUndo' }))
    element.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'z', ctrlKey: true }))
  }, area)
  await expect.poll(() => page.evaluate(() => !window.rejectedCompositionElement.isConnected)).toBe(true)
  const after = await snapshot(), state = await inputState()
  assert.equal(await page.evaluate(() => window.documentStoryFixture.bodyText()), 'body untouched')
  assert.equal(after.sectionHeaderFooters.first.header, 'A😀 word\nTail')
  const formatted = area === 'body' ? after.blocks[0].runs.find(run => run.text === 'body') : after.sectionHeaderFooters.first.storyContent.header.runs.find(run => run.text === 'word')
  assert.equal(formatted.fontSize, 32)
  assert.equal(state.valid, true); assert.equal(state.modelRevision, 1); assert.deepEqual(state.marks, {})
  assert.deepEqual(await history(), { undo: 1, redo: 0, dirty: true })
})

for (const reason of ['same-model', 'document-switch', 'readonly', 'story-switch', 'deactivate']) test('composition cancellation ignores old TextArea events after ' + reason, async () => {
  await openHeader(); await startComposition()
  if (reason === 'same-model') await page.evaluate(() => window.documentStoryFixture.replaceSame())
  else if (reason === 'document-switch') await page.evaluate(() => window.documentStoryFixture.replaceId())
  else if (reason === 'readonly') await page.evaluate(() => window.documentStoryFixture.readonly())
  else if (reason === 'deactivate') {
    await page.evaluate(() => window.documentStoryFixture.show(false))
    await expect(page.locator('.fixture-away')).toBeVisible()
  } else {
    await page.evaluate(() => window.documentStoryFixture.scrollToFooter())
    const footer = await page.evaluate(() => window.documentStoryFixture.point('footer', 0))
    await page.mouse.dblclick(footer.x, footer.y)
    await expect(page.getByLabel('编辑页脚', { exact: true })).toBeFocused()
  }
  const before = await snapshot(), beforeHistory = await history()
  await expect.poll(() => page.evaluate(() => window.staleStoryElement !== document.querySelector('.document-story-bridge textarea') && window.staleStoryElement !== document.querySelector('textarea.document-story-bridge'))).toBe(true)
  await staleStoryEvents()
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), beforeHistory)
  assert.equal(before.sectionHeaderFooters.first.header, 'A😀 word\nTail')
  if (reason === 'readonly') await expect(storyBridge()).toHaveAttribute('readonly', '')
  if (reason === 'deactivate') {
    await page.evaluate(() => window.documentStoryFixture.show(true))
    await expect(page.getByRole('region', { name: '文档画布编辑区', exact: true })).toBeVisible()
    await openHeader()
  }
})

test('body composition cancellation rejects stale native beforeinput, input, keyboard and clipboard events', async () => {
  await bodyBridge().focus()
  const before = await snapshot()
  await bodyBridge().evaluate(element => {
    window.staleBodyElement = element
    element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' }))
    element.dispatchEvent(new CompositionEvent('compositionupdate', { bubbles: true, data: '拼' }))
  })
  assert.deepEqual(await snapshot(), before)
  await page.evaluate(() => window.documentStoryFixture.replaceSame())
  await expect.poll(() => page.evaluate(() => !window.staleBodyElement.isConnected)).toBe(true)
  const replaced = await snapshot()
  await page.evaluate(() => {
    const element = window.staleBodyElement
    element.value = '错误'
    element.dispatchEvent(new InputEvent('beforeinput', { bubbles: true, cancelable: true, inputType: 'insertText', data: '错误' }))
    element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: '错误' }))
    element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '错误' }))
    element.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'Enter' }))
    element.dispatchEvent(new FocusEvent('focus', { bubbles: false }))
    element.dispatchEvent(new FocusEvent('blur', { bubbles: false }))
    const transfer = new DataTransfer(); transfer.setData('text/plain', '错误')
    element.dispatchEvent(new ClipboardEvent('paste', { bubbles: true, cancelable: true, clipboardData: transfer }))
  })
  assert.deepEqual(await snapshot(), replaced); assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
  assert.equal(await page.evaluate(() => window.documentStoryFixture.bodyText()), 'body untouched')
})

for (const variant of ['classic', 'grid']) test('body Ribbon family and size remain transient until consecutive native input in ' + variant, async () => {
  await page.evaluate(layout => window.documentStoryFixture.appearance(layout === 'grid', layout), variant)
  await page.evaluate(() => window.documentStoryFixture.externalBodySelection(2))
  await expect(bodyBridge()).toBeFocused()
  const before = await snapshot()
  await setCharacterControl('doc-font-family', 'Tahoma')
  await setCharacterControl('doc-font-size', 25)
  await expect(bodyBridge()).toBeFocused()
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
  assert.deepEqual((await inputState()).marks, { fontFamily: 'Tahoma', fontSize: 25 })
  await page.keyboard.insertText('X'); await page.keyboard.insertText('Y')
  await expect.poll(() => page.evaluate(() => window.documentStoryFixture.bodyText())).toBe('boXYdy untouched')
  const after = await snapshot(), typed = after.blocks[0].runs.filter(run => /[XY]/.test(run.text))
  assert.ok(typed.length > 0)
  assert.ok(typed.every(run => run.fontFamily === 'Tahoma' && run.fontSize === 25))
  assert.deepEqual(after.sectionHeaderFooters, before.sectionHeaderFooters)
  assert.deepEqual(await history(), { undo: 2, redo: 0, dirty: true })
  assert.equal((await inputState()).location.selection.focus.offset, 4)
  await expect(await characterControl('doc-font-size')).toHaveValue('25')
  await bodyBridge().focus(); await bodyBridge().press('Control+z'); await bodyBridge().press('Control+z')
  await expect.poll(() => snapshot().then(value => value.blocks)).toEqual(before.blocks)
  await bodyBridge().press('Control+y'); await bodyBridge().press('Control+y')
  await expect.poll(() => snapshot().then(value => value.blocks)).toEqual(after.blocks)
  const saved = await page.evaluate(() => window.documentStoryFixture.saveReopen())
  assert.deepEqual((await snapshot()).blocks, saved.blocks)
  assert.equal(await inputState(), undefined)
  assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
})

for (const variant of ['classic', 'grid']) test('story Ribbon family and size drive captured typing and internal reopen in ' + variant, async () => {
  await page.evaluate(layout => window.documentStoryFixture.appearance(layout === 'grid', layout), variant)
  await openHeader(); await nativeSelection(5)
  const before = await snapshot()
  await setCharacterControl('doc-font-family', 'Tahoma')
  await setCharacterControl('doc-font-size', 25)
  await expect(storyBridge()).toBeFocused()
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
  assert.deepEqual((await inputState()).marks, { fontFamily: 'Tahoma', fontSize: 25 })
  await page.keyboard.insertText('X'); await page.keyboard.insertText('Y')
  await expect(storyBridge()).toHaveValue('A😀\uFFFC XYword\nTail')
  const after = await snapshot(), typed = after.sectionHeaderFooters.first.storyContent.header.runs.filter(run => /[XY]/.test(run.text))
  assert.ok(typed.length > 0)
  assert.ok(typed.every(run => run.fontFamily === 'Tahoma' && run.fontSize === 25 && run.bold && run.italic && run.color === '#FF0000'))
  assert.deepEqual(after.blocks, before.blocks)
  assert.deepEqual(after.sectionHeaderFooters.first.pageFields, before.sectionHeaderFooters.first.pageFields)
  assert.deepEqual(await history(), { undo: 2, redo: 0, dirty: true })
  assert.deepEqual((await inputState()).location.range, { sectionId: 'first', story: 'header', start: 7, end: 7 })
  await expect(await characterControl('doc-font-family')).toHaveValue('Tahoma')
  await expect(await characterControl('doc-font-size')).toHaveValue('25')
  await storyBridge().focus(); await storyBridge().press('Control+z'); await storyBridge().press('Control+z')
  await expect.poll(() => snapshot().then(value => value.sectionHeaderFooters)).toEqual(before.sectionHeaderFooters)
  await storyBridge().press('Control+y'); await storyBridge().press('Control+y')
  await expect.poll(() => snapshot().then(value => value.sectionHeaderFooters)).toEqual(after.sectionHeaderFooters)
  const saved = await page.evaluate(() => window.documentStoryFixture.saveReopen())
  assert.deepEqual((await snapshot()).sectionHeaderFooters, saved.sectionHeaderFooters)
  assert.equal(await inputState(), undefined)
  assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
})

test('external body selection and partial formatting drive Ribbon values and captured synthetic composition', async () => {
  await page.evaluate(() => {
    window.documentStoryFixture.externalBodySelection(0, 4)
    window.documentStoryFixture.formatBody({ fontFamily: 'Georgia', fontSize: 28 })
  })
  await expect(await characterControl('doc-font-family')).toHaveValue('Georgia')
  await expect(await characterControl('doc-font-size')).toHaveValue('28')
  await page.evaluate(() => {
    window.documentStoryFixture.externalBodySelection(1)
    window.documentStoryFixture.formatBody({ fontSize: 29 }, ['color', 'highlight'])
  })
  await expect(bodyBridge()).toBeFocused()
  const before = await snapshot(), captured = await inputState()
  assert.equal(captured.clearedColor, true); assert.equal(captured.clearedHighlight, true)
  await bodyBridge().evaluate(element => {
    element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' }))
    element.dispatchEvent(new CompositionEvent('compositionupdate', { bubbles: true, data: '中文' }))
  })
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), { undo: 1, redo: 0, dirty: true })
  await bodyBridge().evaluate(element => {
    element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '中文' }))
    element.value = '中文'
    element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: '中文' }))
  })
  const after = await snapshot(), typed = after.blocks[0].runs.find(run => run.text === '中文')
  assert.equal(await page.evaluate(() => window.documentStoryFixture.bodyText()), 'b中文ody untouched')
  assert.deepEqual([typed.fontFamily, typed.fontSize, typed.color, typed.highlight], ['Georgia', 29, 'auto', undefined])
  assert.deepEqual(after.sectionHeaderFooters, before.sectionHeaderFooters)
  assert.deepEqual(await history(), { undo: 2, redo: 0, dirty: true })
  assert.equal((await inputState()).location.selection.focus.offset, 3)
})

test('an empty final body composition result cancels its candidate and preserves the selected source and history', async () => {
  await page.evaluate(() => window.documentStoryFixture.externalBodySelection(2, 6))
  await expect(bodyBridge()).toBeFocused()
  const before = await snapshot(), priorHistory = await history(), selected = await inputState()
  await bodyBridge().evaluate(element => {
    window.completedBodyElement = element
    element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' }))
    element.dispatchEvent(new CompositionEvent('compositionupdate', { bubbles: true, data: '候选' }))
    // Some native cancellation paths omit a final empty compositionupdate.
    element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '' }))
    element.value = '候选'
    element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertCompositionText', data: '候选' }))
  })
  await expect.poll(() => page.evaluate(() => !window.completedBodyElement.isConnected)).toBe(true)
  await expect(bodyBridge()).toBeFocused()
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), priorHistory)
  assert.deepEqual((await inputState()).location, selected.location)
})

test('completed body IME retires synchronous and delayed native echoes without swallowing identical later input or duplicating revisions', async () => {
  await page.evaluate(() => {
    window.documentStoryFixture.trackLocalEdits()
    window.documentStoryFixture.externalBodySelection(2)
    window.documentStoryFixture.formatBody({ bold: true, fontSize: 23 })
  })
  await expect(bodyBridge()).toBeFocused()
  const before = await snapshot(), depth = (await history()).undo
  await bodyBridge().evaluate(element => {
    window.completedBodyElement = element
    element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' }))
    element.dispatchEvent(new CompositionEvent('compositionupdate', { bubbles: true, data: '中文' }))
    element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '中文' }))
    element.dispatchEvent(new InputEvent('beforeinput', { bubbles: true, cancelable: true, inputType: 'insertFromComposition', data: '中文' }))
    element.value = '中文'
    element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertFromComposition', data: '中文' }))
  })
  await expect.poll(() => page.evaluate(() => !window.completedBodyElement.isConnected)).toBe(true)
  await expect(bodyBridge()).toBeFocused()
  const committed = await snapshot()
  assert.equal(await page.evaluate(() => window.documentStoryFixture.bodyText()), 'bo中文dy untouched')
  assert.equal((await history()).undo, depth + 1)
  const revisions = committed.metadata.documentRevisions.changes
  assert.deepEqual(revisions.map(change => [change.kind, change.startOffset, change.endOffset]), [['insertion', 2, 4]])
  const typed = committed.blocks[0].runs.find(run => run.text === '中文')
  assert.equal(typed.bold, true); assert.equal(typed.fontSize, 23)
  await page.evaluate(() => {
    const element = window.completedBodyElement
    element.dispatchEvent(new InputEvent('beforeinput', { bubbles: true, cancelable: true, inputType: 'insertText', data: '中文' }))
    element.value = '中文'
    element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: '中文' }))
  })
  assert.deepEqual(await snapshot(), committed); assert.equal((await history()).undo, depth + 1)
  await page.keyboard.insertText('中文')
  await expect.poll(() => page.evaluate(() => window.documentStoryFixture.bodyText())).toBe('bo中文中文dy untouched')
  assert.equal((await history()).undo, depth + 2)
  await bodyBridge().press('Control+z'); await bodyBridge().press('Control+z')
  await expect.poll(async () => (await snapshot()).blocks).toEqual(before.blocks)
  await bodyBridge().press('Control+y'); await bodyBridge().press('Control+y')
  const after = await snapshot(), saved = await page.evaluate(() => window.documentStoryFixture.saveReopen())
  assert.deepEqual(saved.blocks, after.blocks)
  assert.deepEqual(saved.metadata.documentRevisions, after.metadata.documentRevisions)
})

test('the field-only Ribbon shows the maximum visible font size without rewriting mixed cached runs', async () => {
  await page.evaluate(() => window.documentStoryFixture.mixedField())
  await openHeader(); await nativeSelection(3, 4)
  const before = await snapshot(), fieldBefore = before.sectionHeaderFooters.first.pageFields[0]
  await expect(await characterControl('doc-font-family')).toHaveValue('')
  await expect(await characterControl('doc-font-size')).toHaveValue('小二') // 18pt; the empty cache entity is 28pt
  assert.deepEqual(await snapshot(), before)
  await setCharacterControl('doc-font-family', 'Tahoma')
  await setCharacterControl('doc-font-size', 20)
  const after = await snapshot(), field = after.sectionHeaderFooters.first.pageFields[0], cache = field.metadata.officeStoryFieldCache.runs
  const original = fieldBefore.metadata.officeStoryFieldCache.runs
  const otherProperties = runs => runs.map(({ fontFamily: _family, eastAsiaFontFamily: _eastAsia, fontSize: _size, ...run }) => run)
  assert.deepEqual(otherProperties(cache), otherProperties(original))
  assert.ok(cache.every(run => run.fontFamily === 'Tahoma' && run.eastAsiaFontFamily === 'Tahoma' && run.fontSize === 20))
  assert.equal(cache[2].metadata.entityId, 'empty-cache')
  assert.deepEqual(after.blocks, before.blocks)
  assert.deepEqual(after.sectionHeaderFooters.first.storyContent, before.sectionHeaderFooters.first.storyContent)
  assert.deepEqual([field.field, field.instruction, field.offset, field.cachedResult], [fieldBefore.field, fieldBefore.instruction, fieldBefore.offset, fieldBefore.cachedResult])
  await expect(await characterControl('doc-font-family')).toHaveValue('Tahoma')
  await expect(await characterControl('doc-font-size')).toHaveValue('20')
  assert.deepEqual(await history(), { undo: 2, redo: 0, dirty: true })
})

test('story synthetic composition captures size and explicit color clears and advances once to its exact caret', async () => {
  await openHeader(); await nativeSelection(5)
  await page.evaluate(() => window.documentStoryFixture.formatStory({ fontSize: 27 }, ['color', 'highlight']))
  await expect(storyBridge()).toBeFocused()
  const before = await snapshot(), source = await inputState()
  assert.equal(source.clearedColor, true); assert.equal(source.clearedHighlight, true)
  await startComposition(5, 5)
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
  await storyBridge().evaluate(element => {
    element.value = 'A😀\uFFFC 中文word\nTail'; element.setSelectionRange(7, 7)
    element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertCompositionText', data: '中文', isComposing: true }))
    element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '中文' }))
    element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: '中文' }))
  })
  await expect(storyBridge()).toHaveValue('A😀\uFFFC 中文word\nTail')
  const after = await snapshot(), typed = after.sectionHeaderFooters.first.storyContent.header.runs.find(run => run.text === '中文'), state = await inputState()
  assert.deepEqual([typed.fontSize, typed.color, typed.highlight, typed.bold, typed.italic], [27, 'auto', undefined, true, true])
  assert.deepEqual(after.blocks, before.blocks)
  assert.deepEqual(state.location.range, { sectionId: 'first', story: 'header', start: 7, end: 7 })
  assert.equal(state.modelRevision, source.modelRevision + 1); assert.equal(state.generation, source.generation + 1)
  assert.equal(state.clearedColor, true); assert.equal(state.clearedHighlight, true)
  assert.deepEqual(await history(), { undo: 1, redo: 0, dirty: true })
  assert.equal((await page.evaluate(() => window.documentStoryFixture.commands().filter(event => event.id === 'doc.command.set-section-header-footer'))).length, 1)
})

for (const reason of ['body-navigation', 'story-navigation', 'same-location-format', 'same-id-facade']) test('public input changes cancel the old story composition after ' + reason, async () => {
  await openHeader()
  await startComposition(5, reason === 'same-location-format' ? 5 : 9)
  await page.evaluate(value => {
    if (value === 'body-navigation') window.documentStoryFixture.externalBodySelection(2)
    else if (value === 'story-navigation') window.documentStoryFixture.externalStorySelection(1, 1, 'footer')
    else if (value === 'same-location-format') window.documentStoryFixture.formatStory({ fontSize: 31 })
    else window.documentStoryFixture.rebindSame()
  }, reason)
  if (reason === 'body-navigation') await expect(bodyBridge()).toBeFocused()
  else if (reason === 'story-navigation') await expect(page.getByLabel('编辑页脚', { exact: true })).toBeFocused()
  else await expect(storyBridge()).toBeFocused()
  await expect.poll(() => page.evaluate(() => !window.staleStoryElement.isConnected)).toBe(true)
  const before = await snapshot(), state = await inputState(), beforeHistory = await history()
  await staleStoryEvents()
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await inputState(), state); assert.deepEqual(await history(), beforeHistory)
  assert.equal(before.sectionHeaderFooters.first.header, 'A😀 word\nTail')
  if (reason === 'same-location-format') assert.equal(state.marks.fontSize, 31)
})

for (const reason of ['same-location-format', 'same-id-facade']) test('body public session changes cancel a draft without accepting its stale composition end after ' + reason, async () => {
  await page.evaluate(() => {
    window.documentStoryFixture.externalBodySelection(2)
    window.documentStoryFixture.formatBody({ fontSize: 24 })
  })
  await expect(bodyBridge()).toBeFocused()
  await bodyBridge().evaluate(element => {
    window.staleBodyElement = element
    element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' }))
    element.dispatchEvent(new CompositionEvent('compositionupdate', { bubbles: true, data: '拼' }))
  })
  await page.evaluate(value => {
    if (value === 'same-location-format') window.documentStoryFixture.formatBody({ fontSize: 31 })
    else window.documentStoryFixture.rebindSame()
  }, reason)
  await expect.poll(() => page.evaluate(() => !window.staleBodyElement.isConnected)).toBe(true)
  const before = await snapshot(), state = await inputState()
  await page.evaluate(() => {
    const element = window.staleBodyElement
    element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '错误' }))
    element.value = '错误'
    element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: '错误' }))
  })
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await inputState(), state)
  assert.equal(state.marks.fontSize, reason === 'same-location-format' ? 31 : 24)
  assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
})

test('navigation and a new caret format inside story commit publication survive the older result and advance', async () => {
  await openHeader(); await nativeSelection(5, 9)
  await page.evaluate(() => window.documentStoryFixture.navigateOnStoryCommit())
  await page.keyboard.insertText('新词')
  await expect(bodyBridge()).toBeFocused()
  const after = await snapshot(), state = await inputState()
  assert.equal(after.sectionHeaderFooters.first.header, 'A😀 新词\nTail')
  assert.equal(state.location.kind, 'body'); assert.equal(state.location.selection.focus.offset, 2); assert.equal(state.marks.fontSize, 31)
  await expect(await characterControl('doc-font-size')).toHaveValue('31')
  assert.deepEqual(await history(), { undo: 1, redo: 0, dirty: true })
  assert.equal((await page.evaluate(() => window.documentStoryFixture.commands().filter(event => event.id === 'doc.operation.advance-input-marks'))).length, 0)
})

test('a same-text native rewrite restores a rejected range and then inherits its first character on an identical retry', async () => {
  await page.evaluate(() => window.documentStoryFixture.simpleStory())
  await openHeader('aaa'); await nativeSelection(0, 3)
  const before = await snapshot()
  await page.evaluate(() => window.documentStoryFixture.cancelEdits(true))
  await page.keyboard.insertText('aaa')
  await expect(storyBridge()).toHaveValue('aaa')
  await expect.poll(() => storyBridge().evaluate(element => [element.selectionStart, element.selectionEnd])).toEqual([0, 3])
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
  await page.evaluate(() => window.documentStoryFixture.cancelEdits(false))
  await page.keyboard.insertText('aaa')
  await expect.poll(() => storyBridge().evaluate(element => [element.selectionStart, element.selectionEnd])).toEqual([3, 3])
  const after = await snapshot(), runs = after.sectionHeaderFooters.first.storyContent.header.runs.filter(run => run.text)
  assert.deepEqual(runs.map(run => [run.text, run.fontFamily, run.fontSize, run.bold, run.italic]), [['aaa', 'Georgia', 24, true, false]])
  assert.deepEqual(await history(), { undo: 1, redo: 0, dirty: true })
  assert.deepEqual((await inputState()).location.range, { sectionId: 'first', story: 'header', start: 3, end: 3 })
})

test('closing the document from story input publication does not read or focus the disposed facade after a successful commit', async () => {
  await openHeader(); await nativeSelection(5, 9)
  await page.evaluate(() => window.documentStoryFixture.closeOnStoryCommit())
  await page.keyboard.insertText('新词')
  await expect.poll(() => snapshot().then(value => value.id)).not.toBe('story-browser')
  assert.deepEqual(await page.evaluate(() => window.documentStoryFixture.closedDocumentIds()), ['story-browser'])
  assert.ok((await page.evaluate(() => window.documentStoryFixture.notices())).every(message => !message.includes('Document not found')))
  assert.deepEqual(await history(), { undo: 0, redo: 0, dirty: false })
})

test.each(['classic', 'grid'])('history buttons and dispatched requests obey the current unit and independent command locks (%s)', async variant => {
  await page.evaluate(v => { window.documentStoryFixture.appearance(false, v); window.documentStoryFixture.externalBodySelection(2) }, variant)
  const requests = () => page.evaluate(() => window.documentStoryFixture.historyRequests())
  const replay = direction => page.evaluate(d => window.documentStoryFixture.replayFromRibbon(d), direction)
  await expect(bodyBridge()).toBeFocused()
  await replay('undo'); assert.deepEqual(await requests(), [])
  await page.keyboard.insertText('X')
  const after = await snapshot(), depth = await history()
  const undo = (await homeItem('doc-undo')).getByRole('button'), redo = (await homeItem('doc-redo')).getByRole('button')
  await page.evaluate(() => window.documentStoryFixture.lockHistory('undo', 'other-doc'))
  await expect(undo).toBeEnabled(); await expect(redo).toBeDisabled()
  await page.evaluate(() => { const f = window.documentStoryFixture; f.lockHistory('undo'); f.lockHistory('undo'); f.releaseHistoryLock() })
  await expect(undo).toBeDisabled()
  await replay('undo'); await bodyBridge().press('Control+z')
  assert.deepEqual(await requests(), []); assert.deepEqual(await history(), depth); assert.deepEqual(await snapshot(), after)
  await page.evaluate(() => window.documentStoryFixture.releaseHistoryLock())
  await expect(undo).toBeEnabled(); await undo.click()
  await expect(redo).toBeEnabled()
  await page.evaluate(() => window.documentStoryFixture.lockHistory('redo'))
  await expect(redo).toBeDisabled(); await replay('redo'); await bodyBridge().press('Control+y')
  assert.deepEqual((await requests()).map(r => r.direction), ['undo'])
  await page.evaluate(() => window.documentStoryFixture.releaseHistoryLock())
  await redo.click()
  assert.deepEqual(await snapshot(), after)
  assert.deepEqual((await requests()).map(r => r.direction), ['undo', 'redo'])
})

test('a pending composition, inactive view or changed studio unit cannot dispatch document history', async () => {
  await page.evaluate(() => { const f = window.documentStoryFixture; f.useHistoryStudio(); f.externalBodySelection(2) })
  await expect(bodyBridge()).toBeFocused(); await page.keyboard.insertText('X')
  const before = await history()
  await bodyBridge().dispatchEvent('compositionstart', { data: '' })
  await expect((await homeItem('doc-undo')).getByRole('button')).toBeDisabled()
  await page.evaluate(() => window.documentStoryFixture.replayFromRibbon('undo'))
  assert.deepEqual(await history(), before)
  await bodyBridge().dispatchEvent('compositionend', { data: '' })
  await expect((await homeItem('doc-undo')).getByRole('button')).toBeEnabled()
  assert.equal(await page.evaluate(() => window.documentStoryFixture.replayAfterWorkbookActivation()), 'workbook')
  await page.evaluate(() => window.documentStoryFixture.show(false))
  await expect(bodyBridge()).toHaveCount(0)
  await page.evaluate(() => window.documentStoryFixture.replayFromRibbon('undo'))
  assert.deepEqual(await page.evaluate(() => window.documentStoryFixture.historyRequests()), [])
  assert.deepEqual(await history(), before)
})

test('a canceled UI undo keeps its captured input preferences and a successful retry clears them', async () => {
  await page.evaluate(() => window.documentStoryFixture.externalBodySelection(2))
  await expect(bodyBridge()).toBeFocused()
  await setCharacterControl('doc-font-size', 25)
  await expect(bodyBridge()).toBeFocused(); await page.keyboard.insertText('X')
  const before = await snapshot(), state = await inputState()
  await page.evaluate(() => window.documentStoryFixture.cancelUndo(true))
  await bodyBridge().press('Control+z')
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await inputState(), state)
  assert.deepEqual(await page.evaluate(() => window.documentStoryFixture.historyRequests()), [{ direction: 'undo', unitId: 'story-browser' }])
  assert.deepEqual(await history(), { undo: 1, redo: 0, dirty: true })
  assert.ok((await page.evaluate(() => window.documentStoryFixture.notices())).some(message => message.includes('canceled')))
  await page.evaluate(() => window.documentStoryFixture.cancelUndo(false))
  await bodyBridge().press('Control+z')
  await expect.poll(() => page.evaluate(() => window.documentStoryFixture.bodyText())).toBe('body untouched')
  assert.deepEqual((await inputState()).marks, {})
  assert.deepEqual(await page.evaluate(() => window.documentStoryFixture.historyRequests()), [{ direction: 'undo', unitId: 'story-browser' }, { direction: 'undo', unitId: 'story-browser' }])
  assert.deepEqual(await history(), { undo: 0, redo: 1, dirty: false })
})

test.each(['classic', 'grid'])('ONLYOFFICE case menu preserves rich selection, one production history and reopening in %s', async variant => {
  await page.evaluate(value => { window.documentStoryFixture.caseDocument(); window.documentStoryFixture.appearance(value === 'grid', value); window.documentStoryFixture.externalBodySelection(4, 10) }, variant)
  await expect(bodyBridge()).toBeFocused()
  await (await homeItem('doc-change-case')).getByRole('button').click()
  await page.getByRole('menuitem', { name: '大写', exact: true }).click()
  await expect.poll(() => page.evaluate(() => window.documentStoryFixture.bodyText())).toBe('pre STRASSE post')
  assert.deepEqual(await history(), { undo: 1, redo: 0, dirty: true })
  const after = await snapshot()
  // Case conversion preserves per-code-point source spans (ß expands to SS).
  // Assert the style of every displayed character independently of run splitting.
  assert.deepEqual(after.blocks[0].runs.flatMap(run => [...run.text].map(char => [char, run.bold, run.italic, run.underline])),
    [['pre ', false, true, false], ['STRASSE', true, false, false], [' post', false, false, true]]
      .flatMap(([text, ...style]) => [...text].map(char => [char, ...style])))
  await expect(bodyBridge()).toBeFocused()
  await bodyBridge().press('Control+z'); await expect.poll(() => page.evaluate(() => window.documentStoryFixture.bodyText())).toBe('pre straße post')
  await bodyBridge().press('Control+y'); await expect.poll(() => page.evaluate(() => window.documentStoryFixture.bodyText())).toBe('pre STRASSE post')
  const reopened = await page.evaluate(() => window.documentStoryFixture.saveReopen())
  assert.deepEqual(reopened.blocks, after.blocks)
})

test('case commands preserve the original candidate during composition and an inactive workbench', async () => {
  await page.evaluate(() => { window.documentStoryFixture.caseDocument(); window.documentStoryFixture.externalBodySelection(4, 10) })
  await expect(bodyBridge()).toBeFocused()
  await bodyBridge().evaluate(element => element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' })))
  const before = await snapshot(), depth = await history()
  await expect((await homeItem('doc-change-case')).getByRole('button')).toBeDisabled()
  await page.evaluate(() => window.documentStoryFixture.caseDispatch('upper'))
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), depth)
  await page.evaluate(() => window.documentStoryFixture.show(false))
  await expect(bodyBridge()).toHaveCount(0)
  await page.evaluate(() => window.documentStoryFixture.caseDispatch('upper'))
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), depth)
})

test.each(['classic', 'grid'])('font size buttons, SDK bracket shortcuts and pending typing use real history in %s', async variant => {
  await page.evaluate(value => {
    window.documentStoryFixture.fontSizeDocument(false); window.documentStoryFixture.appearance(value === 'grid', value)
    window.documentStoryFixture.externalBodySelection(0, 4)
  }, variant)
  await expect(bodyBridge()).toBeFocused()
  const initial = await snapshot(), depth = (await history()).undo
  await bodyBridge().dispatchEvent('keydown', { key: ']', code: 'BracketRight', ctrlKey: true, metaKey: true })
  assert.deepEqual(await snapshot(), initial); assert.equal((await history()).undo, depth)
  await (await homeItem('doc-font-size-increase')).getByRole('button').click()
  await expect.poll(async () => (await snapshot()).blocks[0].runs.map(run => run.fontSize)).toEqual([11, 22])
  await expect(bodyBridge()).toBeFocused(); assert.equal((await history()).undo, depth + 1)
  await bodyBridge().dispatchEvent('keydown', { key: '[', code: 'BracketLeft', ctrlKey: true })
  await expect.poll(async () => (await snapshot()).blocks[0].runs.map(run => run.fontSize)).toEqual([10, 20])
  await bodyBridge().press('Control+z')
  await expect.poll(async () => (await snapshot()).blocks[0].runs.map(run => run.fontSize)).toEqual([11, 22])
  await bodyBridge().press('Control+y')
  await expect.poll(async () => (await snapshot()).blocks[0].runs.map(run => run.fontSize)).toEqual([10, 20])
  await page.evaluate(() => window.documentStoryFixture.externalBodySelection(4))
  const beforeTyping = await snapshot(), typingDepth = (await history()).undo
  await bodyBridge().dispatchEvent('keydown', { key: ']', code: 'BracketRight', metaKey: true })
  await bodyBridge().dispatchEvent('keydown', { key: ']', code: 'BracketRight', metaKey: true })
  assert.deepEqual(await snapshot(), beforeTyping); assert.equal((await history()).undo, typingDepth)
  assert.equal((await inputState()).marks.fontSize, 24)
  await bodyBridge().press('z')
  await expect.poll(async () => (await snapshot()).blocks[0].runs.at(-1).fontSize).toBe(24)
  assert.deepEqual((await snapshot()).sectionHeaderFooters, initial.sectionHeaderFooters)
  const changed = (await snapshot()).blocks, saved = await page.evaluate(() => window.documentStoryFixture.saveReopen())
  assert.deepEqual(saved.blocks, changed); assert.deepEqual((await snapshot()).blocks, changed)
})

test.each([['flat', 'classic'], ['rich', 'grid']])('%s header font size shortcuts keep mixed runs, source selection and body intact in %s', async (kind, variant) => {
  await page.evaluate(value => { window.documentStoryFixture.fontSizeDocument(value.kind === 'rich'); window.documentStoryFixture.appearance(value.variant === 'grid', value.variant) }, { kind, variant })
  await (await homeItem('doc-header-footer')).getByRole('button').click()
  const bridge = kind === 'flat' ? storyBridge() : bodyBridge()
  await expect(bridge).toBeFocused()
  if (kind === 'flat') await nativeSelection(2)
  else { await bridge.press('Control+Home'); await bridge.press('ArrowRight'); await bridge.press('ArrowRight') }
  const before = await snapshot(), location = (await inputState()).location, depth = (await history()).undo
  const sizes = async () => {
    const content = (await snapshot()).sectionHeaderFooters.first.storyContent.header
    return (kind === 'flat' ? content.runs : content.blocks[0].runs).map(run => run.fontSize)
  }
  await bridge.dispatchEvent('keydown', { key: ']', code: 'BracketRight', ctrlKey: true, metaKey: true })
  assert.deepEqual(await snapshot(), before); assert.equal((await history()).undo, depth)
  await bridge.dispatchEvent('keydown', { key: ']', code: 'BracketRight', ctrlKey: true })
  await expect.poll(sizes).toEqual([11, 22]); assert.equal((await history()).undo, depth + 1)
  assert.deepEqual((await inputState()).location, location); assert.deepEqual((await snapshot()).blocks, before.blocks)
  await bridge.press('Control+z'); await expect.poll(sizes).toEqual([10, 20])
  await bridge.press('Control+y'); await expect.poll(sizes).toEqual([11, 22])
  await expect(bridge).toBeFocused()
  const changed = (await snapshot()).sectionHeaderFooters, saved = await page.evaluate(() => window.documentStoryFixture.saveReopen())
  assert.deepEqual(saved.sectionHeaderFooters, changed)
})

test('font-size keyboard and delayed Ribbon actions respect composition, disabled controls and deactivation', async () => {
  await page.evaluate(() => { window.documentStoryFixture.fontSizeDocument(false); window.documentStoryFixture.externalBodySelection(0, 4) })
  await expect(bodyBridge()).toBeFocused()
  await bodyBridge().dispatchEvent('compositionstart', { data: '' })
  const before = await snapshot(), depth = await history()
  await expect((await homeItem('doc-font-size-increase')).getByRole('button')).toBeDisabled()
  await expect((await homeItem('doc-font-size-decrease')).getByRole('button')).toBeDisabled()
  await bodyBridge().dispatchEvent('keydown', { key: ']', code: 'BracketRight', ctrlKey: true })
  await page.evaluate(() => window.documentStoryFixture.fontSizeDispatch(1))
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), depth)
  await page.evaluate(() => window.documentStoryFixture.show(false))
  await page.evaluate(() => window.documentStoryFixture.fontSizeDispatch(-1))
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), depth)
})

// Flat header typing formats and DOCX reopening are exercised by the production
// workbench case "header nonbreaking shortcuts retain typing format, history and native DOCX content".
test.each(['body', 'rich'])('nonbreaking shortcuts insert through the real %s editor, history and saveModel reopening', async kind => {
  await page.evaluate(value => window.documentStoryFixture.fontSizeDocument(value === 'rich'), kind)
  if (kind === 'body') await page.evaluate(() => window.documentStoryFixture.externalBodySelection(2))
  else await (await homeItem('doc-header-footer')).getByRole('button').click()
  const bridge = bodyBridge()
  await expect(bridge).toBeFocused()
  if (kind === 'rich') { await bridge.press('Control+Home'); await bridge.press('ArrowRight'); await bridge.press('ArrowRight') }
  if (kind === 'body') await page.evaluate(() => window.documentStoryFixture.formatBody({ fontSize: 29 }))
  const before = await snapshot(), depth = (await history()).undo
  const currentText = async () => {
    const value = await snapshot()
    return kind === 'body' ? value.blocks[0].runs.map(run => run.text).join('') : value.sectionHeaderFooters.first.header
  }
  await bridge.dispatchEvent('keydown', { key: ' ', code: 'Space', ctrlKey: true, shiftKey: true })
  await expect.poll(currentText).toBe('ab\u00a0CD'); assert.equal((await history()).undo, depth + 1)
  await expect(bridge).toBeFocused()
  await bridge.dispatchEvent('keydown', { key: '_', code: 'Minus', metaKey: true, shiftKey: true })
  await expect.poll(currentText).toBe('ab\u00a0\u2011CD'); assert.equal((await history()).undo, depth + 2)
  const after = await snapshot()
  if (kind === 'body') assert.deepEqual(after.sectionHeaderFooters, before.sectionHeaderFooters)
  else assert.deepEqual(after.blocks, before.blocks)
  if (kind === 'body') {
    const runs = after.blocks[0].runs
    assert.equal(runs.find(run => run.text.includes('\u00a0')).fontSize, 29)
    assert.equal(runs.find(run => run.text.includes('\u2011')).fontSize, 29)
  }
  await bridge.press('Control+z'); await expect.poll(currentText).toBe('ab\u00a0CD')
  await bridge.press('Control+y'); await expect.poll(currentText).toBe('ab\u00a0\u2011CD')
  const saved = await page.evaluate(() => window.documentStoryFixture.saveReopen())
  assert.deepEqual(saved.blocks, after.blocks); assert.deepEqual(saved.sectionHeaderFooters, after.sectionHeaderFooters)
})

test.each(['body', 'flat'])('%s nonbreaking shortcuts reject composition and a detached input owner', async kind => {
  await page.evaluate(() => window.documentStoryFixture.fontSizeDocument(false))
  if (kind === 'body') await page.evaluate(() => window.documentStoryFixture.externalBodySelection(2))
  else { await (await homeItem('doc-header-footer')).getByRole('button').click(); await nativeSelection(2) }
  const bridge = kind === 'flat' ? storyBridge() : bodyBridge()
  await expect(bridge).toBeFocused()
  await bridge.evaluate(element => {
    window.nonbreakingStaleInput = element
    element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' }))
  })
  const before = await snapshot(), depth = await history()
  await bridge.dispatchEvent('keydown', { key: ' ', code: 'Space', ctrlKey: true, shiftKey: true, isComposing: true })
  await bridge.dispatchEvent('keydown', { key: '_', code: 'Minus', ctrlKey: true, shiftKey: true })
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), depth)
  await page.evaluate(() => window.documentStoryFixture.show(false))
  await page.evaluate(() => window.nonbreakingStaleInput.dispatchEvent(new KeyboardEvent('keydown', {
    bubbles: true, key: ' ', code: 'Space', ctrlKey: true, shiftKey: true,
  })))
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), depth)
})

test('a denied header cannot insert nonbreaking characters from either platform shortcut', async () => {
  await page.evaluate(() => window.documentStoryFixture.fontSizeDocument(false))
  await (await homeItem('doc-header-footer')).getByRole('button').click(); await nativeSelection(2)
  await page.evaluate(() => window.documentStoryFixture.readonly())
  await expect(storyBridge()).toHaveAttribute('readonly', '')
  const before = await snapshot(), depth = await history()
  await storyBridge().dispatchEvent('keydown', { key: ' ', code: 'Space', ctrlKey: true, shiftKey: true })
  await storyBridge().dispatchEvent('keydown', { key: '_', code: 'Minus', metaKey: true, shiftKey: true })
  assert.deepEqual(await snapshot(), before); assert.deepEqual(await history(), depth)
})

test('production pagination shows SHY only at its wrap and widening keeps saved author text intact', async () => {
  await page.evaluate(() => window.documentStoryFixture.softHyphenDocument())
  await expect.poll(() => page.evaluate(() => window.documentStoryFixture.ready())).toBe(true)
  const glyphs = () => page.evaluate(() => window.documentStoryFixture.softHyphenGlyphs())
  await expect.poll(async () => (await glyphs()).flatMap(line => line.glyphs).some(glyph => glyph.displayText?.includes('-'))).toBe(true)
  const before = await snapshot(), narrow = await glyphs(), source = 'antidisestab\u00adlishmentarianism'
  assert.equal(before.blocks[0].runs.map(run => run.text).join(''), source)
  assert.equal(narrow.flatMap(line => line.glyphs).map(glyph => glyph.text).join(''), source)
  for (const glyph of narrow.flatMap(line => line.glyphs)) assert.equal(source.slice(glyph.offset, glyph.end), glyph.text)
  await page.evaluate(() => window.documentStoryFixture.softHyphenWiden())
  await expect.poll(() => page.evaluate(() => window.documentStoryFixture.ready())).toBe(true)
  await expect.poll(async () => (await glyphs()).length).toBe(1)
  assert.ok((await glyphs())[0].glyphs.every(glyph => glyph.displayText === undefined))
  const saved = await page.evaluate(() => window.documentStoryFixture.saveReopen())
  assert.deepEqual(saved.blocks, before.blocks); assert.equal(saved.blocks[0].runs.map(run => run.text).join(''), source)
})

test.each(['body', 'flat'])('clearing a %s whitespace caret resets paragraph and subsequent typing through the real Ribbon', async kind => {
  await page.evaluate(value => window.documentStoryFixture.paragraphWhitespace(value), kind)
  if (kind === 'body') await page.evaluate(() => window.documentStoryFixture.externalBodySelection(1))
  else { await (await homeItem('doc-header-footer')).getByRole('button').click(); await nativeSelection(1) }
  const bridge = kind === 'flat' ? storyBridge() : bodyBridge()
  await expect(bridge).toBeFocused()
  await setCharacterControl('doc-font-size', 31)
  await (await homeItem('doc-clear-format')).getByRole('button').click()
  await expect(bridge).toBeFocused()
  const beforeTyping = await snapshot(), depth = (await history()).undo
  assert.equal((await inputState()).marks.fontSize, kind === 'body' ? beforeTyping.defaultStyle.text.fontSize : 9)
  assert.equal((await inputState()).marks.highlight, undefined)
  await page.keyboard.insertText('X')
  const after = await snapshot(), runs = kind === 'body' ? after.blocks[0].runs : after.sectionHeaderFooters.first.storyContent.header.runs
  const typed = runs.find(run => run.text.includes('X'))
  assert.equal(typed.fontSize, kind === 'body' ? after.defaultStyle.text.fontSize : 9); assert.equal(typed.bold, false); assert.equal(typed.highlight, undefined)
  assert.equal((await history()).undo, depth + 1)
  const saved = await page.evaluate(() => window.documentStoryFixture.saveReopen())
  assert.deepEqual(saved.blocks, after.blocks); assert.deepEqual(saved.sectionHeaderFooters, after.sectionHeaderFooters)
})

test('paragraph spacing add/remove entries update their labels and share production undo', async () => {
  await page.evaluate(() => { window.documentStoryFixture.paragraphWhitespace('body'); window.documentStoryFixture.externalBodySelection(1) })
  const toggle = async label => {
    await (await homeItem('doc-line-height')).getByRole('button').click()
    await page.getByRole('menuitem', { name: label, exact: true }).click()
  }
  await toggle('增加段前间距')
  await expect.poll(async () => (await snapshot()).blocks[0].style.spaceBefore).toBe(16)
  await toggle('删除段前间距')
  await expect.poll(async () => (await snapshot()).blocks[0].style.spaceBefore).toBe(0)
  await bodyBridge().press('Control+z')
  await expect.poll(async () => (await snapshot()).blocks[0].style.spaceBefore).toBe(16)
})

// Automatic/contextual header spacing, the following paragraph, restored focus,
// undo/redo and reopening are covered by tests/browser/document-workbench.spec.ts:
// "header paragraph settings retain the other paragraph and replay their own history".


test.each(['header', 'footer'])('Insert disables new text comments in a rich %s, without disabling the comment panel', async area => {
  await page.evaluate(() => {
    window.documentStoryFixture.richStories()
    window.documentStoryFixture.externalBodySelection(2, 6)
  })
  const insert = page.getByRole('tab', { name: /^插\s*入$/ })
  await insert.click()
  await expect((await homeItem('doc-comment-add')).getByRole('button')).toBeEnabled()
  await page.getByRole('tab', { name: /^开\s*始$/ }).click()
  await (await homeItem('doc-header-footer')).getByRole('button').click()
  if (area === 'footer') await page.getByRole('button', { name: '转到页脚', exact: true }).click()
  await bodyBridge().focus()
  await bodyBridge().press('Control+A')
  await expect.poll(async () => (await inputState()).location.host?.story).toBe(area)
  await expect.poll(async () => { const { anchor, focus } = (await inputState()).location.selection; return anchor.offset !== focus.offset }).toBe(true)
  await insert.click()
  await expect((await homeItem('doc-comment-add')).getByRole('button')).toBeDisabled()
  await (await homeItem('doc-comment-toggle')).getByRole('button').click()
  const dock = page.locator('.document-comments-dock')
  await expect(dock).toBeVisible()
  await expect.poll(() => dock.evaluate(el => Math.round(el.getBoundingClientRect().width))).toBe(320)
})
