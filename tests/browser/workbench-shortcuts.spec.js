import assert from 'node:assert/strict'
import { fileURLToPath } from 'node:url'
import { test } from '@playwright/test'
const fixturePath=fileURLToPath(new URL('../../packages/office-studio/tests/fixtures/workbench-shortcuts.html',import.meta.url))
let page
test.beforeEach(async ({page: current})=>{page=current; await page.goto('/@fs/'+fixturePath.replaceAll('\\','/')); await page.waitForFunction(()=>!!window.fixture)})
test('focused owner dispatches once; overlapping disables restore only after both owners release', async () => {
  await page.locator('#a').focus(); await page.keyboard.press('Control+Shift+K')
  assert.deepEqual(await page.evaluate(() => fixture.calls.splice(0)), ['first'])
  await page.evaluate(() => { fixture.one = fixture.first.disableShortcut(); fixture.two = fixture.first.disableShortcut() })
  await page.keyboard.press('Control+Shift+K')
  await page.evaluate(() => fixture.one.dispose()); await page.keyboard.press('Control+Shift+K')
  assert.deepEqual(await page.evaluate(() => fixture.calls.splice(0)), [])
  await page.evaluate(() => fixture.two.dispose()); await page.keyboard.press('Control+Shift+K')
  assert.deepEqual(await page.evaluate(() => fixture.calls.splice(0)), ['first'])
  await page.locator('#b').focus()
  assert.equal(await page.evaluate(() => fixture.first.triggerShortcut('Ctrl+Shift+K')), false)
  assert.equal(await page.evaluate(() => fixture.second.triggerShortcut('Ctrl+Shift+K')), true)
  assert.deepEqual(await page.evaluate(() => fixture.calls.splice(0)), ['second'])
})

test('composition, inactive sessions, callback reentry and command permissions remain effective', async () => {
  await page.locator('#a').focus()
  assert.equal(await page.evaluate(() => fixture.first.dispatchShortcutEvent(new KeyboardEvent('keydown', { key: 'K', ctrlKey: true, shiftKey: true, isComposing: true }))), false)
  await page.evaluate(() => { fixture.state.current = false }); await page.keyboard.press('Control+Shift+K')
  assert.deepEqual(await page.evaluate(() => fixture.calls.splice(0)), [])
  await page.evaluate(() => { fixture.state.current = true; fixture.reentrant = fixture.first.registerShortcut({ id: 'switch', binding: 'Ctrl+Shift+K', commandId: 'wrong',
    when: () => { fixture.api.activeWorkbookId = 'changed'; return true } }) })
  await page.keyboard.press('Control+Shift+K')
  assert.deepEqual(await page.evaluate(() => fixture.calls.splice(0)), [])
  await page.evaluate(() => { fixture.reentrant.dispose(); fixture.first.registerShortcut({ id: 'denied', binding: 'Ctrl+Shift+D', commandId: 'denied', params: { denied: true } }) })
  await page.keyboard.press('Control+Shift+D')
  assert.deepEqual(await page.evaluate(() => fixture.errors.splice(0)), ['permission'])
})

test('disposing a shortcut owner removes capture listeners and leaves other instances usable', async () => {
  await page.locator('#a').focus(); await page.evaluate(() => fixture.first.dispose())
  await page.keyboard.press('Control+Shift+K')
  assert.deepEqual(await page.evaluate(() => fixture.calls.splice(0)), [])
  await page.locator('#b').focus(); await page.keyboard.press('Control+Shift+K')
  assert.deepEqual(await page.evaluate(() => fixture.calls.splice(0)), ['second'])
})
