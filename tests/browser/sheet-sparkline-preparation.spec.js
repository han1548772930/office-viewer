import assert from 'node:assert/strict'
import { fileURLToPath } from 'node:url'
import { expect, test } from '@playwright/test'

const fixturePath = fileURLToPath(new URL('../../packages/office-studio/tests/fixtures/sheet-sparkline-workbench.html', import.meta.url))
const fixtureURL = `/@fs/${fixturePath.replaceAll('\\', '/')}`
const errors = []
test.use({ viewport: { width: 1440, height: 1100 } })
test.beforeEach(async ({ page }) => {
  errors.length = 0
  page.on('pageerror', error => errors.push(error.message))
  await page.addInitScript(() => Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined }))
  await page.goto(fixtureURL)
  await page.waitForFunction(() => Boolean(window.sparklineFixture))
})
test.afterEach(async ({ page }) => {
  await page.evaluate(() => window.sparklineFixture?.dispose())
  assert.deepEqual(errors, [])
})

test('the production screenshot waits for prepared samples and does not create content history', async ({ page }) => {
  const before = await page.evaluate(() => window.sparklineFixture.state())
  const result = await page.evaluate(async () => {
    const canvas = document.querySelector('[role=grid][aria-label=工作表画布]').__vueParentComponent.exposed
    const range = { startRow: 0, endRow: 0, startCol: 6, endCol: 6 }
    await canvas.prepareScreenshot(range)
    const source = canvas.getScreenshot(range)
    return { source, state: window.sparklineFixture.state() }
  })
  assert.match(result.source, /^data:image\/png;base64,/); assert.ok(result.source.length > 100)
  assert.deepEqual(result.state.model, before.model); assert.deepEqual(result.state.history, before.history)
  await expect(page.getByRole('grid', { name: '工作表画布', exact: true })).toHaveAttribute('aria-busy', 'false')
})

test('a model edit cancels the old large-source screenshot preparation and the new owner remains usable', async ({ page }) => {
  const result = await page.evaluate(async () => {
    const model = window.sparklineFixture.state().model
    // 8,192 source coordinates keep this in the large-source Worker path.
    model.sheets[0].cells['0:6'].sparkline.sourceRange = 'B1:E2048'
    await window.sparklineFixture.mount({ model })
    const grid = document.querySelector('[role=grid][aria-label=工作表画布]')
    const pending = grid.getAttribute('aria-busy') === 'true', canvas = grid.__vueParentComponent.exposed
    const range = { startRow: 0, endRow: 0, startCol: 6, endCol: 6 }
    const old = canvas.prepareScreenshot(range).then(() => 'accepted', error => error.code)
    await window.sparklineFixture.editCell('B1', 123)
    const status = await old
    await canvas.prepareScreenshot(range)
    return { pending, status, source: canvas.getScreenshot(range), state: window.sparklineFixture.state() }
  })
  assert.equal(result.pending, true)
  assert.ok(['COMPUTE_CANCELLED', 'COMPUTE_STALE_RESULT'].includes(result.status))
  assert.match(result.source, /^data:image\/png;base64,/)
  assert.equal(result.state.model.sheets[0].cells['0:1'].value, 123)
  assert.equal(result.state.history.undo, 1)
})
