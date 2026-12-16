import assert from 'node:assert/strict'
import { fileURLToPath } from 'node:url'
import { expect, test } from '@playwright/test'
import { chooseAntSelect } from '../../packages/office-studio/tests/ant-select-browser-helpers.js'
import { wasmTaskFixture } from './wasm-task-fixtures.ts'

const fixtureURL = '/@fs/' + fileURLToPath(new URL('../../packages/office-studio/tests/fixtures/slicer-connections-workbench.html', import.meta.url)).replaceAll('\\', '/')
const parserURL = '/@fs/' + fileURLToPath(new URL('../../packages/office-studio/src/services/wasmAdapter.ts', import.meta.url)).replaceAll('\\', '/')
const errors = []
test.use({ viewport: { width: 1600, height: 1100 } })
const call = (page, method, ...args) => page.evaluate(({ method, args }) => window.slicerConnectionsFixture[method](...args), { method, args })
async function dataButton(page, name) {
  await page.getByRole('tab', { name: '数据', exact: true }).click()
  let button = page.getByRole('button', { name, exact: true })
  if (!await button.count()) {
    await page.getByRole('button', { name: '更多功能', exact: true }).click()
    button = page.getByRole('dialog', { name: '更多功能', exact: true }).getByRole('button', { name, exact: true })
  }
  return button
}
test.beforeEach(async ({ page }) => {
  errors.length = 0
  page.on('pageerror', error => errors.push(error.message))
  await page.addInitScript(() => Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined }))
  await page.goto(fixtureURL)
  await page.waitForFunction(() => Boolean(window.slicerConnectionsFixture))
})
test.afterEach(async ({ page }) => {
  await page.evaluate(() => window.slicerConnectionsFixture?.dispose())
  assert.deepEqual(errors, [])
})

for (const variant of ['classic', 'grid']) test(`${variant} derives source-specific slicer and timeline availability from Canvas selections`, async ({ page }) => {
  await call(page, 'appearance', false, variant)
  await call(page, 'selectRange', 'A1')
  await expect(await dataButton(page, '切片器')).toBeDisabled()
  await expect(await dataButton(page, '时间线')).toBeDisabled()
  await call(page, 'selectRange', 'I2')
  await expect(await dataButton(page, '切片器')).toBeEnabled()
  await expect(await dataButton(page, '时间线')).toBeDisabled()
  await call(page, 'selectChart', 'owned-chart')
  const before = await call(page, 'state')
  await expect(await dataButton(page, '时间线')).toBeEnabled()
  await (await dataButton(page, '时间线')).click()
  const dialog = page.getByRole('dialog', { name: '插入时间线', exact: true })
  await expect(dialog).toBeVisible()
  await expect(dialog.getByRole('combobox', { name: '切片器来源' })).toHaveCount(0)
  await expect(dialog.locator('.ant-select')).toContainText('Date')
  await dialog.getByRole('button', { name: '取消', exact: true }).click()
  assert.equal((await call(page, 'state')).history.undo, before.history.undo)
})

test('pivot source insertion accepts a value source field and commits one history transaction with native XLSX preservation', async ({ page }) => {
  test.setTimeout(180_000)
  await call(page, 'appearance', false, 'grid')
  await call(page, 'selectChart', 'linked-chart')
  const before = await call(page, 'state')
  await (await dataButton(page, '切片器')).click()
  const dialog = page.getByRole('dialog', { name: '插入切片器', exact: true })
  await expect(dialog).toBeVisible()
  await chooseAntSelect(page, dialog.getByRole('combobox', { name: '字段', exact: true }), 'Amount')
  await dialog.getByRole('button', { name: '确定', exact: true }).click()
  await expect(dialog).not.toBeVisible()
  await expect.poll(() => call(page, 'history').then(value => value.undo)).toBe(before.history.undo + 1)
  const after = await call(page, 'state'), added = after.model.slicers.filter(item => !before.model.slicers.some(old => old.id === item.id))
  assert.equal(added.length, 1); assert.equal(added[0].sourceFieldId, '2')
  await expect.poll(async () => (await call(page, 'state')).selection).toEqual([{ kind: 'slicer', id: added[0].id }])
  assert.equal(after.commands.filter(command => command.id === 'sheet.command.insert-slicer').length, 1)
  const native = await page.evaluate(async ({ id, writeContext, parserURL }) => {
    const writer = await import('/wasm-writer/office_writer.js')
    const parser = await import(parserURL)
    await writer.default()
    const model = window.slicerConnectionsFixture.state().model
    let bytes
    try {
      const output = await writer.write_office_utf8('workbook', new TextEncoder().encode(JSON.stringify(model)), writeContext, { format: 'xlsx' })
      try { bytes = output.copy_bytes() } finally { output.free() }
    } catch (reason) {
      throw reason instanceof Error ? reason : new Error(`Native XLSX export failed: ${JSON.stringify(reason)}`)
    }
    const parsed = await parser.parseOfficeFile(new File([bytes], 'slicer-value-source.xlsx')).catch(reason => {
      throw reason instanceof Error ? reason : new Error(`Native XLSX reopen failed: ${JSON.stringify(reason)}`)
    })
    if (parsed.kind !== 'workbook') throw new Error('Expected native XLSX workbook')
    const control = parsed.model.slicers?.find(item => item.id === id || item.sourceFieldId === '2')
    return { sourceFieldId: control?.sourceFieldId, count: parsed.model.slicers?.length }
  }, { id: added[0].id, parserURL, writeContext: wasmTaskFixture('export', 'slicer-value-source-export', before.model.id) })
  assert.equal(native.sourceFieldId, '2'); assert.equal(native.count, after.model.slicers.length)
  await call(page, 'undo'); assert.equal((await call(page, 'state')).model.slicers.length, before.model.slicers.length)
  await call(page, 'redo'); assert.equal((await call(page, 'state')).model.slicers.length, after.model.slicers.length)
  await call(page, 'reopen')
  assert.ok((await call(page, 'state')).model.slicers.some(item => item.id === added[0].id && item.sourceFieldId === '2'))
})

test('sheet tabs clamp arrow navigation, support focused-tab activation and ignore composition keys', async ({ page }) => {
  const footer = page.getByTestId('sheet-footer'), source = footer.getByRole('tab', { name: 'Source', exact: true }),
    other = footer.getByRole('tab', { name: 'Other reports', exact: true })
  const before = await call(page, 'history')
  await other.click(); await other.press('ArrowRight')
  await expect(other).toHaveAttribute('aria-selected', 'true')
  await source.click(); await source.press('ArrowLeft')
  await expect(source).toHaveAttribute('aria-selected', 'true')
  await call(page, 'selectRange', 'A1', 'reports')
  await source.focus(); await source.press('Enter')
  await expect(source).toHaveAttribute('aria-selected', 'true')
  await source.evaluate(element => element.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowRight', bubbles: true, cancelable: true, isComposing: true })))
  await expect(source).toHaveAttribute('aria-selected', 'true')
  assert.equal((await call(page, 'history')).undo, before.undo)
})

test('tab focus precedes activation and a replacement live sheet cancels the original request', async ({ page }) => {
  await call(page, 'selectRange', 'A1', 'reports')
  const footer = page.getByTestId('sheet-footer'), current = footer.getByRole('tab', { name: 'Reports', exact: true }),
    next = footer.getByRole('tab', { name: 'Other reports', exact: true })
  await next.evaluate(element => element.addEventListener('focus', () => {
    window.sheetTabFocusObserved = window.slicerConnectionsFixture.state().model.activeSheetId
    void window.slicerConnectionsFixture.switchSheet('source')
  }, { once: true }))
  await current.focus(); await current.press('ArrowRight')
  await expect(footer.getByRole('tab', { name: 'Source', exact: true })).toHaveAttribute('aria-selected', 'true')
  assert.equal(await page.evaluate(() => window.sheetTabFocusObserved), 'reports')
})

test('timeline insertion can be dragged to the viewport edge without changing the captured source', async ({ page }) => {
  await call(page, 'selectChart', 'owned-chart')
  const before = await call(page, 'state')
  await (await dataButton(page, '时间线')).click()
  const panel = page.getByRole('dialog', { name: '插入时间线', exact: true })
  const title = panel.locator('.slicer-dialog-title'), surface = panel.locator('.ant-modal-container')
  await expect(title).toBeVisible()
  await expect.poll(async () => Math.round((await surface.boundingBox()).width)).toBe(400)
  const bounds = await title.boundingBox()
  await page.mouse.move(bounds.x + 8, bounds.y + 8); await page.mouse.down()
  await page.mouse.move(0, 0, { steps: 8 }); await page.mouse.up()
  await expect.poll(async () => Math.round((await surface.boundingBox()).x)).toBe(0)
  await expect.poll(async () => Math.round((await surface.boundingBox()).y)).toBe(0)
  await expect(panel.locator('.ant-select')).toContainText('Date')
  await panel.getByRole('button', { name: '取消', exact: true }).click()
  assert.equal((await call(page, 'state')).history.undo, before.history.undo)
})

test('explicit linked chart expands mixed controls and keeps the selected timeline after rejection', async ({ page }) => {
  await call(page, 'selectRange', 'A1')
  const before = await call(page, 'state'), target = { kind: 'pivotChart', pivotChartId: 'linked-chart' }
  assert.equal(await call(page, 'openPicker', target, [false, 'throw', true]), true)
  const dialog = page.getByRole('dialog', { name: '插入切片器', exact: true })
  await chooseAntSelect(page, dialog.getByRole('combobox', { name: '字段', exact: true }), 'Date — 时间线')
  const confirm = dialog.getByRole('button', { name: '确定', exact: true })
  for (const message of ['未能插入，请重新确认。', '拒绝此次插入']) {
    await confirm.click()
    await expect(dialog.getByText(message, { exact: true })).toBeVisible()
    await expect(dialog.locator('.ant-select')).toContainText('Date — 时间线')
  }
  await confirm.click()
  await expect(dialog).not.toBeVisible()
  const selection = { name: 'Date', fieldId: '1', control: 'timeline', target: {
    unitId: before.model.id, subUnitId: 'reports', kind: 'pivotTable', pivotTableId: 'primary-report',
  } }
  assert.deepEqual(await call(page, 'confirmations'), [selection, selection, selection])
  const after = await call(page, 'state')
  assert.deepEqual(after.history, before.history)
  assert.deepEqual(after.model.slicers, before.model.slicers)
  await call(page, 'lockPicker', 'sheet.operation.open-timeline')
  assert.equal(await call(page, 'openPicker', target, [true], 'timeline'), false)
  await call(page, 'lockPicker')
  assert.equal(await call(page, 'openPicker', target, [true], 'timeline'), true)
  await page.getByRole('dialog', { name: '插入时间线' }).getByRole('button', { name: '取消', exact: true }).click()
  assert.equal((await call(page, 'confirmations')).length, 3)
})

test('a cross-sheet explicit table insertion targets the source and keeps the original active sheet', async ({ page }) => {
  await call(page, 'switchSheet', 'source')
  const before = await call(page, 'state'), target = { kind: 'table', tableId: 'connection-table' }
  assert.equal(await call(page, 'openPicker', target, null, 'timeline'), false)
  assert.equal(await call(page, 'openPicker', target, null, 'slicer'), true)
  const dialog = page.getByRole('dialog', { name: '插入切片器', exact: true })
  await dialog.getByRole('button', { name: '确定', exact: true }).click()
  await expect(dialog).not.toBeVisible()
  const after = await call(page, 'state')
  const added = after.model.slicers.filter(item => !before.model.slicers.some(old => old.id === item.id))
  assert.equal(added.length, 1)
  assert.equal(added[0].hostSheetId, 'reports')
  assert.equal(added[0].tableId, target.tableId)
  assert.equal(after.model.activeSheetId, 'source')
  assert.equal(after.history.undo, before.history.undo + 1)
})
