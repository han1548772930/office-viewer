import assert from 'node:assert/strict'
import { fileURLToPath } from 'node:url'
import { expect, test } from '@playwright/test'
import { chooseAntSelect } from '../../packages/office-studio/tests/ant-select-browser-helpers.js'

const fixturePath = fileURLToPath(new URL('../../packages/office-studio/tests/fixtures/sheet-sparkline-workbench.html', import.meta.url))
const fixtureURL = `/@fs/${fixturePath.replaceAll('\\', '/')}`
let page
const errors = []
test.use({ viewport: { width: 1440, height: 1100 } })
test.beforeEach(async ({ page: testPage }) => {
  page = testPage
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
const action = (method, ...args) => page.evaluate(({ method, args }) => window.sparklineFixture[method](...args), { method, args })
const state = () => action('state'), form = () => page.getByTestId('sparkline-panel')
const selectLabels = { '迷你图主题': '主题', '迷你图线宽': '折线粗细',
  '迷你图空单元格处理': '显示空单元格为', '迷你图非数字单元格处理': '显示非数字单元格为', '迷你图编辑范围': '编辑范围', '当前迷你图单元格': '当前迷你图', '迷你图数据操作': '数据操作' }
const select = label => form().getByRole('combobox', { name: selectLabels[label] ?? label, exact: true })
const value = (snapshot, address, sheetId = 'data') => {
  const match = /^([A-Z]+)(\d+)$/.exec(address); let column = 0
  for (const character of match[1]) column = column * 26 + character.charCodeAt(0) - 64
  return snapshot.model.sheets.find(sheet => sheet.id === sheetId).cells[`${Number(match[2]) - 1}:${column - 1}`]?.sparkline ?? null
}
async function waitHistory(expected) { await page.waitForFunction(expected => window.sparklineFixture.history().undo === expected, expected) }
async function option(label, text) {
  if (label === '迷你图类型') return form().locator('.sparkline-type').getByText(text, { exact: true }).click()
  if (label === '迷你图下限方式' || label === '迷你图上限方式') {
    const key = label === '迷你图下限方式' ? 'extremumMin' : 'extremumMax'
    return form().locator(`[data-bound="${key}"]`).getByRole('radio', { name: text, exact: true }).check()
  }
  await chooseAntSelect(page, select(label), text)
}
async function number(label, value) { const input = form().getByRole('spinbutton', { name: label, exact: true }); await input.fill(String(value)); await input.press('Tab') }
async function fields(source, target) {
  await form().getByRole('textbox', { name: '迷你图源数据区域', exact: true }).fill(source)
  await form().getByRole('textbox', { name: '迷你图放置区域', exact: true }).fill(target)
}
async function open(ranges = ['G1']) { await action('openPanel', ranges); await expect(form()).toBeVisible() }
async function apply() { await form().getByRole('button', { name: /^应\s*用$/ }).click() }
async function advanced() { await form().getByRole('tab', { name: '高级设置', exact: true }).click() }
const typeNames = { line: '折线', column: '柱状', winloss: '盈亏', pie: '饼图' }

for (const variant of ['classic', 'grid']) for (const type of Object.keys(typeNames)) {
  test(`${variant} Ribbon inserts real ${type} sparklines from multiple source areas and changes actual Canvas pixels`, async () => {
    await action('mount', { withGroups: false, variant }); await action('select', ['I1', 'I3'])
    const before = await state(), pixels = await action('pixels', 'I1')
    await page.getByRole('tab', { name: /^插\s*入$/ }).click()
    await page.getByRole('toolbar', { name: /^插\s*入$/ }).getByRole('button', { name: '迷你图', exact: true }).click()
    await expect(form()).toBeVisible(); await option('迷你图类型', typeNames[type])
    await fields("B1:E1; 'Data, O''Neil'!B2:E2", 'I1; I3')
    await expect(form().getByRole('textbox', { name: '迷你图源数据区域', exact: true })).toHaveClass(/ant-input/)
    assert.deepEqual((await state()).model, before.model)
    await apply(); await waitHistory(before.history.undo + 1); await expect(form()).toHaveCount(0)
    const saved = await state(), first = value(saved, 'I1'), second = value(saved, 'I3')
    assert.equal(first.type, type); assert.equal(second.type, type); assert.equal(first.groupId, second.groupId)
    assert.equal(first.sourceRange, 'B1:E1'); assert.equal(second.sourceRange, "'Data, O''Neil'!B2:E2")
    const commands = saved.commands.filter(command => command.id === 'sheet.command.set-sparklines-async')
    assert.equal(commands.length, 1)
    assert.equal(commands[0].params.request.kind, 'insert')
    await action('waitForPaint', 'I1')
    await expect.poll(async () => (await action('pixels', 'I1')).hash).not.toBe(pixels.hash)
    await action('undo'); assert.deepEqual((await state()).model, before.model)
    await action('redo'); await action('reopen'); assert.deepEqual(value(await state(), 'I3'), second)
  })
}

test('modeless sparkline selection keeps Canvas gestures in the draft until Apply', async () => {
  await action('mount', { withGroups: false, variant: 'classic' }); await action('select', ['I1', 'I3'])
  const before = await state()
  await page.getByRole('tab', { name: /^插\s*入$/ }).click()
  await page.getByRole('toolbar', { name: /^插\s*入$/ }).getByRole('button', { name: '迷你图', exact: true }).click()
  await expect(form()).toBeVisible()
  // Wait for the opening animation before grabbing the title and exposing column I.
  const title = page.locator('.sparkline-title')
  await title.hover({ position: { x: 10, y: 8 } })
  await page.mouse.down()
  await page.mouse.move(page.viewportSize().width - 1, 500, { steps: 8 })
  await page.mouse.up()
  const destination = await action('point', 'I2')
  await expect.poll(async () => (await form().boundingBox())?.x).toBeGreaterThan(destination.x)
  async function pick(from, to, append = false) {
    const a = await action('point', from), b = await action('point', to)
    if (append) await page.keyboard.down('Control')
    try {
      await page.mouse.move(a.x, a.y); await page.mouse.down(); await page.mouse.move(b.x, b.y, { steps: 5 }); await page.mouse.up()
    } finally { if (append) await page.keyboard.up('Control') }
  }
  const source = form().getByRole('textbox', { name: '迷你图源数据区域' }), target = form().getByRole('textbox', { name: '迷你图放置区域' })
  await source.click(); await pick('B2', 'E2'); await pick('B1', 'E1', true)
  await expect(source).toHaveValue('B2:E2; B1:E1')
  await target.click()
  await expect(form().getByRole('button', { name: '框选迷你图放置区域' })).toHaveAttribute('aria-pressed', 'true')
  await pick('I2', 'I2')
  await expect(target).toHaveValue('I2')
  await pick('I3', 'I3', true)
  await expect(target).toHaveValue('I2; I3'); await expect(source).toHaveValue('B2:E2; B1:E1')
  assert.deepEqual((await state()).model, before.model)
  assert.deepEqual((await state()).history, before.history)
  await target.focus(); await target.press('Escape'); await expect(form()).toBeVisible()
  await expect(form().getByRole('button', { name: '框选迷你图放置区域' })).toHaveAttribute('aria-pressed', 'false')
  await apply(); await waitHistory(before.history.undo + 1)
  const saved = await state(); assert.equal(value(saved, 'I2').sourceRange, 'B2:E2'); assert.equal(value(saved, 'I3').sourceRange, 'B1:E1')
  await action('undo'); assert.deepEqual((await state()).model, before.model)
})

test('the UI rectangle placement chooses source rows for a square even with horizontal targets', async () => {
  await action('mount', { withGroups: false }); await open(['I1:J1']); await fields('B1:C2', 'I1:J1')
  await apply(); await waitHistory(1)
  const saved = await state(); assert.equal(value(saved, 'I1').sourceRange, 'B1:C1'); assert.equal(value(saved, 'J1').sourceRange, 'B2:C2')
})

for (const kind of ['cell', 'row', 'column']) test(`the ${kind} Canvas context menu opens real full-group editing and removal entries`, async () => {
  if (kind === 'cell') await action('select', ['G1']); else await action('selectAxis', kind)
  const point = await action('point', 'G1', kind)
  await page.mouse.click(point.x, point.y, { button: 'right' })
  await page.getByRole('menuitem', { name: '迷你图', exact: true }).last().hover()
  await expect(page.getByRole('menuitem', { name: '删除迷你图', exact: true }).last()).toBeVisible()
  await page.getByRole('menuitem', { name: '编辑迷你图', exact: true }).last().click()
  await expect(form()).toBeVisible(); await expect(select('当前迷你图单元格')).toBeVisible()
  assert.equal((await state()).history.undo, 0)
})

for (const kind of ['cell', 'row']) test(`the ${kind} Canvas deletion preserves unselected members of the same sparkline group`, async () => {
  if (kind === 'cell') await action('select', ['G1']); else await action('selectAxis', kind)
  const before = await state(), point = await action('point', 'G1', kind)
  await page.mouse.click(point.x, point.y, { button: 'right' })
  await page.getByRole('menuitem', { name: '迷你图', exact: true }).last().hover()
  await page.getByRole('menuitem', { name: '删除迷你图', exact: true }).last().click()
  await waitHistory(1)
  const saved = await state()
  assert.equal(value(saved, 'G1'), null)
  for (const address of ['G2', 'G4', 'G5']) assert.deepEqual(value(saved, address), value(before, address))
  assert.equal(saved.model.sheets[0].cells['0:1'].value, 2)
  await action('undo'); assert.deepEqual((await state()).model, before.model)
  await action('redo'); await action('reopen')
  assert.equal(value(await state(), 'G1'), null)
  assert.deepEqual(value(await state(), 'G2'), value(before, 'G2'))
})

test('Canvas context group deletion clears all touched members in one undoable command and preserves other groups', async () => {
  const before = await state(), point = await action('point', 'G1')
  await page.mouse.click(point.x, point.y, { button: 'right' })
  await page.getByRole('menuitem', { name: '迷你图', exact: true }).last().hover()
  await page.getByRole('menuitem', { name: '删除整组迷你图', exact: true }).last().click()
  await waitHistory(1)
  const removed = await state()
  for (const address of ['G1', 'G2']) assert.equal(value(removed, address), null)
  for (const address of ['G4', 'G5']) assert.deepEqual(value(removed, address), value(before, address))
  const commands = removed.commands.filter(command => command.id === 'sheet.command.remove-sparkline')
  assert.equal(commands.length, 1)
  assert.equal(commands[0].params.isSingle, false)
  await action('undo'); assert.deepEqual((await state()).model, before.model)
  await action('redo'); await action('reopen')
  for (const address of ['G1', 'G2']) assert.equal(value(await state(), address), null)
})

test('Canvas context can delete a writable item while disabling deletion of its protected group', async () => {
  await action('mount', { protectedMember: true, memberUnreadable: true })
  const before = await state(), point = await action('point', 'G1')
  await page.mouse.click(point.x, point.y, { button: 'right' })
  await page.getByRole('menuitem', { name: '迷你图', exact: true }).last().hover()
  await expect(page.getByRole('menuitem', { name: '删除整组迷你图', exact: true }).last()).toBeDisabled()
  await page.getByRole('menuitem', { name: '删除迷你图', exact: true }).last().click()
  await waitHistory(1)
  const removed = await state()
  assert.equal(value(removed, 'G1'), null)
  assert.deepEqual(value(removed, 'G2'), value(before, 'G2'))
  await action('undo'); assert.deepEqual((await state()).model, before.model)
})

test('basic Ant settings apply presets, six markers, line width and gradient to the entire selected group', async () => {
  await open(['G2']); const before = await state(), south = value(before, 'G4')
  await option('迷你图主题', '清新'); await option('迷你图线宽', '4px')
  await form().getByRole('checkbox', { name: '迷你图渐变', exact: true }).check()
  for (const name of ['高点', '首点', '低点', '尾点', '负点', '标记']) await form().getByRole('checkbox', { name: `迷你图${name}`, exact: true }).check()
  assert.deepEqual((await state()).model, before.model); await apply(); await waitHistory(1)
  const saved = await state()
  for (const address of ['G1', 'G2']) {
    const current = value(saved, address); assert.equal(current.themeType, 'fresh'); assert.equal(current.color, '#2ebb7a')
    assert.equal(current.lineWidth, 4); assert.equal(current.showGradient, true)
    assert.ok(Object.values(current.points).every(point => point.visible && point.color === '#f8be15'))
  }
  assert.deepEqual(value(saved, 'G4'), south)
  assert.ok((await action('scene')).commands.some(command => command.kind === 'polygon' && command.fill.startsWith('rgba(46,187,122,')))
  await action('undo'); assert.deepEqual((await state()).model, before.model)
})

test('advanced Ant controls keep minimum/maximum, blank/text policies, zero axis and hidden cells independent', async () => {
  await open(['G1']); const before = await state(); await advanced()
  await form().getByRole('checkbox', { name: '迷你图显示零轴', exact: true }).check()
  await expect(form().locator('.ant-color-picker-trigger[aria-label="迷你图轴颜色"]')).toBeVisible()
  await form().getByRole('checkbox', { name: '迷你图从右到左', exact: true }).check()
  await option('迷你图下限方式', '取迷你图组中的最小值'); await option('迷你图上限方式', '自定义值'); await number('迷你图自定义上限', 120)
  await form().getByRole('checkbox', { name: '迷你图包含隐藏单元格', exact: true }).check()
  await option('迷你图空单元格处理', '零值'); await option('迷你图非数字单元格处理', '用直线连接数据点')
  await apply(); await waitHistory(1)
  const saved = await state(), current = value(saved, 'G2')
  assert.equal(current.extremumMin.type, 'group'); assert.deepEqual(current.extremumMax, { type: 'custom', value: 120 })
  assert.equal(current.axisOptions.visible, true); assert.equal(current.axisOptions.reverse, true); assert.equal(current.containHiddenCells, true)
  assert.equal(current.emptyCells, 'zero'); assert.equal(current.nonNumericCells, 'connect'); assert.deepEqual(value(saved, 'G4'), value(before, 'G4'))
})

test('custom extrema retain their values while disabled and reject an empty custom number before publication', async () => {
  await open(); await advanced(); await option('迷你图下限方式', '自定义值'); await number('迷你图自定义下限', -12)
  await option('迷你图下限方式', '取每个迷你图的最小值'); await expect(form().getByRole('spinbutton', { name: '迷你图自定义下限', exact: true })).toBeDisabled()
  await option('迷你图下限方式', '自定义值'); await expect(form().getByRole('spinbutton', { name: '迷你图自定义下限', exact: true })).toHaveValue('-12')
  await form().getByRole('spinbutton', { name: '迷你图自定义下限', exact: true }).fill(''); await page.keyboard.press('Tab')
  await expect(form().getByRole('button', { name: /^应\s*用$/ })).toBeDisabled(); assert.equal((await state()).history.undo, 0)
  await number('迷你图自定义下限', -15); await apply(); await waitHistory(1)
  assert.deepEqual(value(await state(), 'G1').extremumMin, { type: 'custom', value: -15 })
})

test('Pie hides irrelevant styling and disables its advanced tab while retaining real deletion controls', async () => {
  await open(); await option('迷你图类型', '饼图')
  await expect(form().getByRole('tab', { name: '高级设置', exact: true })).toHaveAttribute('aria-disabled', 'true')
  await expect(select('迷你图主题')).toHaveCount(0)
  await expect(form().getByRole('checkbox', { name: '迷你图高点', exact: true })).toHaveCount(0)
  await expect(form().getByRole('button', { name: '删除当前迷你图', exact: true })).toBeDisabled()
  await apply(); await waitHistory(1); await open()
  await expect(form().getByRole('button', { name: '删除当前迷你图', exact: true })).toBeEnabled()
})

test('combine/uncombine keep the panel open, affect only selected members and use independent undo entries', async () => {
  await open(['G2', 'G4']); const before = await state(); await advanced()
  await form().getByRole('button', { name: '合并组', exact: true }).click(); await waitHistory(1); await expect(form()).toBeVisible()
  const combined = await state(); assert.equal(value(combined, 'G2').groupId, value(combined, 'G4').groupId)
  assert.deepEqual(value(combined, 'G1'), value(before, 'G1')); assert.deepEqual(value(combined, 'G5'), value(before, 'G5'))
  await form().getByRole('button', { name: '拆分组', exact: true }).click(); await waitHistory(2); await expect(form()).toBeVisible()
  const split = await state(); assert.notEqual(value(split, 'G2').groupId, value(split, 'G4').groupId)
  assert.equal(split.panelEvents.filter(event => event[0] === 'applied').length, 2)
  await action('undo'); assert.equal(value(await state(), 'G2').groupId, value(combined, 'G2').groupId)
  await action('undo'); assert.deepEqual((await state()).model, before.model)
})

for (const [scope, label] of [['item', '删除当前迷你图'], ['group', '删除整组迷你图']]) test(`clear ${scope} commits once, preserves source content and survives undo/save-reopen`, async () => {
  await open(['G1']); const before = await state(); await form().getByRole('button', { name: label, exact: true }).click(); await waitHistory(1)
  const saved = await state(); assert.equal(value(saved, 'G1'), null)
  if (scope === 'item') assert.deepEqual(value(saved, 'G2'), value(before, 'G2')); else assert.equal(value(saved, 'G2'), null)
  assert.equal(saved.model.sheets[0].cells['0:1'].value, 2); await expect(form()).toHaveCount(0)
  await action('undo'); assert.deepEqual((await state()).model, before.model); await action('redo'); await action('reopen')
  assert.equal(value(await state(), 'G1'), null)
})

test('item source relocation and group settings publish together in one native history transaction', async () => {
  await open(['G2']); const before = await state()
  await option('迷你图数据操作', '修改当前迷你图的数据与位置'); await fields("'Data, O''Neil'!B2:E2", 'I3'); await option('迷你图线宽', '3px')
  await apply(); await waitHistory(1)
  const saved = await state(); assert.equal(value(saved, 'G2'), null); assert.equal(value(saved, 'G1').lineWidth, 3)
  assert.equal(value(saved, 'I3').groupId, 'north'); assert.equal(value(saved, 'I3').sourceRange, "'Data, O''Neil'!B2:E2")
  const commands = saved.commands.filter(command => command.id === 'sheet.command.set-sparklines-async'); assert.equal(commands.length, 1)
  assert.equal(commands[0].params.request.kind, 'change-source'); assert.deepEqual(commands[0].params.request.settings, { lineWidth: 3 })
  await action('undo'); assert.deepEqual((await state()).model, before.model); await action('redo'); await action('reopen')
  assert.deepEqual(value(await state(), 'I3'), value(saved, 'I3'))
})

test('group source replacement changes member count while retaining one group ID and clearing old locations', async () => {
  await open(); await option('迷你图数据操作', '修改整组迷你图的数据与位置')
  await fields('B1:E1; B3:E3; B4:E4', 'I1; I3; I5'); await option('迷你图线宽', '4px'); await apply(); await waitHistory(1)
  const saved = await state(); assert.equal(value(saved, 'G1'), null); assert.equal(value(saved, 'G2'), null)
  assert.ok(['I1', 'I3', 'I5'].every(address => value(saved, address).groupId === 'north' && value(saved, address).lineWidth === 4))
  assert.equal(saved.groups.find(group => group.groupId === 'north').members.length, 3)
  await action('reopen'); await open(['I1']); await expect(select('当前迷你图单元格')).toBeVisible()
})

test('conflicting data placement keeps the Ant draft open and cannot partially update settings or history', async () => {
  await open(); const before = await state(); await option('迷你图数据操作', '修改当前迷你图的数据与位置')
  await fields('B1:E1', 'G4'); await option('迷你图线宽', '4px'); await apply()
  await expect(form().getByText('迷你图新放置区域与其他现有迷你图冲突。', { exact: true })).toBeVisible()
  assert.deepEqual((await state()).model, before.model); assert.equal((await state()).history.undo, 0); await expect(form()).toBeVisible()
})

test('a real false result preserves the panel and produces neither applied nor close notifications', async () => {
  await open(); await option('迷你图数据操作', '修改当前迷你图的数据与位置'); const before = await state()
  await form().getByRole('textbox', { name: '迷你图源数据区域', exact: true }).fill(' B1:E1 '); await apply()
  await expect(form().getByRole('status')).toContainText('当前操作没有产生内容变更。')
  const saved = await state(); assert.deepEqual(saved.model, before.model); assert.equal(saved.history.undo, 0)
  assert.equal(saved.panelEvents.filter(event => event[0] === 'applied' || event[0] === 'open' && event[1] === false).length, 0)
  await expect(form()).toBeVisible()
})

for (const kind of ['revision', 'history', 'host']) test(`dirty panel drafts remain visible and block publication after ${kind} changes`, async () => {
  await open(); await option('迷你图数据操作', '修改当前迷你图的数据与位置')
  const input = form().getByRole('textbox', { name: '迷你图源数据区域', exact: true }); await input.fill('B2:E2')
  if (kind === 'revision') await action('editCell', 'B1', 777)
  else if (kind === 'history') await action('clearHistory')
  else await action('switchSheet', 'other')
  const steered = await state(); await expect(input).toHaveValue('B2:E2')
  await expect(form().getByText('内容、用户或历史已更改。当前草稿已保留，请重新读取后再应用。', { exact: true })).toBeVisible()
  await expect(form().getByRole('button', { name: /^应\s*用$/ })).toBeDisabled()
  assert.deepEqual((await state()).model, steered.model)
})

test('explicit reload discards a stale draft and captures the latest real source and history owner', async () => {
  await open(); await option('迷你图数据操作', '修改当前迷你图的数据与位置')
  await form().getByRole('textbox', { name: '迷你图源数据区域', exact: true }).fill('B2:E2'); await action('editCell', 'B1', 888)
  await form().getByRole('button', { name: '重新读取', exact: true }).click()
  await expect(form().getByRole('textbox', { name: '迷你图源数据区域', exact: true })).toHaveValue('B1:E1')
  await fields('B2:E2', 'I1'); await apply(); await waitHistory(2); assert.equal(value(await state(), 'I1').sourceRange, 'B2:E2')
})

for (const kind of ['target', 'studio']) test(`retained Ant input callbacks cannot edit a replacement ${kind} panel`, async () => {
  await action('mount', { withGroups: false }); await open(['I1'])
  const callback = await action('captureCallback', '迷你图源数据区域')
  if (kind === 'studio') await action('switchUser', 'peer')
  await open(['I3']); await action('callback', callback, 'C1:D1')
  await expect(form().getByRole('textbox', { name: '迷你图源数据区域', exact: true })).toHaveValue('B1:E1')
  await apply(); await waitHistory(1); assert.equal(value(await state(), 'I3').sourceRange, 'B1:E1'); assert.equal(value(await state(), 'I1'), null)
})

test('synthetic IME keeps the final Ant text when a source revision makes the active draft stale', async () => {
  await open(); await option('迷你图数据操作', '修改当前迷你图的数据与位置')
  const input = form().getByRole('textbox', { name: '迷你图源数据区域', exact: true })
  await input.evaluate(node => {
    node.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' }))
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(node, 'B2:E2')
    node.dispatchEvent(new InputEvent('input', { bubbles: true, data: 'B2:E2', inputType: 'insertCompositionText', isComposing: true }))
  })
  await expect(form().getByRole('button', { name: /^应\s*用$/ })).toBeDisabled(); await action('editCell', 'B1', 777)
  await input.dispatchEvent('compositionend', { bubbles: true, data: 'B2:E2' })
  await expect(input).toHaveValue('B2:E2'); await expect(form().getByRole('button', { name: /^应\s*用$/ })).toBeDisabled()
  assert.equal((await state()).history.undo, 1)
})

test('an obsolete Modal afterClose callback cannot close a replacement panel or restore the prior input focus', async () => {
  await action('mount', { withGroups: false }); await open(['I1'])
  await form().getByRole('button', { name: /^取\s*消$/ }).click()
  const callback = await action('captureAfterClose'); await open(['I3'])
  const current = form().getByRole('textbox', { name: '迷你图源数据区域', exact: true }); await current.focus()
  const before = await state(); await action('callback', callback)
  await expect(form()).toBeVisible(); await expect(current).toBeFocused()
  assert.deepEqual((await state()).panelEvents, before.panelEvents); assert.equal((await state()).history.undo, 0)
})

test('a protected unselected member disables full-group edits and real management actions', async () => {
  await action('mount', { protectedMember: true }); await open(['G1'])
  await expect(form().getByText('当前用户没有修改目标区域或整组迷你图的权限。', { exact: true })).toBeVisible()
  await expect(form().locator('.sparkline-type input:disabled')).toHaveCount(4)
  await expect(form().getByRole('button', { name: '删除整组迷你图', exact: true })).toBeDisabled(); assert.equal((await state()).history.undo, 0)
})

test('Ant form, popups and Canvas retain editable theme behavior in classic and grid layouts', async () => {
  await open(); const light = await form().evaluate(node => getComputedStyle(node).color)
  assert.ok(await form().locator('.ant-form-item').count()); assert.equal(await form().locator('input:not([class*="ant-"]),textarea:not([class*="ant-"])').count(), 0)
  await action('appearance', true, 'grid'); const dark = await form().evaluate(node => getComputedStyle(node).color); assert.notEqual(dark, light)
  await select('迷你图主题').click()
  const popup = page.locator('.ant-select-dropdown:visible'), background = await popup.evaluate(node => getComputedStyle(node).backgroundColor)
  assert.notEqual(background, 'rgb(255, 255, 255)'); await popup.getByText('柔和', { exact: true }).click()
  await apply(); await waitHistory(1); assert.equal(value(await state(), 'G1').themeType, 'soft')
  await action('zoom', 125); await action('scroll', 30, 10); assert.ok((await action('pixels', 'G1')).bytes > 0)
})

for (const mode of ['cancel', 'apply']) test(`the production panel restores the captured Ant name-box focus after ${mode}`, async () => {
  await action('mount', { withGroups: false }); const name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.focus(); await open(['I1'])
  if (mode === 'cancel') await form().getByRole('button', { name: /^取\s*消$/ }).click()
  else { await fields('B2:E2', 'I1'); await apply(); await waitHistory(1) }
  await expect(form()).toHaveCount(0); await expect(name).toBeFocused()
  assert.ok((await state()).panelEvents.some(event => event[0] === 'closed' && event[1].sheetId === 'data'))
})

test('existing group opens the 330px sidebar and Escape discards the item helper only', async () => {
  await open(); const drawer = page.locator('.ant-drawer-content-wrapper:visible').filter({ has: form() })
  await expect(drawer).toHaveCSS('width', '330px')
  await option('迷你图数据操作', '修改当前迷你图的数据与位置')
  const source = form().getByRole('textbox', { name: '迷你图源数据区域', exact: true })
  const old = await source.inputValue(), before = await state()
  await form().getByRole('button', { name: '框选迷你图源数据区域' }).click()
  const helper = page.getByTestId('sparkline-range-dialog'), input = helper.getByRole('textbox')
  await expect(input).toBeFocused(); await expect(helper.getByText('添加区域')).toHaveCount(0)
  await input.fill('A1:C2'); await expect(helper.getByRole('button', { name: /^确\s*定$/ })).toBeDisabled()
  await input.dispatchEvent('compositionstart', { bubbles: true }); await input.press('Escape'); await expect(helper).toBeVisible()
  await input.dispatchEvent('compositionend', { bubbles: true }); await input.press('Escape')
  await expect(drawer).toBeVisible(); await expect(source).toHaveValue(old)
  assert.deepEqual((await state()).history, before.history)
})

test('multi-area helper edits a local list, applies once and restores both target cells on undo', async () => {
  await action('mount', { withGroups: false }); await open(['I1', 'I3']); const before = await state()
  await fields('B1:E1', 'I1; I3')
  await form().getByRole('button', { name: '框选迷你图源数据区域' }).click()
  const helper = page.getByTestId('sparkline-range-dialog')
  await helper.getByText('添加区域').click(); await expect(helper.getByRole('textbox').nth(1)).toBeFocused()
  await helper.getByRole('textbox').nth(1).fill('B2:E2'); await helper.getByText('添加区域').click()
  await helper.getByRole('button', { name: '删除区域 3' }).click()
  await helper.getByRole('button', { name: /^确\s*定$/ }).click()
  await expect(form().getByRole('textbox', { name: '迷你图源数据区域', exact: true })).toHaveValue('B1:E1; B2:E2')
  assert.deepEqual((await state()).model, before.model)
  await apply(); await waitHistory(before.history.undo + 1)
  assert.equal(value(await state(), 'I3').sourceRange, 'B2:E2')
  await action('undo'); assert.deepEqual((await state()).model, before.model)
})


test('explicit sparkline group and primary only update the requested group in a mixed range', async () => {
  await action('mount', { withGroups: true })
  await action('select', ['G1:G5'])
  const before = await state()
  const target = { subUnitId: 'data', range: { startRow: 0, startColumn: 6, endRow: 4, endColumn: 6 },
    primary: { actualRow: 4, actualColumn: 6 }, groupId: 'south' }
  expect(await action('openGroupSettings', { ...target, groupId: 'north' })).toBe(false)
  await expect(form()).toHaveCount(0)
  expect(await action('openGroupSettings', target)).toBe(true)
  await expect(form()).toBeVisible()
  await expect(form().getByText('G5', { exact: true })).toBeVisible()
  await option('迷你图类型', typeNames.winloss)
  await apply(); await waitHistory(before.history.undo + 1)
  const after = await state()
  expect(value(after, 'G1')).toEqual(value(before, 'G1'))
  expect(value(after, 'G2')).toEqual(value(before, 'G2'))
  expect(value(after, 'G4').type).toBe('winloss')
  expect(value(after, 'G5').type).toBe('winloss')
  await action('undo'); expect((await state()).model).toEqual(before.model)
})


test('type strip preserves point drafts and the two axis groups never manufacture limits', async () => {
  // Existing groups deliberately retain their own numeric limits, even when disabled.
  await action('mount', { withGroups: false })
  await open()
  const before = await state()
  await expect(form().locator('.sparkline-type .ant-segmented-item')).toHaveText(Object.values(typeNames))
  const marker = form().getByRole('checkbox', { name: '迷你图标记', exact: true })
  await marker.check()
  await option('迷你图类型', typeNames.column)
  await expect(marker).toBeDisabled()
  await option('迷你图类型', typeNames.line)
  await expect(marker).toBeChecked()
  const boxes = await form().locator('.sparkline-point-field').evaluateAll(items => items.map(item => item.getBoundingClientRect().top))
  expect(boxes).toHaveLength(6)
  expect(boxes[0]).toBe(boxes[1]); expect(boxes[2]).toBeGreaterThan(boxes[0])
  await advanced()
  const upper = form().getByRole('spinbutton', { name: '迷你图自定义上限' })
  await expect(upper).toBeDisabled()
  await option('迷你图上限方式', '自定义值')
  await expect(upper).toHaveValue('')
  await expect(form().getByRole('button', { name: /^应\s*用$/ })).toBeDisabled()
  await number('迷你图自定义上限', 2.5)
  await option('迷你图下限方式', '自定义值')
  await expect(form().getByRole('spinbutton', { name: '迷你图自定义下限' })).toHaveValue('')
  await number('迷你图自定义下限', 3)
  await expect(form().getByRole('button', { name: /^应\s*用$/ })).toBeDisabled()
  await option('迷你图下限方式', '取迷你图组中的最小值')
  await expect(upper).toHaveValue('2.5')
  assert.deepEqual((await state()).model, before.model)
})
