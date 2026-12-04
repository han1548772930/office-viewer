import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'

let server, product, menus
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false, watch: null }, appType: 'custom', logLevel: 'error' })
  product = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
  menus = await server.ssrLoadModule('/packages/office-studio/src/platform/ribbon/workbench-menu-registry.ts')
})
afterAll(async () => { await server?.close() })
function runtime(t) {
  const model = product.createBlankWorkbook(); model.id = 'menu-workbook'; model.calculationMode = 'manual'
  const studio = new product.OfficeStudio({ workbook: model }), api = product.FOffice.newAPI(studio)
  t.onTestFinished(() => studio.dispose())
  return { studio, api, registry: menus.workbenchMenuRegistryFor(studio) }
}
const baseTabs = () => [{ id: 'home', title: '开始', groups: [{ id: 'font', title: '字体', items: [{ id: 'existing', type: 'button', title: '原按钮', commandId: 'original' }] }] }]

test('menu builders mount complete nested submenus into the real Ribbon model without editing document history', t => {
  const { api, studio, registry } = runtime(t)
  const leaf = api.createMenu({ id: 'custom-leaf', title: '自定义按钮', action: () => {} })
  assert.equal(registry.decorateTabs(baseTabs())[0].groups[0].items.length, 1)
  api.createSubmenu({ id: 'custom-parent', title: '扩展' }).addSubmenu(leaf).addSeparator()
    .addSubmenu(api.createMenu({ id: 'second', title: '第二项', action: 'core.command.undo' })).appendTo('ribbon.start.format')
  const added = registry.decorateTabs(baseTabs())[0].groups[0].items[1]
  assert.equal(added.children[0].id, 'custom-leaf'); assert.equal(added.children[1].separator, true)
  assert.equal(added.children[2].id, 'second')
  assert.equal(studio.editor.history.units[studio.activeWorkbookId].undo.length, 0)
})

test('context menu paths distinguish row headers and paragraphs while a general group mounts at each position', t => {
  const { api, registry } = runtime(t)
  api.createMenu({ id: 'row-only', title: '行操作', action: () => {} }).appendTo(['contextMenu.rowHeader', 'contextMenu.others'])
  api.createMenu({ id: 'everywhere', title: '通用操作', action: () => {} }).appendTo('contextMenu.others')
  const ids = position => registry.contextGroups(position).flatMap(group => group.items.map(item => item.id))
  assert.deepEqual(ids('contextMenu.rowHeader'), ['row-only', 'everywhere'])
  assert.deepEqual(ids('contextMenu.paragraph'), ['everywhere'])
})

test('callbacks and command actions pass through the same cancellable command bus', async t => {
  const { api, studio, registry } = runtime(t)
  let calls = 0
  api.createMenu({ id: 'callback', title: '运行', action: () => calls++ }).appendTo('ribbon.start.format')
  const item = registry.decorateTabs(baseTabs())[0].groups[0].items[1]
  const cancel = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === menus.INVOKE_WORKBENCH_MENU) event.cancel = true })
  assert.equal(await registry.execute(item.params), false); assert.equal(calls, 0)
  cancel.dispose(); assert.equal(await registry.execute(item.params), true); assert.equal(calls, 1)
})

test('menu invocation rechecks ancestor disabled state and rejects a command observer that changes the active unit', async t => {
  const { api, studio, registry } = runtime(t)
  let calls = 0
  api.createSubmenu({ id: 'parent', title: '扩展' }).addSubmenu(api.createMenu({ id: 'leaf', title: '运行', action: () => calls++ })).appendTo('ribbon.start.format')
  const target = registry.decorateTabs(baseTabs())[0].groups[0].items[1].children[0]
  api.updateMenuConfig({ parent: { disabled: true } })
  assert.equal(await registry.execute(target.params), false); assert.equal(calls, 0)
  api.updateMenuConfig({ parent: { disabled: false } })
  const other = api.createWorkbook({ id: 'other-menu-workbook' }, { makeCurrent: false })
  studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === menus.INVOKE_WORKBENCH_MENU) studio.activateWorkbook(other.id) })
  await assert.rejects(registry.execute(target.params), /工作台/); assert.equal(calls, 0)
})

test('configuration changes existing groups and adds a new plugin tab without duplicating a registered group', t => {
  const { api, registry } = runtime(t)
  api.createMenu({ id: 'new-group', title: '新组', action: () => {} }).appendTo('ribbon.start.extra')
  api.createMenu({ id: 'second-group-item', title: '第二项', action: () => {} }).appendTo('ribbon.start.extra')
  api.createMenu({ id: 'new-tab-item', title: '扩展页', action: () => {} }).appendTo('ribbon.others.others')
  api.updateMenuConfig({ existing: { title: '新名称', disabled: true }, 'ribbon.start.extra': { order: 20 }, 'ribbon.others': { title: '插件' } })
  const tabs = registry.decorateTabs(baseTabs())
  assert.equal(tabs[0].groups.filter(group => group.id === 'ribbon.start.extra').length, 1)
  assert.equal(tabs[0].groups[0].items[0].title, '新名称'); assert.equal(tabs[0].groups[0].items[0].disabled, true)
  assert.equal(tabs[1].title, '插件'); assert.equal(tabs[1].groups[0].items[0].id, 'new-tab-item')
})

test('component and UI settings remain scoped to the studio and disposal cannot remove another registration', t => {
  const { api, registry } = runtime(t), icon = { render: () => null }, replacement = { render: () => null }
  const first = api.registerComponent('custom-icon', icon), next = api.registerComponent('custom-icon', replacement)
  first.dispose(); assert.equal(registry.getComponent('custom-icon'), replacement)
  next.dispose(); api.setUIVisible(product.BuiltInUIPart.TOOLBAR, false).setRibbonType('grid')
  assert.equal(api.isUIVisible(product.BuiltInUIPart.TOOLBAR), false); assert.equal(registry.ribbonType.value, 'grid')
  assert.throws(() => api.createSubmenu({ id: 'cycle', title: '循环' }).addSubmenu(null))
})

test('a nested menu mount follows the complete parent path and shares its current disabled guard', async t => {
  const { api, registry } = runtime(t)
  let calls = 0
  api.createMenu({ id: 'nested', title: '嵌套菜单', action: () => calls++ })
    .appendTo(['ribbon.start', 'ribbon.start.format', 'existing'])
  const parent = registry.decorateTabs(baseTabs())[0].groups[0].items[0]
  assert.equal(parent.type, 'menu'); assert.equal(parent.children[0].id, 'nested')
  assert.equal(await registry.execute(parent.children[0].params), true); assert.equal(calls, 1)
  api.updateMenuConfig({ existing: { disabled: true } })
  assert.equal(await registry.execute(parent.children[0].params), false); assert.equal(calls, 1)
})

test('menu preflight rejects accessor targets before invoking getters or command observers', async t => {
  const { studio, registry } = runtime(t)
  let getters = 0, observers = 0
  studio.events.addEvent('BeforeCommandExecute', () => observers++)
  const request = { itemIds: ['example'] }
  Object.defineProperty(request, 'path', { enumerable: true, get() { getters++; return ['ribbon.start.format'] } })
  await assert.rejects(registry.execute(request), /菜单/)
  assert.equal(getters, 0); assert.equal(observers, 0)
})
