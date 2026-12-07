import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { shallowRef } from 'vue'

let server, product, menus, inputLocks
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false, watch: null }, appType: 'custom', logLevel: 'error' })
  product = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
  menus = await server.ssrLoadModule('/packages/office-studio/src/platform/ribbon/workbench-menu-registry.ts')
  inputLocks = await server.ssrLoadModule('/packages/office-studio/src/features/sheet-workbench/sheet-input-command-locks.ts')
})
afterAll(async () => { await server?.close() })
function runtime(t) {
  const model = product.createBlankWorkbook(); model.id = 'menu-workbook'; model.calculationMode = 'manual'
  const studio = new product.OfficeStudio({ workbook: model }), api = product.FOffice.newAPI(studio)
  t.onTestFinished(() => studio.dispose())
  return { studio, api, registry: menus.workbenchMenuRegistryFor(studio) }
}
const baseTabs = () => [{ id: 'home', title: '开始', groups: [{ id: 'font', title: '字体', items: [{ id: 'existing', type: 'button', title: '原按钮', commandId: 'original' }] }] }]

test('child command locks are local while authority locks remain effective after another child closes', t => {
  const { studio } = runtime(t), id = studio.activeWorkbookId
  studio.registerCommand('context-lock', () => true)
  const first = studio.createWorkbenchContext(id), second = studio.createWorkbenchContext(id)
  const local = first.acquireCommandLock(['context-lock'], { id: 'input', message: '输入准备中' })
  assert.throws(() => first.executeCommandSync('context-lock', {}), error => error.code === 'COMMAND_DISABLED')
  assert.equal(second.executeCommandSync('context-lock', {}), true)
  assert.equal(studio.executeCommandSync('context-lock', {}), true)
  const global = studio.acquireCommandLock(['context-lock'], { id: 'plugin', message: '插件加载中' })
  assert.equal(first.getCommandDisabledReasons('context-lock').length, 2)
  first.dispose(); local.dispose()
  assert.throws(() => second.executeCommandSync('context-lock', {}), error => error.code === 'COMMAND_DISABLED')
  assert.equal(studio.getCommandDisabledReasons('context-lock').length, 1)
  global.dispose(); assert.equal(second.executeCommandSync('context-lock', {}), true); second.dispose()
})

test('independent command reasons survive partial release and cannot be enabled by menu configuration', async t => {
  const { studio, api, registry } = runtime(t)
  let calls = 0; studio.registerCommand('original', () => { calls++; return true })
  const unitId = studio.activeWorkbookId
  const first = api.acquireCommandLock(['original'], { id: 'async', message: '正在处理文件' }, { unitId })
  const second = api.acquireCommandLock(['original'], { id: 'plugin', message: '插件正在准备资源' }, { unitId })
  api.updateMenuConfig({ existing: { disabled: false } })
  const item = () => registry.decorateTabs(baseTabs())[0].groups[0].items[0]
  assert.equal(item().disabled, true); assert.equal(item().disabledReasons.length, 2)
  first.dispose(); first.dispose()
  assert.deepEqual(api.getCommandDisabledReasons('original').map(reason => reason.id), ['plugin'])
  await assert.rejects(studio.executeCommand('original'), error => error.code === 'COMMAND_DISABLED')
  assert.throws(() => studio.executeCommandSync('original', {}), error => error.code === 'COMMAND_DISABLED')
  assert.equal(calls, 0); second.dispose()
  assert.equal(item().disabled, false); assert.equal(await studio.executeCommand('original'), true)
  const protectedTab = baseTabs(); protectedTab[0].groups[0].items[0].disabled = true
  protectedTab[0].groups[0].items[0].disabledReason = '受保护区域'
  assert.equal(registry.decorateTabs(protectedTab)[0].groups[0].items[0].disabled, true)
})

test('the dispatch guard rechecks newly acquired locks after BeforeCommand and isolates units', async t => {
  const { studio, api } = runtime(t)
  let called = false; studio.registerCommand('locked-on-observer', () => { called = true; return true })
  const reason = { id: 'input', message: '输入法组合尚未提交' }
  const foreign = api.acquireCommandLock(['locked-on-observer'], reason, { unitId: 'another-unit' })
  assert.equal(studio.executeCommandSync('locked-on-observer', {}), true); called = false
  let lease
  const listener = studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === 'locked-on-observer') lease = api.acquireCommandLock(['locked-on-observer'], reason)
  })
  await assert.rejects(studio.executeCommand('locked-on-observer'), error => error.code === 'COMMAND_DISABLED')
  assert.equal(called, false); listener.dispose(); lease.dispose(); foreign.dispose()
})

test('a Sheets input session preserves each built-in reason and its workbench owner', t => {
  const { studio } = runtime(t), unitId = studio.activeWorkbookId
  const workbench = studio.createWorkbenchContext(unitId), sibling = studio.createWorkbenchContext(unitId)
  const state = shallowRef({ studio: workbench, unitId, input: 'formula', composing: true })
  const locks = inputLocks.bindSheetInputCommandLocks(() => state.value)
  t.onTestFinished(() => { locks.dispose(); sibling.dispose(); workbench.dispose() })
  const reasons = (id, owner = workbench) => owner.getCommandDisabledReasons(id, unitId).map(reason => reason.id)
  const font = 'sheet.command.set-font-family', clear = 'sheet.command.clear-format', insert = 'formula-ui.operation.insert-function'
  assert.deepEqual(reasons(font), ['sheet-formula-edit', 'sheet-input-composition'])
  assert.deepEqual(reasons(clear), ['sheet-cell-edit'])
  assert.deepEqual(reasons(font, sibling), [])
  state.value = { ...state.value, composing: false }
  assert.deepEqual(reasons(font), ['sheet-formula-edit'])
  state.value = { ...state.value, input: 'text' }
  assert.deepEqual(reasons(font), [])
  assert.deepEqual(reasons(insert), ['sheet-text-edit'])
  assert.deepEqual(reasons(clear), ['sheet-cell-edit'])
  locks.dispose()
  assert.deepEqual(reasons(clear), [])
  assert.deepEqual(reasons(insert), [])
})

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

test('component manager restores the previous live owner after override unload', t => {
  const first = runtime(t), second = runtime(t), base = { render: () => null }, override = { render: () => null }
  const manager = first.api.getComponentManager(), owner = manager.register('shared-name', base)
  const replacement = first.api.registerComponent('shared-name', override)
  assert.equal(manager.get('shared-name'), override)
  assert.equal(second.api.getComponentManager().has('shared-name'), false)
  assert.throws(() => manager.register('shared-name', base, { override: false }))
  replacement.dispose(); assert.equal(manager.get('shared-name'), base)
  assert.deepEqual(manager.getNames(), ['shared-name'])
  owner.dispose(); owner.dispose(); assert.equal(manager.has('shared-name'), false)
})

test('font catalog has disposable instance owners, stable fallback and no document history changes', t => {
  const first = runtime(t), second = runtime(t), depth = first.studio.editor.history.units[first.studio.activeWorkbookId].undo.length
  const source = [{ name: 'Project Sans', label: '项目字体' }]
  const a = first.api.addFonts(source), b = first.api.addFonts([{ value: 'Project Sans', label: '替换标签' }, 'Project Serif'])
  source[0].name = 'mutated'
  assert.deepEqual(first.api.getFonts(), [{ value: 'Project Sans', label: '替换标签' }, { value: 'Project Serif' }])
  assert.deepEqual(second.api.getFonts(), [])
  const merged = first.registry.fonts({ override: true, families: [{ value: 'Host Font' }] })
  assert.equal(merged.override, true); assert.equal(merged.families.length, 3)
  merged.families[1].label = 'changed return'
  assert.equal(first.api.getFonts()[0].label, '替换标签')
  b.dispose(); assert.deepEqual(first.api.getFonts(), [{ value: 'Project Sans', label: '项目字体' }])
  a.dispose(); assert.deepEqual(first.api.getFonts(), [])
  assert.equal(first.studio.editor.history.units[first.studio.activeWorkbookId].undo.length, depth)
  assert.throws(() => first.api.addFonts(['ok', { name: '' }]))
  assert.deepEqual(first.api.getFonts(), [])
  first.studio.dispose(); assert.throws(() => first.api.addFonts(['disposed']))
})

test('UI parts and themed overlays follow unit owners and close exactly once on unmount', t => {
  const { api, registry } = runtime(t), closed = [], opened = [], component = { render: () => null }
  const part = api.registerUIPart(product.BuiltInUIPart.CUSTOM_LEFT, component, { id: 'left', unitId: 'menu-workbook', order: 2 })
  assert.equal(registry.ui.parts[0].component, component)
  assert.throws(() => api.registerUIPart('unknown', component))
  const first = registry.ui.bindHost('menu-workbook'), second = registry.ui.bindHost('menu-workbook')
  assert.equal(registry.ui.ownsHost('menu-workbook', first.token), false)
  assert.equal(registry.ui.ownsHost('menu-workbook', second.token), true)
  const overlay = api.openDialog({ id: 'dialog', component, onOpen: () => opened.push('dialog'), onClose: () => closed.push('dialog') })
  registry.ui.opened(registry.ui.overlays[0]); registry.ui.opened(registry.ui.overlays[0])
  assert.deepEqual(opened, ['dialog'])
  first.dispose(); assert.equal(registry.ui.overlays.length, 1)
  second.dispose(); assert.deepEqual(closed, ['dialog']); assert.equal(registry.ui.overlays.length, 0)
  overlay.dispose(); assert.deepEqual(closed, ['dialog'])
  const notice = api.showMessage({ content: 'Saved', duration: 0, onClose: () => closed.push('message') })
  notice.dispose(); notice.dispose(); assert.deepEqual(closed, ['dialog', 'message'])
  part.dispose(); assert.equal(registry.ui.parts.length, 0)
})

test('overlay replacement callbacks cannot reopen entries after the instance is disposed', t => {
  const { api, registry, studio } = runtime(t), component = { render: () => null }
  api.openSidebar({ id: 'same', component, onClose: () => studio.dispose() })
  assert.throws(() => api.openSidebar({ id: 'same', component }), /释放/)
  assert.equal(registry.ui.overlays.length, 0)
})

test('plugin installation rolls back commands, UI and services and supports clean reinstall', async t => {
  const { api, studio, registry } = runtime(t), service = Symbol('data'), released = []
  studio.provideService(service, 'host')
  const plugin = { id: 'example', defaults: { value: 1 }, install(context) {
    assert.equal(context.config.value, 2)
    context.provide(service, 'plugin')
    context.registerCommand('plugin.command.example', () => 'result')
    context.addFonts(['Plugin Font']); context.registerUIPart(product.BuiltInUIPart.CUSTOM_RIGHT, { render: () => null })
    context.own({ dispose: () => released.push('last') })
    throw new Error('install failed')
  } }
  await assert.rejects(api.registerPlugin(plugin, { value: 2 }), /install failed/)
  assert.deepEqual(released, ['last']); assert.equal(studio.getService(service), 'host')
  assert.deepEqual(api.getFonts(), []); assert.equal(registry.ui.parts.length, 0); assert.deepEqual(api.getInstalledPlugins(), [])
  plugin.install = context => { context.provide(service, 'ready'); context.registerCommand('plugin.command.example', () => 'result') }
  const owner = await api.registerPlugin(plugin)
  assert.equal(await studio.executeCommand('plugin.command.example', {}), 'result')
  assert.equal(studio.getService(service), 'ready'); owner.dispose(); assert.equal(studio.getService(service), 'host')
  await api.registerPlugin(plugin); assert.deepEqual(api.getInstalledPlugins(), ['example'])
})

test('plugin dependencies and asynchronous disposal cannot leave late owned resources alive', async t => {
  const { api, studio } = runtime(t), released = []
  const base = await api.registerPlugin({ id: 'base', install() {} })
  const dependent = await api.registerPlugin({ id: 'dependent', dependencies: ['base'], install() {} })
  assert.throws(() => base.dispose(), /依赖/)
  dependent.dispose(); base.dispose(); assert.deepEqual(api.getInstalledPlugins(), [])
  let complete
  const pending = api.registerPlugin({ id: 'late', async install(context) {
    context.own({ dispose: () => released.push('early') })
    await new Promise(resolve => { complete = resolve })
    return { dispose: () => released.push('late') }
  } })
  studio.dispose(); complete()
  await assert.rejects(pending, /释放|取消/)
  assert.deepEqual(released, ['early', 'late'])
})

test('plugin configuration rejects accessors before executing them', async t => {
  const { api } = runtime(t); let reads = 0
  await assert.rejects(api.registerPlugin({ id: 'config', install() {} }, { get value() { reads++; return 1 } }), /访问器/)
  assert.equal(reads, 0)
})

test('plugin cleanup cannot reenter disposal or recreate services after shutdown', async t => {
  const { api, studio } = runtime(t); let releases = 0
  await api.registerPlugin({ id: 'reentrant', install(context) { context.own({ dispose() {
    releases++; studio.dispose()
    assert.throws(() => studio.provideService('late', 1), /释放/)
  } }) } })
  studio.dispose(); assert.equal(releases, 1)
  await assert.rejects(async () => api.registerPlugin({ id: 'late', install() {} }), /释放/)
})

test('throwing lifecycle observers cannot interrupt final owner cleanup', async t => {
  const { api, studio, registry } = runtime(t); let releases = 0, notices = 0
  await api.registerPlugin({ id: 'throw-on-release', install(context) {
    context.own({ dispose() { releases++; throw new Error('cleanup failure') } })
    context.createMenu({ id: 'owned', title: 'Owned', action: () => {} }).appendTo('ribbon.start.format')
  } })
  studio.events.addEvent('LifeCycleChanged', event => { if (event.stage === 'disposed') { notices++; throw new Error('observer failure') } })
  studio.dispose(); studio.dispose()
  assert.equal(releases, 1); assert.equal(notices, 1); assert.equal(studio.isDisposed, true)
  assert.equal(studio.getWorkbookModel('menu-workbook'), undefined)
  assert.equal(registry.decorateTabs(baseTabs())[0].groups[0].items.length, 1)
  assert.ok(studio.getEventListenerErrors().some(entry => entry.error.message === 'observer failure'))
  assert.ok(studio.getEventListenerErrors().some(entry => entry.error.message === 'cleanup failure'))
})

test('plugin configuration rejects sparse and extended arrays and oversized values', async t => {
  const { api } = runtime(t)
  for (const value of [Array(2), Object.assign([1], { extra: true }), 'x'.repeat(1024 * 1024 + 1)]) {
    await assert.rejects(api.registerPlugin({ id: 'invalid-data', install() {} }, { value }), /数组|MiB/)
  }
})

test('reentrant overlay and message replacement leave only the newest owner', t => {
  const { api, registry } = runtime(t), component = { render: () => null }, closed = []
  api.openDialog({ id: 'same', component, onClose: () => api.openDialog({ id: 'same', title: 'newest', component }) })
  api.openDialog({ id: 'same', title: 'middle', component, onClose: () => closed.push('middle') })
  assert.equal(registry.ui.overlays.length, 1); assert.equal(registry.ui.overlays[0].title, 'newest')
  assert.deepEqual(closed, ['middle'])
  api.showMessage({ id: 'same', content: 'first', onClose: () => api.showMessage({ id: 'same', content: 'newest' }) })
  api.showMessage({ id: 'same', content: 'middle' })
  assert.equal(registry.ui.messages.length, 1); assert.equal(registry.ui.messages[0].content, 'newest')
})

test('menu owners restore previous registrations without removing another owner', t => {
  const { api, registry } = runtime(t)
  const original = api.createMenu({ id: 'owned', title: 'Host', action: () => {} })
  original.appendTo('ribbon.start.format')
  const plugin = api.createMenu({ id: 'owned', title: 'Plugin', action: () => {} })
  const mount = plugin.appendTo('ribbon.start.format')
  const title = () => registry.decorateTabs(baseTabs())[0].groups[0].items.find(item => item.id === 'owned')?.title
  assert.equal(title(), 'Plugin'); mount.dispose(); assert.equal(title(), 'Host')
  plugin.dispose(); assert.equal(title(), 'Host')
  original.dispose(); assert.equal(title(), undefined)
  assert.throws(() => original.appendTo('ribbon.start.format'), /释放/)
})

test('failed plugin installation releases menu trees and overlays as well as commands', async t => {
  const { api, registry } = runtime(t); let closed = 0
  await assert.rejects(api.registerPlugin({ id: 'menu-plugin', install(context) {
    const action = context.createMenu({ id: 'action', title: 'Action', action: () => {} })
    context.createSubmenu({ id: 'tree', title: 'Tree' }).addSubmenu(action).appendTo('ribbon.plugin.extra')
    context.openDialog({ component: { render: () => null }, onClose: () => closed++ })
    context.showMessage('Loading')
    throw new Error('setup failed')
  } }), /setup failed/)
  assert.equal(registry.decorateTabs(baseTabs()).some(tab => tab.id === 'plugin'), false)
  assert.equal(registry.ui.overlays.length, 0); assert.equal(registry.ui.messages.length, 0); assert.equal(closed, 1)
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


test('embedded workbenches register local menu dispatch before parent fallback and release only their own menu owners', async t => {
  const { studio, api, registry } = runtime(t)
  let parentCalls = 0, childCalls = 0
  api.createMenu({ id: 'parent-menu', title: 'Parent action', action: () => parentCalls++ }).appendTo('ribbon.start.format')
  const childModel = product.createBlankWorkbook(); childModel.id = 'menu-child'
  studio.createWorkbook(childModel, false)
  const child = studio.createWorkbenchContext(childModel.id)
  t.onTestFinished(() => child.dispose())
  const childApi = product.FOffice.newAPI(child), childRegistry = menus.workbenchMenuRegistryFor(child)
  childApi.createMenu({ id: 'child-menu', title: 'Child action', action: () => childCalls++ }).appendTo('ribbon.start.format')
  const parentItem = registry.decorateTabs(baseTabs())[0].groups[0].items.at(-1)
  const childItem = childRegistry.decorateTabs(baseTabs())[0].groups[0].items.at(-1)
  assert.equal(parentItem.id, 'parent-menu'); assert.equal(childItem.id, 'child-menu')
  assert.equal(await childRegistry.execute(childItem.params), true)
  assert.deepEqual([parentCalls, childCalls], [0, 1])
  child.dispose()
  assert.equal(await registry.execute(parentItem.params), true)
  assert.deepEqual([parentCalls, childCalls], [1, 1])
  const reopened = studio.createWorkbenchContext(childModel.id)
  try { assert.equal(menus.workbenchMenuRegistryFor(reopened).decorateTabs(baseTabs())[0].groups[0].items.length, 1) }
  finally { reopened.dispose() }
})
