import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createSheetTabMenu, SHEET_TAB_MENU_IDS } from '../src/components/spreadsheet/sheet-tab-menu.ts'
import { SHEET_TAB_UI_COMMANDS as UI } from '../src/api/sheet-tab-ui-commands.ts'

test('sheet-tab menu maps worksheet protection and existing tab commands to their target sheet', () => {
  const calls = []
  const menu = createSheetTabMenu('sheet-b', 2, false, (_key, fallback) => fallback, {
    rename: id => calls.push(['rename', id]),
    copy: id => calls.push(['copy', id]),
    protect: id => calls.push(['protect', id]),
    unprotect: id => calls.push(['unprotect', id]),
    setColor: (id, color) => calls.push(['color', id, color]),
    customColor: id => calls.push(['custom-color', id]),
    hide: id => calls.push(['hide', id]),
    delete: id => calls.push(['delete', id]),
  })
  assert.ok(menu.items.some(item => item.key === 'protect-sheet'))
  menu.onClick({ key: 'protect-sheet' })
  menu.onClick({ key: 'color:#4472c4' })
  menu.onClick({ key: 'delete' })
  menu.onClick({ key: 'color-custom' })
  assert.deepEqual(calls, [
    ['protect', 'sheet-b'],
    ['color', 'sheet-b', '#4472c4'],
    ['delete', 'sheet-b'],
    ['custom-color', 'sheet-b'],
  ])

  const protectedMenu = createSheetTabMenu('sheet-c', 2, true, (_key, fallback) => fallback, {
    rename() {}, copy() {}, protect() {}, unprotect: id => calls.push(['unprotect', id]), setColor() {}, hide() {}, delete() {},
  })
  assert.ok(protectedMenu.items.some(item => item.key === 'unprotect-sheet'))
  protectedMenu.onClick({ key: 'unprotect-sheet' })
  assert.deepEqual(calls.at(-1), ['unprotect', 'sheet-c'])

  const onlySheet = createSheetTabMenu('sheet-a', 1, false, (_key, fallback) => fallback, {
    rename() {}, copy() {}, protect() {}, unprotect() {}, setColor() {}, hide() { throw new Error('must be disabled') }, delete() { throw new Error('must be disabled') },
  })
  assert.equal(onlySheet.items.find(item => item.key === 'hide').disabled, true)
  assert.equal(onlySheet.items.find(item => item.key === 'delete').disabled, true)
  onlySheet.onClick({ key: 'hide' })
  onlySheet.onClick({ key: 'delete' })
})

// Execution is deferred to the final unified validation phase.
function menuFixture(options = {}, protectedSheet = false, editable = true) {
  const calls = [], action = name => (...args) => calls.push([name, ...args])
  const actions = { rename: action('rename'), copy: action('copy'), protect: action('protect'), unprotect: action('unprotect'),
    setColor: action('color'), customColor: action('custom-color'), hide: action('hide'), delete: action('delete'),
    show: action('show'), showMenu: action('show-menu'), viewProtection: action('view-protection') }
  const menu = createSheetTabMenu('sheet-b', 2, protectedSheet, (_key, fallback) => fallback, actions, editable,
    { sheetCount: 3, hiddenSheets: [{ id: 'hidden', name: 'Hidden' }], ...options })
  return { ...menu, calls }
}

test('footer roots keep the fixed 1.6.3 order and distinguish UI requests from content commands', () => {
  const menu = menuFixture()
  assert.deepEqual(menu.items.map(item => item.key), ['delete', 'copy', 'rename', 'tab-color', 'hide', 'show', 'protect-sheet', 'view-protection'])
  assert.deepEqual(menu.items.map(item => item.order), [0, 1, 2, 3, 4, 6, 7, 10])
  assert.equal(menu.items.find(item => item.key === 'rename').commandId, 'sheet.operation.rename-sheet')
  assert.equal(menu.items.find(item => item.key === 'delete').commandId, 'sheet.command.remove-sheet-confirm')
  assert.equal(menu.items.find(item => item.key === 'show').commandId, 'ui-sheet.command.show-menu-list')
  assert.equal(menu.items.find(item => item.key === 'hide').id, 'sheet.command.set-worksheet-hide')
  assert.equal(menu.items.find(item => item.key === 'hide').commandId, 'sheet.command.set-worksheet-hidden')
  assert.equal(menu.items.find(item => item.key === 'tab-color').commandId, 'sheet.command.set-tab-color')
  menu.onClick({ key: 'show' }); menu.onClick({ key: 'view-protection' })
  assert.deepEqual(menu.calls, [['show-menu', 'sheet-b'], ['view-protection', 'sheet-b']])
})

test('protected footer roots expose unprotect before settings and dispatch the current target', () => {
  const menu = menuFixture({}, true)
  assert.deepEqual(menu.items.slice(-3).map(item => [item.key, item.commandId, item.order]), [
    ['unprotect-sheet', UI.unprotect, 8], ['protect-sheet', UI.changeProtection, 9], ['view-protection', UI.viewProtection, 10],
  ])
  menu.onClick({ key: 'unprotect-sheet' }); menu.onClick({ key: 'protect-sheet' })
  assert.deepEqual(menu.calls, [['unprotect', 'sheet-b'], ['protect', 'sheet-b']])
})

test('public menu configuration can hide, label and reorder roots while keeping stable source IDs', () => {
  const overrides = {
    [SHEET_TAB_MENU_IDS.copy]: { hidden: true },
    [UI.rename]: { title: 'Custom rename', tooltip: 'Rename this sheet', icon: 'CustomIcon', activated: true, order: -1 },
  }
  const menu = menuFixture({ getMenuConfig: id => overrides[id] })
  assert.equal(menu.items[0].key, 'rename'); assert.equal(menu.items[0].id, UI.rename)
  assert.equal(menu.items[0].label, 'Custom rename'); assert.equal(menu.items[0].tooltip, 'Rename this sheet')
  assert.equal(menu.items[0].icon, 'CustomIcon'); assert.equal(menu.items[0].activated, true)
  assert.ok(!menu.items.some(item => item.key === 'copy'))
  menu.onClick({ key: 'copy' }); menu.onClick({ key: 'rename' })
  assert.deepEqual(menu.calls, [['rename', 'sheet-b']])
})

test('a false configured disabled flag cannot grant structure editing or bypass a parent color lock', () => {
  const structure = menuFixture({ getMenuConfig: () => ({ disabled: false }) }, false, false)
  for (const key of ['delete', 'copy', 'rename', 'hide', 'show']) {
    assert.equal(structure.items.find(item => item.key === key).disabled, true); structure.onClick({ key })
  }
  assert.deepEqual(structure.calls, [])
  const color = menuFixture({ contentEditable: false, getMenuConfig: () => ({ disabled: false }) })
  const root = color.items.find(item => item.key === 'tab-color')
  assert.equal(root.disabled, true); assert.ok(root.children.every(item => item.disabled))
  color.onClick({ key: 'color:#4472c4' }); color.onClick({ key: 'color-custom' })
  assert.deepEqual(color.calls, [])
})

test('redirecting a root keeps its original capability lock and never invokes the disabled replacement', () => {
  const dispatched = [], menu = menuFixture({
    getMenuConfig: id => id === UI.rename ? { commandId: 'plugin.rename', disabled: false } : undefined,
    commandDisabled: id => id === UI.rename, dispatch: (...args) => dispatched.push(args),
  })
  assert.equal(menu.items.find(item => item.key === 'rename').disabled, true)
  menu.onClick({ key: 'rename' }); assert.deepEqual(dispatched, []); assert.deepEqual(menu.calls, [])
})

test('configured command parameters are evaluated at invocation and keep explicit target data', () => {
  const dispatched = []; let value = 'initial'
  const menu = menuFixture({ getMenuConfig: id => id === UI.rename ? { commandId: 'plugin.rename', params: () => ({ value }) } : undefined,
    dispatch: (...args) => dispatched.push(args) })
  value = 'current'; menu.onClick({ key: 'rename' })
  assert.deepEqual(dispatched, [['plugin.rename', { subUnitId: 'sheet-b', value: 'current' }]])
  assert.deepEqual(menu.calls, [])
})

test('a parameter callback that invalidates the old host prevents configuration dispatch', () => {
  const dispatched = []; let current = true
  const menu = menuFixture({ canExecute: () => current,
    getMenuConfig: id => id === UI.rename ? { params: () => { current = false; return { name: 'Obsolete' } } } : undefined,
    dispatch: (...args) => dispatched.push(args) })
  menu.onClick({ key: 'rename' }); assert.deepEqual(dispatched, []); assert.deepEqual(menu.calls, [])
})

test('color state and hidden-sheet fallback use actual values and do not dispatch a submenu root', () => {
  const menu = menuFixture({ tabColor: '#4472c4' })
  const colors = menu.items.find(item => item.key === 'tab-color').children
  assert.equal(colors.find(item => item.key === 'color-reset').activated, false)
  assert.equal(colors.find(item => item.key === 'color-picker').palette, true)
  assert.equal(colors.find(item => item.key === 'color-picker').id, 'docs.editor-color-picker')
  assert.ok(!colors.some(item => item.key.startsWith('color:#')))
  menu.onClick({ key: 'tab-color' }); assert.deepEqual(menu.calls, [])
  const calls = [], fallback = createSheetTabMenu('sheet-b', 2, false, (_key, label) => label, {
    rename() {}, copy() {}, protect() {}, unprotect() {}, setColor() {}, hide() {}, delete() {}, show: id => calls.push(id),
  }, true, { hiddenSheets: [{ id: 'hidden', name: 'Hidden' }] })
  assert.equal(fallback.items.find(item => item.key === 'show').children[0].key, 'show:hidden')
  fallback.onClick({ key: 'show' }); fallback.onClick({ key: 'show:missing' }); assert.deepEqual(calls, [])
  fallback.onClick({ key: 'show:hidden' }); assert.deepEqual(calls, ['hidden'])
})

test('the picker publishes an arbitrary opaque color to the captured sheet and validates invalid drafts', () => {
  const menu = menuFixture()
  menu.onColorSelect('#0DA471'); menu.onColorSelect('#abc')
  for (const invalid of [null, undefined, '', '#abcd', '#11223344', '#bad-value', 'rgba(1, 2, 3, 0.5)']) {
    assert.equal(menu.onColorSelect(invalid), false)
  }
  assert.deepEqual(menu.calls, [['color', 'sheet-b', '#0da471'], ['color', 'sheet-b', '#aabbcc']])
  menu.onClick({ key: 'color-picker' }); assert.equal(menu.calls.length, 2)
})

test('picker dispatch preserves root redirection and evaluates configured params at invocation', () => {
  const dispatched = []; let tag = 'old'
  const menu = menuFixture({ getMenuConfig: id => id === SHEET_TAB_MENU_IDS.tabColor
    ? { commandId: 'plugin.tab-color', params: () => ({ tag }) } : undefined,
  dispatch: (...args) => dispatched.push(args) })
  tag = 'current'; menu.onColorSelect('#3f83f8')
  assert.deepEqual(dispatched, [['plugin.tab-color', { subUnitId: 'sheet-b', color: '#3f83f8', tag: 'current' }]])
  assert.deepEqual(menu.calls, [])
})

test('hidden picker entries and fresh locks cannot be bypassed by an old palette callback', () => {
  const hidden = menuFixture({ getMenuConfig: id => id === 'docs.editor-color-picker' ? { hidden: true } : undefined })
  assert.equal(hidden.onColorSelect('#3f83f8'), false); assert.deepEqual(hidden.calls, [])
  let locked = false
  const menu = menuFixture({ commandDisabled: id => locked && id === SHEET_TAB_MENU_IDS.tabColor })
  locked = true
  assert.equal(menu.onColorSelect('#3f83f8'), false); assert.deepEqual(menu.calls, [])
})

test('a palette config callback that changes the old host or content lock refuses the replacement command', () => {
  const dispatched = []; let current = true, locked = false
  const menu = menuFixture({ canExecute: () => current, commandDisabled: id => locked && id === SHEET_TAB_MENU_IDS.tabColor,
    getMenuConfig: id => id === SHEET_TAB_MENU_IDS.tabColor
      ? { commandId: 'plugin.tab-color', params: () => { current = false; locked = true; return {} } } : undefined,
    dispatch: (...args) => dispatched.push(args) })
  assert.equal(menu.onColorSelect('#3f83f8'), false)
  assert.deepEqual(dispatched, []); assert.deepEqual(menu.calls, [])
})

test('a rejected native color command reports false so the inline custom draft can remain open', () => {
  const menu = createSheetTabMenu('sheet-b', 2, false, (_key, label) => label,
    { rename() {}, copy() {}, protect() {}, unprotect() {}, setColor: () => false, hide() {}, delete() {} })
  assert.equal(menu.onColorSelect('#112233'), false)
})
