// Deferred drafts: no execution before the final unified validation stage.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { createBlankWorkbook, createBlankSheet, createCell } from '../src/domain/model.ts'
import { createWorksheetProtectionRule, createSheetRangeProtectionRule } from '../src/features/sheet-protection/range-protection.ts'
import { bindWorkbookCommandGuard } from '../src/api/workbook-command-guards.ts'
import { SHEET_TAB_UI_COMMANDS as UI, bindSheetTabUiHost, clearSheetTabUiHosts, isSheetTabUiCommand,
  sheetTabUiInput, sheetTabUiContentCommand } from '../src/api/sheet-tab-ui-commands.ts'

const copy = value => JSON.parse(JSON.stringify(value))
function model(id = 'sheet-tab-ui-book', options = {}) {
  const source = createBlankWorkbook(); source.id = id; source.calculationMode = 'manual'
  source.sheets = ['one', 'two', 'hidden'].map(id => ({ ...createBlankSheet(id), id,
    rowCount: 20, columnCount: 10, visible: id !== 'hidden' }))
  source.activeSheetId = 'one'; source.sheets[0].cells['0:0'] = createCell(0, 0, 'Preserved')
  if (options.protected) source.sheets[0].worksheetProtection = createWorksheetProtectionRule({ editState: 'onlyMe',
    viewState: options.viewState ?? 'othersCanView', allowedUserIds: [] }, options.owner ?? 'owner')
  if (options.structure) source.nativeProtection = { version: 1, flags: { structure: true } }
  return source
}
function fixture(t, options = {}) {
  const root = new OfficeStudio({ workbook: model('sheet-tab-ui-book', options), currentUserId: 'owner' })
  const studio = options.readOnly ? root.createWorkbenchContext(root.activeWorkbookId, { readOnly: true }) : root
  t.onTestFinished(() => { if (studio !== root) studio.dispose(); root.dispose() })
  const office = FOffice.newAPI(studio), book = office.getActiveWorkbook(), unitId = book.id
  return { studio, root, office, book, unitId }
}
function state(studio, unitId) {
  const history = studio.editor.history.units[unitId]
  return { model: copy(studio.getWorkbookModel(unitId)), revision: studio.getWorkbookRevision(unitId),
    generation: studio.editor.history.captureSavepoint(unitId).generation, undo: history?.undo.length ?? 0, redo: history?.redo.length ?? 0,
    dirty: studio.editor.history.isDirty(unitId) }
}
function bind(t, runtime, options = {}) {
  const requests = [], binding = bindSheetTabUiHost(runtime.studio, runtime.unitId, {
    id: options.id ?? 'host-one', active: options.active ?? (() => true), focused: options.focused ?? (() => true),
    run: request => { request.assertCurrent(); requests.push(request); return options.accepted ?? true },
  })
  t.onTestFinished(() => binding.dispose())
  return { binding, requests }
}
function before(t, studio, callback) {
  const registration = studio.events.addEvent('BeforeCommandExecute', callback)
  t.onTestFinished(() => registration.dispose())
  return registration
}

test('the seven public tab UI IDs are the fixed source IDs and keep the ui-sheet show-menu prefix', () => {
  assert.deepEqual(Object.values(UI), ['sheet.operation.rename-sheet', 'sheet.command.remove-sheet-confirm', 'ui-sheet.command.show-menu-list',
    'sheet.command.add-range-protection-from-sheet-bar', 'sheet.command.delete-worksheet-protection-from-sheet-bar',
    'sheet.command.change-sheet-protection-from-sheet-bar', 'sheet.command.view-sheet-permission-from-sheet-bar'])
  assert.ok(Object.values(UI).every(isSheetTabUiCommand)); assert.equal(isSheetTabUiCommand('sheet.command.show-menu-list'), false)
})

for (const commandId of Object.values(UI)) test(`${commandId} reaches the bound workbook host and publishes a workbook event without content history`, t => {
  const runtime = fixture(t, { protected: commandId === UI.unprotect || commandId === UI.changeProtection }), host = bind(t, runtime), events = []
  const initial = state(runtime.studio, runtime.unitId)
  before(t, runtime.studio, event => { if (event.id === commandId) events.push({ id: event.id, unitId: event.unitId, kind: event.kind }) })
  assert.equal(runtime.studio.executeCommandSync(commandId), true)
  assert.deepEqual(events, [{ id: commandId, unitId: runtime.unitId, kind: 'workbook' }])
  assert.equal(host.requests.length, 1); assert.equal(host.requests[0].commandId, commandId)
  assert.equal(host.requests[0].unitId, runtime.unitId); assert.equal(host.requests[0].sheetId, 'one')
  assert.equal(host.requests[0].source, runtime.studio.getWorkbookModel(runtime.unitId)); assert.equal(host.requests[0].userId, 'owner')
  assert.deepEqual(state(runtime.studio, runtime.unitId), initial)
})

test('UI host rejection, no host and an inactive workbook are no-ops', t => {
  const runtime = fixture(t), initial = state(runtime.studio, runtime.unitId)
  assert.equal(runtime.book.executeTabUiCommand(UI.rename), false)
  const host = bind(t, runtime, { accepted: false })
  assert.equal(runtime.book.executeTabUiCommand(UI.rename), false); assert.equal(host.requests.length, 1)
  runtime.studio.activateDocument(runtime.studio.activeDocumentId)
  assert.equal(runtime.book.executeTabUiCommand(UI.rename), false); assert.equal(host.requests.length, 1)
  assert.deepEqual(state(runtime.studio, runtime.unitId), initial)
})

test('implicit dispatch selects the only active host or the unique focused host', t => {
  const runtime = fixture(t), first = bind(t, runtime, { id: 'first', focused: () => false }), second = bind(t, runtime, { id: 'second' })
  assert.equal(runtime.book.executeTabUiCommand(UI.rename), true); assert.equal(first.requests.length, 0); assert.equal(second.requests.length, 1)
  second.binding.dispose()
  assert.equal(runtime.book.executeTabUiCommand(UI.rename), true); assert.equal(first.requests.length, 1)
})

test('ambiguous focus never fans out and an explicit hostId only selects its active owner', t => {
  const runtime = fixture(t), first = bind(t, runtime, { id: 'first' }), second = bind(t, runtime, { id: 'second' })
  assert.equal(runtime.book.executeTabUiCommand(UI.rename), false)
  assert.equal(runtime.book.executeTabUiCommand(UI.rename, { hostId: 'missing' }), false)
  assert.equal(runtime.book.executeTabUiCommand(UI.rename, { hostId: 'second' }), true)
  assert.equal(first.requests.length, 0); assert.equal(second.requests.length, 1)
  clearSheetTabUiHosts(runtime.studio, runtime.unitId)
  assert.equal(runtime.book.executeTabUiCommand(UI.rename, { hostId: 'second' }), false)
})

test('duplicate host IDs are rejected and a disposed host cannot receive later commands', t => {
  const runtime = fixture(t), host = bind(t, runtime)
  assert.throws(() => bindSheetTabUiHost(runtime.studio, runtime.unitId, { id: 'host-one', active: () => true, focused: () => true, run: () => true }), /已注册/)
  host.binding.dispose(); host.binding.dispose()
  assert.equal(runtime.book.executeTabUiCommand(UI.rename), false); assert.equal(host.requests.length, 0)
})

test('disposing a workbook facade invalidates its registered UI host and pending Before dispatch', t => {
  const runtime = fixture(t), requests = [], source = runtime.studio.getWorkbookModel(runtime.unitId)
  const handle = runtime.book.bindTabUiHost({ id: 'facade-host', active: () => true, focused: () => true, run: request => { requests.push(request); return true } })
  t.onTestFinished(() => handle.dispose())
  before(t, runtime.studio, event => { if (event.id === UI.rename) runtime.book.dispose() })
  assert.throws(() => runtime.book.executeTabUiCommand(UI.rename), /disposed|释放|更改/)
  assert.equal(requests.length, 0); assert.equal(runtime.studio.getWorkbookModel(runtime.unitId), source)
  assert.equal(runtime.studio.executeCommandSync(UI.rename, { unitId: runtime.unitId }), false)
})

test('the workbook facade fixes its own unit and preserves the original WeakMap request guard', t => {
  const runtime = fixture(t), host = bind(t, runtime)
  assert.equal(runtime.book.executeTabUiCommand(UI.rename, { unitId: 'other-workbook', subUnitId: 'one' }), true)
  assert.equal(host.requests[0].unitId, runtime.unitId)
  let current = true
  const input = bindWorkbookCommandGuard({ subUnitId: 'one' }, () => { if (!current) throw new Error('old facade owner') })
  before(t, runtime.studio, event => { if (event.id === UI.rename) current = false })
  assert.throws(() => runtime.book.executeTabUiCommand(UI.rename, input), /old facade owner/)
  assert.equal(host.requests.length, 1)
})

for (const change of ['params', 'user', 'history', 'content', 'replacement', 'navigation', 'binding']) {
  test(`Before-command ${change} changes reject the captured tab UI host and keep the newer state`, t => {
    const runtime = fixture(t), host = bind(t, runtime), input = { unitId: runtime.unitId, subUnitId: 'one' }
    let changed
    before(t, runtime.studio, event => {
      if (event.id !== UI.rename) return
      if (change === 'params') input.subUnitId = 'two'
      if (change === 'user') Object.defineProperty(runtime.studio, 'currentUserId', { configurable: true, value: 'peer' })
      if (change === 'history') runtime.studio.editor.history.clear(runtime.unitId)
      if (change === 'content') runtime.book.getActiveSheet().getRange('B1').setValue('Observer edit')
      if (change === 'replacement') { runtime.office.disposeUnit(runtime.unitId); runtime.office.createWorkbook(model(runtime.unitId)) }
      if (change === 'navigation') { runtime.studio.activateDocument(runtime.studio.activeDocumentId); runtime.studio.activateWorkbook(runtime.unitId) }
      if (change === 'binding') { host.binding.dispose(); bind(t, runtime, { id: 'host-one' }) }
      changed = state(runtime.studio, runtime.unitId)
    })
    assert.throws(() => runtime.studio.executeCommandSync(UI.rename, input), /更改/)
    assert.equal(host.requests.length, 0); assert.deepEqual(state(runtime.studio, runtime.unitId), changed)
  })
}

test('a host that becomes available only during Before cannot receive the earlier request', t => {
  const runtime = fixture(t); let host
  before(t, runtime.studio, event => { if (event.id === UI.rename) host = bind(t, runtime) })
  assert.throws(() => runtime.studio.executeCommandSync(UI.rename), /更改/)
  assert.equal(host.requests.length, 0)
})

for (const commandId of Object.values(UI)) test(`canceling or locking ${commandId} does not invoke a UI host`, t => {
  const runtime = fixture(t, { protected: commandId === UI.unprotect || commandId === UI.changeProtection }), host = bind(t, runtime)
  const initial = state(runtime.studio, runtime.unitId), listener = before(t, runtime.studio, event => { if (event.id === commandId) event.cancel = true })
  assert.equal(runtime.book.executeTabUiCommand(commandId), false); listener.dispose()
  const lock = runtime.studio.acquireCommandLock([commandId], { id: 'tab-ui-lock', message: 'Locked' }, { unitId: runtime.unitId })
  t.onTestFinished(() => lock.dispose())
  assert.throws(() => runtime.book.executeTabUiCommand(commandId), /Locked|禁用|锁定/)
  assert.equal(host.requests.length, 0); assert.deepEqual(state(runtime.studio, runtime.unitId), initial)
})

for (const commandId of Object.values(UI).filter(id => sheetTabUiContentCommand(id))) test(`${commandId} observes its eventual content or panel command lock`, t => {
  const runtime = fixture(t, { protected: commandId === UI.unprotect || commandId === UI.changeProtection }), host = bind(t, runtime)
  const initial = state(runtime.studio, runtime.unitId), lock = runtime.studio.acquireCommandLock([sheetTabUiContentCommand(commandId)],
    { id: 'tab-content-lock', message: 'Underlying command locked' }, { unitId: runtime.unitId })
  t.onTestFinished(() => lock.dispose())
  assert.equal(runtime.book.executeTabUiCommand(commandId), false); assert.equal(host.requests.length, 0)
  assert.deepEqual(state(runtime.studio, runtime.unitId), initial)
})

test('read-only and structure-protected workbooks retain show-list and protection-view UI authority', t => {
  for (const options of [{ readOnly: true }, { structure: true }]) {
    const runtime = fixture(t, options), host = bind(t, runtime), initial = state(runtime.studio, runtime.unitId)
    assert.equal(runtime.book.executeTabUiCommand(UI.rename), false); assert.equal(runtime.book.executeTabUiCommand(UI.removeConfirm), false)
    assert.equal(runtime.book.executeTabUiCommand(UI.showMenu), true); assert.equal(runtime.book.executeTabUiCommand(UI.viewProtection), true)
    assert.deepEqual(host.requests.map(request => request.commandId), [UI.showMenu, UI.viewProtection])
    assert.deepEqual(state(runtime.studio, runtime.unitId), initial)
  }
})

test('protected worksheets separate viewing from editing and require the protection owner for management', t => {
  const runtime = fixture(t, { protected: true, owner: 'peer' }), host = bind(t, runtime)
  assert.equal(runtime.book.executeTabUiCommand(UI.rename), false); assert.equal(runtime.book.executeTabUiCommand(UI.changeProtection), false)
  assert.equal(runtime.book.executeTabUiCommand(UI.unprotect), false)
  assert.equal(runtime.book.executeTabUiCommand(UI.showMenu), true); assert.equal(runtime.book.executeTabUiCommand(UI.viewProtection), true)
  assert.deepEqual(host.requests.map(request => request.commandId), [UI.showMenu, UI.viewProtection])
})

test('a worksheet hidden from the user cannot expose any of its seven UI entries', t => {
  const runtime = fixture(t, { protected: true, owner: 'peer', viewState: 'noOneElseCanView' }), host = bind(t, runtime)
  assert.equal(runtime.studio.getWorkbookModel(runtime.unitId).activeSheetId, 'two')
  for (const id of Object.values(UI)) assert.equal(runtime.book.executeTabUiCommand(id, { subUnitId: 'one' }), false, id)
  assert.equal(host.requests.length, 0)
})

test('delete confirmation is unavailable for the last visible sheet or a protected range the user cannot edit', t => {
  const runtime = fixture(t), host = bind(t, runtime), source = runtime.studio.getWorkbookModel(runtime.unitId)
  source.sheets[1].visible = false
  assert.equal(runtime.book.executeTabUiCommand(UI.removeConfirm), false)
  source.sheets[1].visible = true
  source.sheets[0].rangeProtectionRules = [createSheetRangeProtectionRule({ description: 'Peer region', editState: 'onlyMe', viewState: 'othersCanView',
    allowedUserIds: [] }, [{ startRow: 0, startCol: 0, endRow: 1, endCol: 1 }], 'peer')]
  assert.equal(runtime.book.executeTabUiCommand(UI.removeConfirm), false); assert.equal(host.requests.length, 0)
})

test('protection providers deny creation and management without producing UI or content history', t => {
  const runtime = fixture(t), host = bind(t, runtime), initial = state(runtime.studio, runtime.unitId)
  const provider = runtime.studio.registerProtectionPermissionProvider(runtime.unitId, () => ({ createProtect: false, manageProtect: false }))
  t.onTestFinished(() => provider.dispose())
  assert.equal(runtime.book.executeTabUiCommand(UI.protect), false); assert.equal(host.requests.length, 0)
  assert.deepEqual(state(runtime.studio, runtime.unitId), initial)
})

test('invalid plain-data UI inputs are refused before host dispatch or getter evaluation', t => {
  const runtime = fixture(t), host = bind(t, runtime)
  for (const input of [null, [], '', { unitId: '' }, { subUnitId: 'one', sheetId: 'two' }, { hostId: ' ' },
    { expectedRevision: -1 }, { expectedHistoryGeneration: 1.5 }, { expectedUserId: '' }, { host: null }, { host: { unitId: 'book' } }]) {
    assert.throws(() => runtime.studio.executeCommandSync(UI.rename, input))
  }
  let reads = 0
  const accessor = {}; Object.defineProperty(accessor, 'unitId', { enumerable: true, get() { reads++; return runtime.unitId } })
  assert.throws(() => sheetTabUiInput(accessor)); assert.equal(reads, 0); assert.equal(host.requests.length, 0)
  assert.throws(() => sheetTabUiInput({ [Symbol('opaque')]: true }))
})

test('expected version and user mismatches reject an otherwise valid mounted host', t => {
  const runtime = fixture(t), host = bind(t, runtime), initial = state(runtime.studio, runtime.unitId)
  for (const input of [{ expectedRevision: initial.revision + 1 }, { expectedHistoryGeneration: initial.generation + 1 },
    { expectedUserId: 'peer' }, { host: { unitId: runtime.unitId, sheetId: 'two' } }]) {
    assert.throws(() => runtime.book.executeTabUiCommand(UI.rename, input), /更改/)
  }
  assert.equal(host.requests.length, 0); assert.deepEqual(state(runtime.studio, runtime.unitId), initial)
})
