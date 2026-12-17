import assert from 'node:assert/strict'
import { test, vi } from 'vitest'
import { createApp } from 'vue'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { bindWorkbookCommandGuard } from '../src/api/workbook-command-guards.ts'
import { SHEET_ACTIVATION_OPERATION, SET_WORKSHEET_ACTIVE_OPERATION, SHEET_ACTIVATION_OPERATION_IDS,
  SET_WORKSHEET_ACTIVATE_COMMAND, SHEET_ACTIVATION_COMMAND_IDS, parseSheetActivationInput } from '../src/api/sheet-activation-commands.ts'

const copy = value => JSON.parse(JSON.stringify(value))
function workbook(id = 'activation-book') {
  const value = createBlankWorkbook(); value.id = id; value.calculationMode = 'manual'
  const first = value.sheets[0]; first.id = 'one'; first.name = 'One'; first.rowCount = 20; first.columnCount = 10
  first.cells['0:0'] = createCell(0, 0, 'Preserved content')
  value.sheets = [first, ...['two', 'three', 'hidden'].map(id => ({ ...copy(first), id, name: id, visible: id !== 'hidden' }))]
  value.activeSheetId = first.id
  return value
}
function runtime(t, options = {}) {
  const studio = new OfficeStudio({ workbook: options.workbook ?? workbook(), currentUserId: 'viewer' })
  t.onTestFinished(() => studio.dispose())
  const office = FOffice.newAPI(studio), book = office.getActiveWorkbook(), unitId = book.getId()
  const input = (sheetId = 'two', extra = {}) => ({ unitId, subUnitId: sheetId, ...extra })
  return { studio, office, book, unitId, input }
}
function state(studio, unitId) {
  const savepoint = studio.editor.history.captureSavepoint(unitId), history = studio.editor.history.units[unitId]
  return { model: copy(studio.getWorkbookModel(unitId)), revision: studio.getWorkbookRevision(unitId),
    savepoint, dirty: studio.editor.history.isDirty(unitId),
    undo: history.undo.length, redo: history.redo.length, savedRevision: history.savedRevision }
}
function content(studio, unitId) {
  const snapshot = state(studio, unitId), { activeSheetId: _activeSheetId, ...model } = snapshot.model
  return { ...snapshot, model }
}
function activationClock(t) {
  vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] })
  t.onTestFinished(() => vi.useRealTimers())
}

test('activation requires explicit source identifiers and validates compatibility aliases and expectations', () => {
  assert.deepEqual(parseSheetActivationInput({ unitId: 'book', subUnitId: 'sheet' }), { unitId: 'book', subUnitId: 'sheet' })
  assert.deepEqual(parseSheetActivationInput({ unitId: 'book', sheetId: 'sheet' }), { unitId: 'book', subUnitId: 'sheet', sheetId: 'sheet' })
  for (const raw of [undefined, null, [], {}, { subUnitId: 'sheet' }, { unitId: 'book' },
    { unitId: '', subUnitId: 'sheet' }, { unitId: 'book', subUnitId: ' ' }, { unitId: 'book', subUnitId: 1 },
    { unitId: 'book', subUnitId: 'sheet', sheetId: 'other' }, { unitId: 'book', subUnitId: null, sheetId: 'sheet' },
    { unitId: 'book', subUnitId: 'sheet', activateUnit: 1 }, { unitId: 'book', subUnitId: 'sheet', host: 'other' },
    { unitId: 'book', subUnitId: 'sheet', expectedRevision: -1 }, { unitId: 'book', subUnitId: 'sheet', expectedHistoryGeneration: .5 },
    { unitId: 'book', subUnitId: 'sheet', expectedNavigationGeneration: Infinity }, { unitId: 'book', subUnitId: 'sheet', expectedUserId: '' }]) {
    assert.equal(parseSheetActivationInput(raw), undefined)
  }
})

test('activation does not invoke parameter accessors or accept inherited source identifiers', () => {
  let calls = 0
  const raw = { unitId: 'book' }
  Object.defineProperty(raw, 'subUnitId', { get() { calls++; return 'sheet' } })
  assert.equal(parseSheetActivationInput(raw), undefined); assert.equal(calls, 0)
  assert.equal(parseSheetActivationInput(Object.create({ unitId: 'book', subUnitId: 'sheet' })), undefined)
  for (const prototype of [null, { unrelated: true }]) {
    const owned = Object.assign(Object.create(prototype), { unitId: 'book', subUnitId: 'sheet' })
    assert.deepEqual(parseSheetActivationInput(owned), { unitId: 'book', subUnitId: 'sheet' })
  }
})

test('the fixed activation command yields four milliseconds then publishes its nested view operation', async t => {
  const { studio, unitId, input } = runtime(t), before = content(studio, unitId)
  activationClock(t)
  const generic = [], selections = [], changes = []
  studio.events.addEvent('BeforeCommandExecute', event => generic.push(['before', event.id, event.unitId, event.kind]))
  studio.events.addEvent('CommandExecuted', event => generic.push(['after', event.id, event.unitId, event.kind]))
  studio.events.addEvent('SelectionsChanged', event => selections.push(event.sheetId))
  studio.events.addEvent('ContentChanged', event => changes.push(event))
  const pending = studio.executeCommand(SET_WORKSHEET_ACTIVATE_COMMAND, input())
  await vi.advanceTimersByTimeAsync(0)
  await vi.advanceTimersByTimeAsync(3)
  assert.equal(studio.getWorkbookModel(unitId).activeSheetId, 'one')
  assert.deepEqual(generic, [['before', SET_WORKSHEET_ACTIVATE_COMMAND, unitId, 'workbook']])
  assert.deepEqual(content(studio, unitId), before)
  await vi.advanceTimersByTimeAsync(1)
  assert.equal(await pending, true)
  assert.equal(studio.getWorkbookModel(unitId).activeSheetId, 'two')
  assert.deepEqual(generic, [
    ['before', SET_WORKSHEET_ACTIVATE_COMMAND, unitId, 'workbook'],
    ['before', SET_WORKSHEET_ACTIVE_OPERATION, unitId, 'workbook'],
    ['after', SET_WORKSHEET_ACTIVE_OPERATION, unitId, 'workbook'],
    ['after', SET_WORKSHEET_ACTIVATE_COMMAND, unitId, 'workbook'],
  ])
  assert.deepEqual(selections, ['two']); assert.deepEqual(changes, [])
  assert.deepEqual(content(studio, unitId), before)
})

test('a delayed worksheet-list activation retains the same source guard in its nested view operation', async t => {
  const { studio, unitId, input } = runtime(t), before = state(studio, unitId)
  activationClock(t)
  let current = true
  const published = []
  const raw = bindWorkbookCommandGuard(input(), () => {
    if (!current) throw new DOMException('The new edit owns the worksheet', 'AbortError')
  })
  studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === SET_WORKSHEET_ACTIVE_OPERATION) current = false
  })
  studio.events.addEvent('CommandExecuted', event => published.push(event.id))
  const pending = studio.executeCommand(SET_WORKSHEET_ACTIVATE_COMMAND, raw)
  const rejected = assert.rejects(pending, { name: 'AbortError', message: 'The new edit owns the worksheet' })
  await vi.advanceTimersByTimeAsync(0)
  await vi.advanceTimersByTimeAsync(4)
  await rejected
  assert.deepEqual(state(studio, unitId), before)
  assert.deepEqual(published, [])
})

test('the public activation command resolves omitted identifiers while preserving explicit background focus', async t => {
  const { studio, unitId, input } = runtime(t), before = content(studio, unitId)
  assert.throws(() => studio.executeCommandSync(SET_WORKSHEET_ACTIVATE_COMMAND, input()), /异步执行/)
  assert.equal(await studio.executeCommand(SET_WORKSHEET_ACTIVATE_COMMAND), true)
  assert.equal(studio.getWorkbookModel(unitId).activeSheetId, 'one')
  assert.equal(await studio.executeCommand(SET_WORKSHEET_ACTIVATE_COMMAND, { subUnitId: 'two' }), true)
  assert.equal(studio.getWorkbookModel(unitId).activeSheetId, 'two')
  assert.equal(await studio.executeCommand(SET_WORKSHEET_ACTIVATE_COMMAND, {}), true)
  assert.deepEqual(content(studio, unitId), before)
  studio.createWorkbook(workbook('background-book'), false)
  const background = content(studio, 'background-book')
  assert.equal(await studio.executeCommand(SET_WORKSHEET_ACTIVATE_COMMAND, { unitId: 'background-book', sheetId: 'three' }), true)
  assert.equal(studio.getWorkbookModel('background-book').activeSheetId, 'three')
  assert.equal(studio.activeWorkbookId, unitId); assert.equal(studio.editor.state.activeKind, 'workbook')
  assert.deepEqual(content(studio, 'background-book'), background)
  assert.deepEqual(content(studio, unitId), before)
  const accepted = state(studio, unitId)
  for (const raw of [null, [], input('missing'), input('hidden'), input('two', { unitId: 'missing' }),
    input('two', { sheetId: 'three' }), { subUnitId: null, sheetId: 'three' }]) {
    assert.equal(await studio.executeCommand(SET_WORKSHEET_ACTIVATE_COMMAND, raw), false)
    assert.deepEqual(state(studio, unitId), accepted)
  }
})

for (const canceled of [SET_WORKSHEET_ACTIVATE_COMMAND, SET_WORKSHEET_ACTIVE_OPERATION]) {
  test(`the public activation command honors cancellation of ${canceled}`, async t => {
    const { studio, unitId, input } = runtime(t), before = state(studio, unitId), events = []
    studio.events.addEvent('BeforeCommandExecute', event => {
      events.push(['before', event.id]); if (event.id === canceled) event.cancel = true
    })
    studio.events.addEvent('CommandExecuted', event => events.push(['after', event.id]))
    assert.equal(await studio.executeCommand(SET_WORKSHEET_ACTIVATE_COMMAND, input()), false)
    assert.deepEqual(state(studio, unitId), before)
    assert.deepEqual(events, canceled === SET_WORKSHEET_ACTIVATE_COMMAND ? [['before', canceled]] : [
      ['before', SET_WORKSHEET_ACTIVATE_COMMAND], ['before', SET_WORKSHEET_ACTIVE_OPERATION], ['after', SET_WORKSHEET_ACTIVATE_COMMAND],
    ])
  })
}

for (const change of ['params', 'user', 'history', 'content', 'navigation', 'lock', 'permission', 'dispose']) {
  test(`the delayed activation rejects a ${change} change without overwriting newer state`, async t => {
    const { studio, unitId, input } = runtime(t), before = state(studio, unitId), raw = input(), events = []
    activationClock(t)
    studio.events.addEvent('CommandExecuted', event => events.push(event.id))
    const pending = studio.executeCommand(SET_WORKSHEET_ACTIVATE_COMMAND, raw)
    await vi.advanceTimersByTimeAsync(0)
    if (change === 'params') raw.subUnitId = 'three'
    if (change === 'user') Object.defineProperty(studio, 'currentUserId', { configurable: true, value: 'other' })
    if (change === 'history') studio.editor.history.clear(unitId)
    if (change === 'content') studio.executeCommandSync('sheet.command.set-workbook-name', { unitId, name: 'Newer name' })
    if (change === 'navigation') { studio.activateDocument(studio.activeDocumentId); studio.activateWorkbook(unitId) }
    if (change === 'lock') {
      const lease = studio.acquireCommandLock([SHEET_ACTIVATION_OPERATION], { id: 'delayed-lock', message: 'activation locked' }, { unitId })
      t.onTestFinished(() => lease.dispose())
    }
    if (change === 'permission') studio.assertCanViewWorksheet = () => { throw new Error('查看权限已撤销。') }
    if (change === 'dispose') studio.dispose()
    const rejected = assert.rejects(pending, change === 'lock' ? /locked|禁用/ : change === 'permission' ? /查看权限/ : /已更改/)
    await vi.advanceTimersByTimeAsync(4)
    await rejected
    assert.equal(events.includes(SET_WORKSHEET_ACTIVE_OPERATION), false)
    assert.equal(events.includes(SET_WORKSHEET_ACTIVATE_COMMAND), false)
    if (change === 'dispose') { assert.equal(studio.isDisposed, true); return }
    const after = state(studio, unitId)
    assert.equal(after.model.activeSheetId, 'one')
    assert.equal(after.revision, before.revision + (change === 'content' ? 1 : 0))
    if (change === 'content') { assert.equal(after.model.name, 'Newer name'); assert.equal(after.undo, before.undo + 1) }
    else if (change !== 'history') assert.deepEqual(after, before)
  })
}

for (const id of SHEET_ACTIVATION_OPERATION_IDS) test(`${id} publishes one view operation without changing content, history or dirty state`, t => {
  const { studio, unitId, input } = runtime(t), before = content(studio, unitId)
  const generic = [], selections = [], changes = []
  studio.events.addEvent('BeforeCommandExecute', event => generic.push(['before', event.id, event.unitId, event.kind]))
  studio.events.addEvent('CommandExecuted', event => generic.push(['after', event.id, event.unitId, event.kind]))
  studio.events.addEvent('SelectionsChanged', event => selections.push(event.sheetId))
  studio.events.addEvent('ContentChanged', event => changes.push(event))
  assert.equal(studio.executeCommandSync(id, input()), true)
  assert.equal(studio.getWorkbookModel(unitId).activeSheetId, 'two')
  assert.deepEqual(content(studio, unitId), before)
  assert.deepEqual(generic, [['before', id, unitId, 'workbook'], ['after', id, unitId, 'workbook']])
  assert.deepEqual(selections, ['two']); assert.deepEqual(changes, [])
  const accepted = studio.getWorkbookModel(unitId)
  assert.equal(studio.executeCommandSync(id, input()), true)
  assert.equal(studio.getWorkbookModel(unitId), accepted)
  assert.deepEqual(content(studio, unitId), before); assert.deepEqual(selections, ['two'])
})

test('explicit background operations preserve global focus while the existing Facade activates its target workbook', t => {
  const { studio, book, unitId } = runtime(t)
  studio.createWorkbook(workbook('background-book'), false)
  const before = content(studio, 'background-book'), primary = state(studio, unitId)
  assert.equal(studio.executeCommandSync(SET_WORKSHEET_ACTIVE_OPERATION, { unitId: 'background-book', subUnitId: 'two' }), true)
  assert.equal(studio.activeWorkbookId, unitId); assert.equal(book.getActiveSheet().getSheetId(), 'one')
  assert.deepEqual(state(studio, unitId), primary); assert.deepEqual(content(studio, 'background-book'), before)
  const background = FOffice.newAPI(studio).getWorkbook('background-book')
  assert.equal(background.setActiveSheet('three').getSheetId(), 'three')
  assert.equal(studio.activeWorkbookId, 'background-book'); assert.equal(studio.editor.state.activeKind, 'workbook')
  assert.deepEqual(content(studio, 'background-book'), before)
})

for (const asynchronous of [false, true]) test(`${asynchronous ? 'async' : 'sync'} activation cancellation preserves model and history`, async t => {
  const { studio, unitId, input } = runtime(t), before = state(studio, unitId), observed = []
  studio.events.addEvent('BeforeCommandExecute', event => { observed.push(event.id); event.cancel = true })
  studio.events.addEvent('CommandExecuted', event => observed.push('unexpected ' + event.id))
  const result = asynchronous ? await studio.executeCommand(SHEET_ACTIVATION_OPERATION, input()) : studio.executeCommandSync(SHEET_ACTIVATION_OPERATION, input())
  assert.equal(result, false); assert.deepEqual(state(studio, unitId), before)
  assert.deepEqual(observed, [SHEET_ACTIVATION_OPERATION])
})

test('the existing setActiveSheet Facade uses the cancellable operation and keeps its return contract', t => {
  const { studio, book, unitId } = runtime(t), before = state(studio, unitId), events = []
  const hook = studio.events.addEvent('BeforeCommandExecute', event => { events.push(event.id); event.cancel = true })
  assert.throws(() => book.setActiveSheet('two'), /canceled/)
  assert.deepEqual(events, [SHEET_ACTIVATION_OPERATION]); assert.deepEqual(state(studio, unitId), before)
  hook.dispose()
  assert.equal(book.setActiveSheet(book.getSheetBySheetId('two')).getSheetId(), 'two')
})

test('first activation of a background workbook captures the lazily allocated history', t => {
  const { studio, unitId } = runtime(t)
  const id = 'background-lazy'
  studio.createWorkbook(workbook(id), false)
  assert.equal(studio.executeCommandSync(SET_WORKSHEET_ACTIVE_OPERATION, { unitId: id, subUnitId: 'two' }), true)
  assert.equal(studio.getWorkbookModel(id).activeSheetId, 'two')
  assert.equal(studio.activeWorkbookId, unitId)
  assert.equal(studio.editor.history.units[id].undo.length, 0)
})

test('invalid, missing and hidden activation targets do not change an accepted view', t => {
  const { studio, unitId, input } = runtime(t), before = state(studio, unitId)
  for (const raw of [undefined, {}, input('missing'), input('hidden'), input('two', { unitId: 'missing' }), input('two', { sheetId: 'three' })]) {
    assert.equal(studio.executeCommandSync(SET_WORKSHEET_ACTIVE_OPERATION, raw), false)
    assert.deepEqual(state(studio, unitId), before)
  }
})

test('stale revision, history, user and workbench expectations reject an otherwise valid target', t => {
  const { studio, unitId, input } = runtime(t), before = state(studio, unitId)
  for (const extra of [{ expectedRevision: before.revision + 1 }, { expectedHistoryGeneration: before.savepoint.generation + 1 },
    { expectedNavigationGeneration: studio.workbenchNavigationGeneration + 1 }, { expectedUserId: 'other' }]) {
    assert.throws(() => studio.executeCommandSync(SHEET_ACTIVATION_OPERATION, input('two', extra)), /已更改/)
    assert.deepEqual(state(studio, unitId), before)
  }
  studio.activateDocument(studio.activeDocumentId)
  assert.throws(() => studio.executeCommandSync(SHEET_ACTIVATION_OPERATION, input('two', { host: 'workbench' })), /已更改/)
  assert.deepEqual(state(studio, unitId), before)
})

test('all activation IDs honor any alias lock and unrelated unit locks stay isolated', async t => {
  const { studio, unitId, input } = runtime(t), before = state(studio, unitId)
  for (const locked of SHEET_ACTIVATION_COMMAND_IDS) {
    const lease = studio.acquireCommandLock([locked], { id: 'activation-lock', message: 'activation locked' }, { unitId })
    try {
      for (const command of SHEET_ACTIVATION_OPERATION_IDS) assert.throws(() => studio.executeCommandSync(command, input()), /locked|禁用/)
      await assert.rejects(studio.executeCommand(SET_WORKSHEET_ACTIVATE_COMMAND, input()), /locked|禁用/)
      assert.deepEqual(state(studio, unitId), before)
    } finally { lease.dispose() }
  }
  const lease = studio.acquireCommandLock(SHEET_ACTIVATION_COMMAND_IDS, { id: 'other-lock', message: 'other unit' }, { unitId: 'other' })
  try {
    assert.equal(studio.executeCommandSync(SHEET_ACTIVATION_OPERATION, input()), true)
    assert.equal(await studio.executeCommand(SET_WORKSHEET_ACTIVATE_COMMAND, input('three')), true)
  }
  finally { lease.dispose() }
})

test('locks acquired inside BeforeCommandExecute prevent the view operation', t => {
  const { studio, unitId, input } = runtime(t), before = state(studio, unitId)
  let lease
  studio.events.addEvent('BeforeCommandExecute', () => { lease = studio.acquireCommandLock([SET_WORKSHEET_ACTIVE_OPERATION],
    { id: 'late-lock', message: 'late activation lock' }, { unitId }) })
  try {
    assert.throws(() => studio.executeCommandSync(SHEET_ACTIVATION_OPERATION, input()), /禁用/)
    assert.deepEqual(state(studio, unitId), before)
  } finally { lease?.dispose() }
})

test('BeforeCommandExecute parameter, user, history and navigation reentry rejects the original target', t => {
  for (const change of ['params', 'user', 'history', 'navigation']) {
    const { studio, unitId, input } = runtime(t), before = content(studio, unitId), raw = input()
    studio.events.addEvent('BeforeCommandExecute', () => {
      if (change === 'params') raw.subUnitId = 'three'
      if (change === 'user') Object.defineProperty(studio, 'currentUserId', { configurable: true, value: 'other' })
      if (change === 'history') studio.editor.history.clear(unitId)
      if (change === 'navigation') { studio.activateDocument(studio.activeDocumentId); studio.activateWorkbook(unitId) }
    })
    assert.throws(() => studio.executeCommandSync(SHEET_ACTIVATION_OPERATION, raw), /已更改/)
    assert.equal(studio.getWorkbookModel(unitId).activeSheetId, 'one')
    assert.equal(studio.getWorkbookRevision(unitId), before.revision)
    if (change !== 'history') assert.deepEqual(content(studio, unitId), before)
  }
})

test('a newer content command in BeforeCommandExecute is preserved without activating the stale target', t => {
  const { studio, unitId, input } = runtime(t), before = state(studio, unitId)
  studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === SHEET_ACTIVATION_OPERATION) studio.executeCommandSync('sheet.command.set-workbook-name', { unitId, name: 'Newer name' })
  })
  assert.throws(() => studio.executeCommandSync(SHEET_ACTIVATION_OPERATION, input()), /已更改/)
  const after = state(studio, unitId)
  assert.equal(after.model.activeSheetId, 'one'); assert.equal(after.model.name, 'Newer name')
  assert.equal(after.revision, before.revision + 1); assert.equal(after.undo, before.undo + 1)
})

test('view permission allows an edit-protected target but rejects an inaccessible worksheet', t => {
  const source = workbook(), rule = { id: 'protected', permissionId: 'protected', unitType: 'worksheet', ownerUserId: 'owner',
    allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView' }
  source.sheets[1].worksheetProtection = rule
  source.sheets[2].worksheetProtection = { ...rule, id: 'private', permissionId: 'private', viewState: 'noOneElseCanView' }
  const { studio, unitId, input } = runtime(t, { workbook: source }), before = content(studio, unitId)
  assert.equal(studio.executeCommandSync(SET_WORKSHEET_ACTIVE_OPERATION, input()), true)
  assert.deepEqual(content(studio, unitId), before)
  assert.throws(() => studio.executeCommandSync(SET_WORKSHEET_ACTIVE_OPERATION, input('three')), /查看权限/)
  assert.equal(studio.getWorkbookModel(unitId).activeSheetId, 'two'); assert.deepEqual(content(studio, unitId), before)
})

test('permission callback reentry is checked before publishing an activation', t => {
  const { studio, unitId, input } = runtime(t), before = state(studio, unitId)
  const original = studio.assertCanViewWorksheet.bind(studio)
  let navigated = false
  studio.assertCanViewWorksheet = (unit, sheet) => {
    original(unit, sheet)
    if (!navigated) { navigated = true; studio.activateDocument(studio.activeDocumentId) }
  }
  assert.throws(() => studio.executeCommandSync(SHEET_ACTIVATION_OPERATION, input()), /已更改/)
  assert.deepEqual(state(studio, unitId), before); assert.equal(studio.editor.state.activeKind, 'document')
})

test('a nested activation in BeforeCommandExecute keeps its accepted view and cancels the older operation', t => {
  const { studio, unitId, input } = runtime(t), before = content(studio, unitId), observed = []
  studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === SHEET_ACTIVATION_OPERATION) studio.executeCommandSync(SET_WORKSHEET_ACTIVE_OPERATION, input('three'))
  })
  studio.events.addEvent('CommandExecuted', event => observed.push(event.id))
  assert.throws(() => studio.executeCommandSync(SHEET_ACTIVATION_OPERATION, input()), /已更改/)
  assert.equal(studio.getWorkbookModel(unitId).activeSheetId, 'three')
  assert.deepEqual(content(studio, unitId), before); assert.deepEqual(observed, [SET_WORKSHEET_ACTIVE_OPERATION])
})

test('navigation from an accepted selection observer is not overwritten by activateUnit', t => {
  const { studio, unitId, input } = runtime(t), before = content(studio, unitId)
  studio.events.addEvent('SelectionsChanged', event => {
    if (event.sheetId === 'two') studio.activateDocument(studio.activeDocumentId)
  })
  assert.equal(studio.executeCommandSync(SHEET_ACTIVATION_OPERATION, input('two', { activateUnit: true })), true)
  assert.equal(studio.editor.state.activeKind, 'document'); assert.deepEqual(content(studio, unitId), before)
})

for (const authorityFocused of [true, false]) test(`scoped activation projects its view and emits once with authority ${authorityFocused ? 'on' : 'off'} the workbook`, t => {
  const { studio, unitId } = runtime(t)
  studio.setSelections(unitId, 'two', [{ startRow: 4, endRow: 4, startColumn: 3, endColumn: 3 }])
  FOffice.newAPI(studio).getWorkbook(unitId).setActiveSheet('one')
  if (!authorityFocused) studio.activateDocument(studio.activeDocumentId)
  const context = studio.createWorkbenchContext(unitId), before = content(studio, unitId), selections = []
  t.onTestFinished(() => context.dispose())
  studio.events.addEvent('SelectionsChanged', event => selections.push(event))
  const book = FOffice.newAPI(context).getWorkbook(unitId)
  assert.equal(book.setActiveSheet('two').getSheetId(), 'two')
  assert.equal(context.editor.workbook.model, studio.getWorkbookModel(unitId))
  assert.equal(context.editor.workbook.model.activeSheetId, 'two')
  assert.equal(context.editor.state.selectedRange.startRow, 4); assert.equal(context.editor.state.selectedRange.startCol, 3)
  assert.equal(studio.editor.state.activeKind, authorityFocused ? 'workbook' : 'document')
  assert.equal(selections.length, 1); assert.equal(selections[0].sheetId, 'two')
  assert.deepEqual(content(studio, unitId), before)
  book.setActiveSheet('two'); assert.equal(selections.length, 1)
})

test('a read-only scoped workbook can change its view without receiving content edit authority', t => {
  const { studio, unitId } = runtime(t), context = studio.createWorkbenchContext(unitId, { readOnly: true })
  t.onTestFinished(() => context.dispose())
  const before = content(studio, unitId), book = FOffice.newAPI(context).getWorkbook(unitId)
  assert.equal(context.isReadOnly, true); assert.equal(book.setActiveSheet('two').getSheetId(), 'two')
  assert.equal(context.editor.workbook.model.activeSheetId, 'two'); assert.deepEqual(content(studio, unitId), before)
  assert.throws(() => book.getActiveSheet().getRange('A1').setValue('Forbidden'), /只读/)
  assert.deepEqual(content(studio, unitId), before)
})

test('a window opened from the parent app keeps its own stores while publishing edits to shared history', t => {
  const { studio, unitId, book } = runtime(t)
  const app = createApp({})
  app.use(studio.pinia)
  const child = app.runWithContext(() => studio.createWorkbenchContext(unitId, { workbookWindow: { activeSheetId: 'one' } }))
  try {
    for (const key of ['workbook', 'document', 'parser', 'history']) assert.notEqual(child.editor[key], studio.editor[key], key)
    const sheet = FOffice.newAPI(child).getWorkbook(unitId).getActiveSheet()
    sheet.getRange('A1').setValue('Window draft')
    assert.equal(child.executeCommandSync(SHEET_ACTIVATION_OPERATION, { unitId, subUnitId: 'two', activateUnit: true }), true)
    assert.equal(child.getWorkbookModel(unitId).activeSheetId, 'two')
    assert.equal(book.getActiveSheet().getSheetId(), 'one')
    assert.equal(book.getActiveSheet().getRange('A1').getValue(), 'Window draft')
    book.undo()
    assert.equal(book.getActiveSheet().getRange('A1').getValue(), 'Preserved content')
    assert.equal(child.getWorkbookModel(unitId).activeSheetId, 'two')
  } finally { child.dispose() }
})

test('workbook windows keep independent active sheets, selections and activation locks', async t => {
  const { studio, unitId, book } = runtime(t), before = content(studio, unitId)
  const first = studio.createWorkbenchContext(unitId, { workbookWindow: { activeSheetId: 'one' } })
  const second = studio.createWorkbenchContext(unitId, { workbookWindow: { activeSheetId: 'one' } })
  t.onTestFinished(() => { first.dispose(); second.dispose() })
  const firstBook = FOffice.newAPI(first).getWorkbook(unitId), secondBook = FOffice.newAPI(second).getWorkbook(unitId)
  firstBook.setActiveSheet('two'); secondBook.setActiveSheet('three')
  assert.equal(firstBook.getActiveSheet().getSheetId(), 'two'); assert.equal(secondBook.getActiveSheet().getSheetId(), 'three')
  assert.equal(book.getActiveSheet().getSheetId(), 'one'); assert.deepEqual(content(studio, unitId), before)
  first.setSelections(unitId, 'two', [{ startRow: 6, endRow: 6, startColumn: 2, endColumn: 2 }])
  assert.equal(first.editor.state.selectedRange.startRow, 6); assert.equal(studio.editor.state.selectedRange.startRow, 0)
  const lease = first.acquireCommandLock(SHEET_ACTIVATION_COMMAND_IDS, { id: 'window-lock', message: 'window locked' }, { unitId })
  try {
    assert.throws(() => firstBook.setActiveSheet('three'), /locked/)
    await assert.rejects(first.executeCommand(SET_WORKSHEET_ACTIVATE_COMMAND, { unitId, subUnitId: 'three' }), /locked/)
    assert.equal(await second.executeCommand(SET_WORKSHEET_ACTIVATE_COMMAND, { unitId, subUnitId: 'two' }), true)
    assert.equal(secondBook.getActiveSheet().getSheetId(), 'two')
    assert.equal(book.getActiveSheet().getSheetId(), 'one'); assert.deepEqual(content(studio, unitId), before)
  } finally { lease.dispose() }
})

test('view activation is retained by the existing public snapshot reopen contract', t => {
  const { studio, book, unitId } = runtime(t), before = content(studio, unitId)
  book.setActiveSheet('two')
  const saved = book.save(), reopened = new OfficeStudio({ workbook: saved, currentUserId: studio.currentUserId })
  t.onTestFinished(() => reopened.dispose())
  assert.equal(saved.activeSheetId, 'two'); assert.equal(reopened.getWorkbookModel(unitId).activeSheetId, 'two')
  assert.deepEqual(content(studio, unitId), before)
  assert.deepEqual(reopened.getWorkbookModel(unitId).sheets, saved.sheets)
})
