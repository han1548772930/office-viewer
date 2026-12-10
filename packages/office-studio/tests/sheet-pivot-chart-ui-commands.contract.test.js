// Deferred drafts: execute in the final unified validation stage.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { bindWorkbookCommandGuard } from '../src/api/workbook-command-guards.ts'
import { SHEET_PIVOT_CHART_UI_COMMANDS as UI, bindSheetPivotChartUiHost, clearSheetPivotChartUiHosts,
  isSheetPivotChartUiCommand, sheetPivotChartUiInput } from '../src/api/sheet-pivot-chart-ui-commands.ts'
import { pivotChartUIIds as ids, pivotChartUIWorkbook } from './fixtures/pivot-chart-ui-fixture.js'

const copy = value => JSON.parse(JSON.stringify(value))
function fixture(t, options = {}) {
  const root = new OfficeStudio({ workbook: pivotChartUIWorkbook(options), currentUserId: options.currentUserId ?? 'owner' })
  const studio = options.readOnly ? root.createWorkbenchContext(ids.unit, { readOnly: true }) : root
  t.onTestFinished(() => { if (studio !== root) studio.dispose(); root.dispose() })
  const office = FOffice.newAPI(studio), book = office.getActiveWorkbook()
  book.setActiveSheet(options.settings ? ids.host : ids.source)
  book.getActiveSheet().getRange(options.settings ? 'A1' : 'D3:H7').activate()
  return { root, studio, office, book, unitId: ids.unit }
}
function state(runtime) {
  const { studio, unitId } = runtime, history = studio.editor.history.units[unitId]
  return { model: copy(studio.getWorkbookModel(unitId)), revision: studio.getWorkbookRevision(unitId),
    generation: studio.editor.history.captureSavepoint(unitId).generation, undo: history?.undo.length ?? 0,
    redo: history?.redo.length ?? 0, dirty: studio.editor.history.isDirty(unitId) }
}
function bind(t, runtime, options = {}) {
  const requests = [], registration = bindSheetPivotChartUiHost(runtime.studio, runtime.unitId, {
    id: options.id ?? 'pivot-host', active: options.active ?? (() => true), focused: options.focused ?? (() => true),
    run: request => { request.assertCurrent(); requests.push(request); return options.run?.(request) ?? options.accepted ?? true },
  })
  t.onTestFinished(() => registration.dispose()); return { registration, requests }
}
function before(t, studio, callback) {
  const registration = studio.events.addEvent('BeforeCommandExecute', callback)
  t.onTestFinished(() => registration.dispose()); return registration
}
const inputFor = commandId => commandId === UI.openPanel ? { subUnitId: ids.host, pivotChartId: ids.owned } : { subUnitId: ids.source }

test('three canonical public UI IDs keep the fixed 1.6.3 operation and command names', () => {
  assert.deepEqual(Object.values(UI), ['sheet.command.menu-insert-pivot-chart', 'sheet.operation.open-pivot-table-range-selector-panel',
    'sheet.operation.open-pivot-chart-panel'])
  assert.ok(Object.values(UI).every(isSheetPivotChartUiCommand)); assert.equal(isSheetPivotChartUiCommand('sheet.operation.open-pivot-chart'), false)
})

for (const commandId of Object.values(UI)) test(`${commandId} reaches one bound host and emits its workbook event without content history`, async t => {
  const runtime = fixture(t, { settings: commandId === UI.openPanel }), host = bind(t, runtime), initial = state(runtime), events = []
  before(t, runtime.studio, event => { if (event.id === commandId) events.push({ id: event.id, unitId: event.unitId, kind: event.kind }) })
  assert.equal(await runtime.book.executePivotChartUiCommand(commandId, inputFor(commandId)), true)
  assert.deepEqual(events, [{ id: commandId, unitId: ids.unit, kind: 'workbook' }]); assert.equal(host.requests.length, 1)
  assert.equal(host.requests[0].commandId, commandId); assert.equal(host.requests[0].unitId, ids.unit)
  assert.equal(host.requests[0].source, runtime.studio.getWorkbookModel(ids.unit)); assert.equal(host.requests[0].userId, 'owner')
  assert.deepEqual(state(runtime), initial)
})

test('no host, a rejecting host and inactive workbook commands leave content unchanged', async t => {
  const runtime = fixture(t), initial = state(runtime)
  assert.equal(await runtime.book.executePivotChartUiCommand(UI.insert), false)
  const host = bind(t, runtime, { accepted: false })
  assert.equal(await runtime.book.executePivotChartUiCommand(UI.insert), false); assert.equal(host.requests.length, 1)
  runtime.studio.activateDocument(runtime.studio.activeDocumentId)
  assert.equal(await runtime.book.executePivotChartUiCommand(UI.insert), false); assert.equal(host.requests.length, 1)
  assert.deepEqual(state(runtime), initial)
})

test('implicit routing chooses a unique active host or the sole focused host', async t => {
  const runtime = fixture(t), first = bind(t, runtime, { id: 'first', focused: () => false }), second = bind(t, runtime, { id: 'second' })
  assert.equal(await runtime.book.executePivotChartUiCommand(UI.insert), true); assert.equal(first.requests.length, 0); assert.equal(second.requests.length, 1)
  second.registration.dispose()
  assert.equal(await runtime.book.executePivotChartUiCommand(UI.insert), true); assert.equal(first.requests.length, 1)
})

test('ambiguous focus never fans out while an explicit host respects its registration', async t => {
  const runtime = fixture(t), first = bind(t, runtime, { id: 'first' }), second = bind(t, runtime, { id: 'second' })
  assert.equal(await runtime.book.executePivotChartUiCommand(UI.insert), false)
  assert.equal(await runtime.book.executePivotChartUiCommand(UI.insert, { hostId: 'missing' }), false)
  assert.equal(await runtime.book.executePivotChartUiCommand(UI.insert, { hostId: 'second' }), true)
  assert.equal(first.requests.length, 0); assert.equal(second.requests.length, 1)
  clearSheetPivotChartUiHosts(runtime.studio, ids.unit)
  assert.equal(await runtime.book.executePivotChartUiCommand(UI.insert, { hostId: 'second' }), false)
})

test('duplicate host IDs reject and disposal is idempotent', async t => {
  const runtime = fixture(t), host = bind(t, runtime)
  assert.throws(() => bindSheetPivotChartUiHost(runtime.studio, ids.unit, { id: 'pivot-host', active: () => true,
    focused: () => true, run: () => true }), /已注册/)
  host.registration.dispose(); host.registration.dispose()
  assert.equal(await runtime.book.executePivotChartUiCommand(UI.insert), false); assert.equal(host.requests.length, 0)
})

test('Facade fixes its workbook target and preserves the original WeakMap guard', async t => {
  const runtime = fixture(t), host = bind(t, runtime)
  assert.equal(await runtime.book.executePivotChartUiCommand(UI.insert, { unitId: 'foreign' }), true)
  assert.equal(host.requests[0].unitId, ids.unit)
  let current = true
  const input = bindWorkbookCommandGuard({}, () => { if (!current) throw new Error('stale caller guard') })
  before(t, runtime.studio, event => { if (event.id === UI.insert) current = false })
  await assert.rejects(runtime.book.executePivotChartUiCommand(UI.insert, input), /stale caller guard/)
  assert.equal(host.requests.length, 1)
})

for (const change of ['params', 'user', 'history', 'content', 'in-place', 'selection', 'navigation', 'binding']) {
  test(`Before ${change} rejects the captured invocation without changing the observer's newer state`, async t => {
    const runtime = fixture(t), host = bind(t, runtime), input = { unitId: ids.unit, subUnitId: ids.source, mode: 'chartOnly' }
    let changed
    before(t, runtime.studio, event => {
      if (event.id !== UI.insert) return
      if (change === 'params') input.mode = 'withPivotTable'
      if (change === 'user') Object.defineProperty(runtime.studio, 'currentUserId', { configurable: true, value: 'peer' })
      if (change === 'history') runtime.studio.editor.history.clear(ids.unit)
      if (change === 'content') runtime.book.getActiveSheet().getRange('J20').setValue('Observer edit')
      if (change === 'in-place') runtime.studio.getWorkbookModel(ids.unit).name = 'Mutated by observer'
      if (change === 'selection') runtime.studio.setSelections(ids.unit, ids.source, [runtime.book.getActiveSheet().getRange('D3:H7').getRange()],
        { primary: { row: 3, column: 4 } })
      if (change === 'navigation') { runtime.book.setActiveSheet(ids.other); runtime.book.setActiveSheet(ids.source) }
      if (change === 'binding') { host.registration.dispose(); bind(t, runtime) }
      changed = state(runtime)
    })
    await assert.rejects(runtime.studio.executeCommand(UI.insert, input), /更改/)
    assert.equal(host.requests.length, 0); assert.deepEqual(state(runtime), changed)
  })
}

test('a host registered only during Before cannot receive the earlier invocation', async t => {
  const runtime = fixture(t); let host
  before(t, runtime.studio, event => { if (event.id === UI.insert) host = bind(t, runtime) })
  await assert.rejects(runtime.book.executePivotChartUiCommand(UI.insert), /更改/)
  assert.equal(host.requests.length, 0)
})

for (const commandId of Object.values(UI)) test(`canceled and locked ${commandId} cannot reach a host`, async t => {
  const runtime = fixture(t, { settings: commandId === UI.openPanel }), host = bind(t, runtime), initial = state(runtime)
  const listener = before(t, runtime.studio, event => { if (event.id === commandId) event.cancel = true })
  assert.equal(await runtime.book.executePivotChartUiCommand(commandId, inputFor(commandId)), false); listener.dispose()
  const lock = runtime.studio.acquireCommandLock([commandId], { id: 'pivot-ui-lock', message: 'Locked' }, { unitId: ids.unit })
  t.onTestFinished(() => lock.dispose())
  await assert.rejects(runtime.book.executePivotChartUiCommand(commandId, inputFor(commandId)), /Locked|禁用|锁定/)
  assert.equal(host.requests.length, 0); assert.deepEqual(state(runtime), initial)
})

test('read-only users can open an existing readable report but cannot create one', async t => {
  const runtime = fixture(t, { readOnly: true, settings: true }), host = bind(t, runtime), initial = state(runtime)
  assert.equal(await runtime.book.executePivotChartUiCommand(UI.openPanel, inputFor(UI.openPanel)), true)
  assert.equal(await runtime.book.executePivotChartUiCommand(UI.insert), false)
  assert.equal(await runtime.book.executePivotChartUiCommand(UI.selectPivotTableRange), false)
  assert.equal(host.requests.length, 1); assert.deepEqual(state(runtime), initial)
})

test('missing charts and hidden report sources refuse the panel rather than creating a draft', async t => {
  const runtime = fixture(t, { hiddenSource: true, settings: true, currentUserId: 'peer' }), host = bind(t, runtime)
  assert.equal(await runtime.book.executePivotChartUiCommand(UI.openPanel, { pivotChartId: 'missing' }), false)
  assert.equal(await runtime.book.executePivotChartUiCommand(UI.openPanel, inputFor(UI.openPanel)), false)
  assert.equal(host.requests.length, 0)
})

for (const change of ['user', 'history', 'binding', 'selection']) test(`a pending host request rechecks ${change} after awaiting`, async t => {
  const runtime = fixture(t), initial = state(runtime); let release, start
  const gate = new Promise(resolve => { release = resolve }), started = new Promise(resolve => { start = resolve })
  const host = bind(t, runtime, { run: async request => { start(); await gate; request.assertCurrent(); return true } })
  const outcome = runtime.book.executePivotChartUiCommand(UI.insert).then(value => ({ value }), error => ({ error }))
  await started
  if (change === 'user') Object.defineProperty(runtime.studio, 'currentUserId', { configurable: true, value: 'peer' })
  if (change === 'history') runtime.studio.editor.history.clear(ids.unit)
  if (change === 'binding') host.registration.dispose()
  if (change === 'selection') runtime.book.getActiveSheet().getRange('A1').activate()
  release(); const result = await outcome
  assert.match(result.error?.message ?? '', /更改/); assert.equal(host.requests.length, 1)
  assert.deepEqual(state(runtime).model, initial.model); assert.equal(state(runtime).undo, initial.undo)
})

test('plain input validation preserves optional fields and rejects accessors, symbols and invalid targets', () => {
  const input = { mode: 'chartOnly', pivotChartId: ids.owned, fieldId: 'amount', expectedRevision: 0 }
  assert.equal(sheetPivotChartUiInput(input), input)
  for (const invalid of [null, [], new Date(), { mode: 'invalid' }, { hostId: '' }, { pivotChartId: '' }, { fieldId: '' },
    { expectedRevision: NaN }, { expectedHistoryGeneration: -1 }, { sheetId: ids.source, subUnitId: ids.host },
    { get mode() { throw new Error('accessor must not execute') } }, { [Symbol('hidden')]: true }]) assert.throws(() => sheetPivotChartUiInput(invalid))
})
