// Deferred drafts: execute during the final unified validation stage.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { bindWorkbookCommandGuard } from '../src/api/workbook-command-guards.ts'
import { SHEET_PIVOT_TABLE_UI_COMMANDS as UI } from '../src/api/sheet-pivot-table-ui-commands.ts'
import { pivotTableFilterCells, pivotTableFilterCellAvailable } from '../src/features/pivot/services/pivot-table-report-layout.ts'
import { pivotChartUIIds as ids, pivotChartUIWorkbook } from './fixtures/pivot-chart-ui-fixture.js'
import { readSheetPivotTablePanelSelection } from '../src/features/pivot/services/sheet-pivot-table-ui.ts'

test('an empty report is discoverable at its anchor only until it has output', () => {
  const workbook = pivotChartUIWorkbook(), report = workbook.pivotTables.find(item => item.id === ids.primary)
  report.fields = []
  delete report.outputRange
  const primary = { row: report.anchor.row, column: report.anchor.col }
  assert.equal(readSheetPivotTablePanelSelection(workbook, ids.host, primary, 'owner'), report)
  assert.equal(readSheetPivotTablePanelSelection(workbook, ids.host, { ...primary, column: primary.column + 1 }, 'owner'), undefined)
  assert.equal(readSheetPivotTablePanelSelection(workbook, ids.source, primary, 'owner'), undefined)
})

function fixture(t, options = {}) {
  const root = new OfficeStudio({ workbook: pivotChartUIWorkbook(options), currentUserId: options.currentUserId ?? 'owner' })
  const studio = options.readOnly ? root.createWorkbenchContext(ids.unit, { readOnly: true }) : root
  t.onTestFinished(() => { if (studio !== root) studio.dispose(); root.dispose() })
  const book = FOffice.newAPI(studio).getActiveWorkbook()
  book.setActiveSheet(ids.host)
  book.getActiveSheet().getRange('A25').activate()
  const requests = [], filterRequests = [], host = { id: 'report-host', active: () => true, focused: () => true,
    open(request) { request.assertCurrent(); requests.push(request); return true },
    ...(options.filterHost ? { openFilter(request) { assert.equal(this, host); request.assertCurrent(); filterRequests.push(request); return true } } : {}) }
  const registration = book.bindPivotTableUiHost(host)
  t.onTestFinished(() => registration.dispose())
  return { root, studio, book, requests, filterRequests, registration }
}

function state(f) {
  return { model: JSON.stringify(f.studio.getWorkbookModel(ids.unit)), selection: JSON.stringify(f.studio.getSelectionState(ids.unit, ids.host)),
    revision: f.studio.getWorkbookRevision(ids.unit), generation: f.studio.editor.history.captureSavepoint(ids.unit).generation,
    dirty: f.studio.editor.history.isDirty(ids.unit) }
}

test('the report Facade opens one bound host without changing selection, model or content history', async t => {
  const f = fixture(t), initial = state(f), events = []
  const before = f.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === UI.openPanel) events.push(event) })
  t.onTestFinished(() => before.dispose())
  assert.equal(await f.book.openPivotTablePanel(ids.primary), true)
  assert.equal(f.requests.length, 1)
  assert.equal(f.requests[0].report.id, ids.primary)
  assert.equal(f.requests[0].source, f.studio.getWorkbookModel(ids.unit))
  assert.equal(events.length, 1)
  assert.equal(events[0].kind, 'workbook')
  assert.equal(events[0].unitId, ids.unit)
  assert.deepEqual(state(f), initial)
})

test('read-only report inspection remains available while hidden source ranges refuse the panel', async t => {
  const readable = fixture(t, { readOnly: true }), before = state(readable)
  assert.equal(await readable.book.openPivotTablePanel(ids.primary), true)
  assert.equal(readable.requests.length, 1)
  assert.deepEqual(state(readable), before)
  const hidden = fixture(t, { hiddenSource: true, currentUserId: 'peer' }), initial = state(hidden)
  assert.equal(await hidden.book.openPivotTablePanel(ids.primary), false)
  assert.equal(hidden.requests.length, 0)
  assert.deepEqual(state(hidden), initial)
})

test('cancel and command lock refuse the shared report operation before reaching the host', async t => {
  const f = fixture(t), initial = state(f)
  const veto = f.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === UI.openPanel) event.cancel = true })
  t.onTestFinished(() => veto.dispose())
  assert.equal(await f.book.openPivotTablePanel(ids.primary), false)
  veto.dispose()
  const lock = f.studio.acquireCommandLock([UI.openPanel], { id: 'report-lock', message: 'Report locked' }, { unitId: ids.unit })
  t.onTestFinished(() => lock.dispose())
  await assert.rejects(f.book.openPivotTablePanel(ids.primary), /Report locked/)
  assert.equal(f.requests.length, 0)
  assert.deepEqual(state(f), initial)
})

for (const change of ['facade', 'host', 'user', 'selection', 'history', 'params']) test(`report Facade rechecks ${change} after Before`, async t => {
  const f = fixture(t), input = { pivotTableId: ids.primary }, initial = state(f)
  const before = f.studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id !== UI.openPanel) return
    if (change === 'facade') f.book.dispose()
    if (change === 'host') f.registration.dispose()
    if (change === 'user') Object.defineProperty(f.studio, 'currentUserId', { configurable: true, value: 'peer' })
    if (change === 'selection') f.book.getActiveSheet().getRange('B25').activate()
    if (change === 'history') f.studio.editor.history.clear(ids.unit)
    if (change === 'params') input.pivotTableId = ids.secondary
  })
  t.onTestFinished(() => before.dispose())
  await assert.rejects(f.book.executePivotTableUiCommand(UI.openPanel, input), /更改|释放|替换/)
  assert.equal(f.requests.length, 0)
  assert.equal(f.studio.getWorkbookRevision(ids.unit), initial.revision)
  assert.equal(JSON.stringify(f.studio.getWorkbookModel(ids.unit)), initial.model)
})

test('the original caller guard and released bindings remain effective through the convenience API', async t => {
  const f = fixture(t)
  let valid = true
  const input = bindWorkbookCommandGuard({ pivotTableId: ids.primary }, () => { if (!valid) throw new Error('caller is stale') })
  const before = f.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === UI.openPanel) valid = false })
  t.onTestFinished(() => before.dispose())
  await assert.rejects(f.book.executePivotTableUiCommand(UI.openPanel, input), /caller is stale/)
  assert.equal(f.requests.length, 0)
  before.dispose()
  f.registration.dispose(); f.registration.dispose()
  assert.equal(await f.book.openPivotTablePanel(ids.primary), false)
  assert.equal(await f.book.openPivotTablePanel('missing-report'), false)
})

function filterInput(f) {
  const model = f.studio.getWorkbookModel(ids.unit), report = model.pivotTables.find(item => item.id === ids.primary)
  const sheet = model.sheets.find(item => item.id === ids.host)
  const cell = pivotTableFilterCells(report).find(item => pivotTableFilterCellAvailable(item, sheet.cells[`${item.row}:${item.col}`]?.metadata, report.id))
  assert.ok(cell, 'the real report fixture must have an available filter heading or page-field value')
  return { pivotTableId: ids.primary, row: cell.row, col: cell.col, tableFieldId: cell.field.id }
}

test('the optional filter callback preserves its host receiver and receives the same guarded report request', async t => {
  const f = fixture(t, { filterHost: true }), input = filterInput(f), initial = state(f)
  assert.equal(await f.book.executePivotTableUiCommand(UI.openFilter, input), true)
  assert.equal(f.filterRequests.length, 1)
  assert.equal(f.filterRequests[0].hostId, 'report-host')
  assert.equal(f.filterRequests[0].tableFieldId, input.tableFieldId)
  assert.equal(f.filterRequests[0].source, f.studio.getWorkbookModel(ids.unit))
  assert.deepEqual(state(f), initial)
  f.registration.dispose()
  assert.equal(await f.book.executePivotTableUiCommand(UI.openFilter, input), false)
  assert.equal(f.filterRequests.length, 1)
})

test('an existing report host without a filter callback stays compatible and refuses the filter operation', async t => {
  const f = fixture(t), input = filterInput(f), initial = state(f)
  assert.equal(await f.book.executePivotTableUiCommand(UI.openFilter, input), false)
  assert.equal(f.filterRequests.length, 0)
  assert.equal(await f.book.openPivotTablePanel(ids.primary), true)
  assert.deepEqual(state(f), initial)
})

for (const change of ['facade', 'host', 'user', 'history']) test(`the optional filter callback is not called after ${change} changes in Before`, async t => {
  const f = fixture(t, { filterHost: true }), input = filterInput(f)
  const before = f.studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id !== UI.openFilter) return
    if (change === 'facade') f.book.dispose()
    else if (change === 'host') f.registration.dispose()
    else if (change === 'user') Object.defineProperty(f.studio, 'currentUserId', { configurable: true, value: 'peer' })
    else f.studio.editor.history.clear(ids.unit)
  })
  t.onTestFinished(() => before.dispose())
  await assert.rejects(f.book.executePivotTableUiCommand(UI.openFilter, input), /更改|释放|替换/)
  assert.equal(f.filterRequests.length, 0)
})

test('the Facade rejects a malformed optional filter callback while retaining the original report-host contract', t => {
  const f = fixture(t)
  assert.throws(() => f.book.bindPivotTableUiHost({ id: 'invalid-filter-host', active: () => true, focused: () => true,
    open: () => true, openFilter: false }), /宿主回调/)
})
