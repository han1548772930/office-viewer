// Deferred drafts: execute in the final unified validation stage.
import assert from 'node:assert/strict'
import { test, vi } from 'vitest'
import { effectScope, nextTick, shallowRef } from 'vue'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { SHEET_PIVOT_CHART_UI_COMMANDS as UI } from '../src/api/sheet-pivot-chart-ui-commands.ts'
import { useSheetPivotChartUi } from '../src/components/spreadsheet/use-sheet-pivot-chart-ui.ts'
import { PIVOT_CHART_COMMANDS } from '../src/features/pivot/services/pivot-chart-api-types.ts'
import { createSheetPivotTableInsertDraft } from '../src/features/pivot/services/sheet-pivot-chart-ui.ts'
import { pivotChartUIIds as ids, pivotChartUIWorkbook } from './fixtures/pivot-chart-ui-fixture.js'

function fixture(t, options = {}) {
  const studio = new OfficeStudio({ workbook: pivotChartUIWorkbook({ existing: options.existing ?? false }), currentUserId: 'owner' })
  const book = FOffice.newAPI(studio).getActiveWorkbook()
  book.setActiveSheet(ids.source); book.getActiveSheet().getRange('D3:H7').activate()
  const slot = shallowRef(studio), active = shallowRef(true), displayed = shallowRef(), owner = shallowRef({ isConnected: true,
    ownerDocument: { activeElement: null }, contains: () => false }), panels = []
  let focused = 0, refreshed = 0, previewsClosed = 0
  const scope = effectScope(), ui = scope.run(() => useSheetPivotChartUi({
    studio: () => slot.value, unitId: () => ids.unit, sheetId: () => displayed.value ?? slot.value?.getWorkbookModel(ids.unit)?.activeSheetId ?? '',
    active: () => active.value, root: () => owner.value, hostId: 'mounted-pivot-host', blocked: () => false,
    refresh() { refreshed++ }, activateSheet(sheetId) { book.setActiveSheet(sheetId); return true },
    viewport() { return { width: 1000, height: 700, scrollLeft: 0, scrollTop: 0, zoom: 1 } }, newSheetName: () => '工作表',
    focus() { focused++ }, openSettings(request) { request.assertCurrent(); panels.push(request); return true },
    ...(options.picking ? { rangePreview() {
      let alive = true
      return { sheetId: () => displayed.value ?? slot.value?.getWorkbookModel(ids.unit)?.activeSheetId ?? '',
        display(sheetId) { if (!alive) return false; displayed.value = sheetId; return true },
        close() { if (alive) { alive = false; previewsClosed++; displayed.value = undefined } } }
    } } : {}),
  }))
  t.onTestFinished(() => { scope.stop(); studio.dispose() })
  return { studio, book, ui, scope, slot, active, displayed, owner, panels, focused: () => focused, refreshed: () => refreshed, previewsClosed: () => previewsClosed,
    execute(mode = 'withPivotTable') { return ui.execute(UI.insert, { mode }) } }
}
async function session(f) {
  await vi.waitFor(() => { assert.equal(f.ui.open.value, true); assert.ok(f.ui.dialog.value) })
  return f.ui.dialog.value
}
const copy = value => JSON.parse(JSON.stringify(value))

test('successful paired publication preserves the mounted host across both model replacements and opens one side panel', async t => {
  const f = fixture(t), source = f.studio.getWorkbookModel(ids.unit), history = f.studio.editor.history.units[ids.unit]
  const pending = f.execute(), request = await session(f)
  assert.deepEqual(request.draft, { sourceReference: "'Data'!D3:H7", positionType: 'new', positionReference: '' })
  assert.equal(await f.ui.confirm(request.id, request.draft), true); assert.equal(await pending, true)
  assert.equal(f.studio.editor.history.units[ids.unit], history); assert.notEqual(f.studio.getWorkbookModel(ids.unit), source)
  assert.equal(f.studio.getWorkbookModel(ids.unit).pivotTables.length, 1); assert.equal(f.studio.getWorkbookModel(ids.unit).charts.length, 1)
  assert.equal(history.undo.length, 2); assert.equal(f.panels.length, 1); assert.equal(f.ui.running.value, undefined)
  assert.equal(f.ui.open.value, false); assert.equal(f.refreshed(), 2)
})

test('the canonical pivot-table entry creates one real report while all chart insertion commands are locked', async t => {
  const f = fixture(t), history = f.studio.editor.history.units[ids.unit]
  const lock = f.studio.acquireCommandLock([UI.insert, UI.openPanel, PIVOT_CHART_COMMANDS.insert],
    { id: 'chart-insertion-locked', message: 'Chart insertion is locked' }, { unitId: ids.unit })
  t.onTestFinished(() => lock.dispose())
  assert.equal(f.ui.canInsert.value, false); assert.equal(f.ui.withPivotTableAvailable.value, false)
  assert.equal(f.ui.canInsertPivotTable.value, true)
  const pending = f.ui.execute(UI.selectPivotTableRange, {}), request = await session(f)
  assert.equal(request.request.commandId, UI.selectPivotTableRange)
  assert.equal(await f.ui.confirm(request.id, request.draft), true)
  const result = await pending, model = f.studio.getWorkbookModel(ids.unit)
  assert.equal(model.pivotTables.length, 1); assert.equal(model.charts.length, 0)
  assert.deepEqual(result, { unitId: ids.unit, subUnitId: model.pivotTables[0].anchor.subUnitId, pivotTableId: model.pivotTables[0].id })
  assert.equal(history.undo.length, 1); assert.equal(f.panels.length, 0)
  f.ui.closed(request.id); assert.equal(f.focused(), 1)
})

test('an explicit context source keeps the previous workbook selection and expands only the single clicked cell', async t => {
  const f = fixture(t)
  f.book.getActiveSheet().getRange('J10').activate()
  const selection = copy(f.studio.getSelectionState(ids.unit, ids.source)), model = copy(f.book.save())
  const pending = f.ui.execute(UI.selectPivotTableRange, { sheetId: ids.source,
    sourceRange: { startRow: 2, endRow: 2, startCol: 3, endCol: 3 } })
  const request = await session(f)
  assert.equal(request.draft.sourceReference, "'Data'!D3:H7")
  assert.deepEqual(copy(f.studio.getSelectionState(ids.unit, ids.source)), selection)
  f.ui.cancel(request.id, request.draft); assert.equal(await pending, false); f.ui.closed(request.id)
  assert.deepEqual(copy(f.book.save()), model)
})

test('a merged primary is one source cell and expands using the existing range engine', () => {
  const source = pivotChartUIWorkbook({ existing: false }), sheet = source.sheets.find(item => item.id === ids.source)
  sheet.mergedRanges = [{ startRow: 2, endRow: 2, startCol: 3, endCol: 4 }]
  const sourceRangeInfo = { unitId: ids.unit, subUnitId: ids.source, sheetName: 'Data',
    range: { startRow: 2, endRow: 2, startColumn: 3, endColumn: 4 } }
  assert.equal(createSheetPivotTableInsertDraft({ source, sourceRangeInfo }).sourceReference, "'Data'!D3:H7")
  sheet.rangeProtectionRules = [{ id: 'private', permissionId: 'private', unitType: 'range', ranges: [
    { startRow: 3, endRow: 6, startCol: 6, endCol: 7 },
  ], ownerUserId: 'author', allowedUserIds: [], editState: 'onlyMe', viewState: 'noOneElseCanView' }]
  assert.equal(createSheetPivotTableInsertDraft({ source, sourceRangeInfo, userId: 'reader' }).sourceReference, "'Data'!D3:E3")
})

test('a canonical range-selector lock disables table creation and paired creation while chart-only remains available', t => {
  const f = fixture(t), lock = f.studio.acquireCommandLock([UI.selectPivotTableRange],
    { id: 'pivot-selector-locked', message: 'Pivot selector is locked' }, { unitId: ids.unit })
  t.onTestFinished(() => lock.dispose())
  assert.equal(f.ui.canInsertPivotTable.value, false); assert.equal(f.ui.withPivotTableAvailable.value, false)
  assert.equal(f.ui.canInsert.value, true)
})

test('a newer content revision prevents the successful table dialog from restoring stale Canvas focus', async t => {
  const f = fixture(t), pending = f.ui.execute(UI.selectPivotTableRange, {}), request = await session(f)
  assert.equal(await f.ui.confirm(request.id, request.draft), true); assert.ok(await pending)
  f.book.getActiveSheet().getRange('J30').setValue('Newer content after creation')
  f.ui.closed(request.id); assert.equal(f.focused(), 0)
})

test('cancel retains an uncommitted destination only for the same source, user and content generation', async t => {
  const f = fixture(t), initial = copy(f.book.save()), pending = f.execute(), request = await session(f)
  const draft = { ...request.draft, positionType: 'existing', positionReference: "'Reports'!B10" }
  f.ui.cancel(request.id, draft); assert.equal(await pending, false); f.ui.closed(request.id)
  assert.equal(f.focused(), 1); assert.deepEqual(copy(f.book.save()), initial)
  const reopened = f.execute(), second = await session(f)
  assert.deepEqual(second.draft, draft); assert.notEqual(second.id, request.id)
  f.ui.cancel(second.id, second.draft); assert.equal(await reopened, false); f.ui.closed(second.id)
  f.book.getActiveSheet().getRange('D3:G7').activate()
  const different = f.execute(), third = await session(f)
  assert.deepEqual(third.draft, { sourceReference: "'Data'!D3:G7", positionType: 'new', positionReference: '' })
  f.ui.cancel(third.id); assert.equal(await different, false)
})

test('invalid existing placement keeps the visible draft and allows a corrected single confirmation', async t => {
  const f = fixture(t), pending = f.execute(), request = await session(f)
  const invalid = { ...request.draft, positionType: 'existing', positionReference: "'Data'!D3" }
  assert.equal(await f.ui.confirm(request.id, invalid), false); assert.equal(f.ui.open.value, true)
  assert.match(f.ui.error.value, /重叠/); assert.deepEqual(f.ui.dialog.value.draft, invalid)
  assert.equal(f.studio.editor.history.units[ids.unit].undo.length, 0)
  assert.equal(await f.ui.confirm(request.id, { ...invalid, positionReference: "'Reports'!B10" }), true)
  assert.equal(await pending, true); assert.equal(f.studio.editor.history.units[ids.unit].undo.length, 2)
})

for (const change of ['source', 'history', 'sheet', 'inactive', 'unmounted', 'disposed-scope']) {
  test(`range-selector ${change} invalidates the pending request without publishing content`, async t => {
    const f = fixture(t), pending = f.execute(), request = await session(f)
    if (change === 'source') f.book.getActiveSheet().getRange('J30').setValue('New source generation')
    if (change === 'history') f.studio.editor.history.clear(ids.unit)
    if (change === 'sheet') f.book.setActiveSheet(ids.other)
    if (change === 'inactive') f.active.value = false
    if (change === 'unmounted') f.owner.value = { ...f.owner.value, isConnected: false }
    if (change === 'disposed-scope') f.scope.stop()
    await nextTick(); assert.equal(await pending, false)
    assert.equal(await f.ui.confirm(request.id, request.draft), false)
    const model = f.studio.getWorkbookModel(ids.unit)
    assert.equal(model.pivotTables.length, 0); assert.equal(model.charts.length, 0); assert.equal(f.panels.length, 0)
  })
}

test('a second confirmation while the first content command is pending cannot duplicate either publication', async t => {
  const f = fixture(t), pending = f.execute(), request = await session(f); let release, start
  const gate = new Promise(resolve => { release = resolve }), started = new Promise(resolve => { start = resolve })
  const execute = f.studio.executeCommand
  f.studio.executeCommand = async function (id, ...args) {
    if (id === 'sheet.command.add-pivot-table-on-new-sheet') { start(); await gate }
    return execute.call(this, id, ...args)
  }
  t.onTestFinished(() => { release(); f.studio.executeCommand = execute })
  const first = f.ui.confirm(request.id, request.draft); await started
  assert.equal(f.ui.publishing.value, true); assert.equal(await f.ui.confirm(request.id, request.draft), false)
  f.ui.cancel(request.id); assert.equal(f.ui.open.value, true)
  release(); assert.equal(await first, true); assert.equal(await pending, true)
  assert.equal(f.studio.getWorkbookModel(ids.unit).pivotTables.length, 1); assert.equal(f.studio.getWorkbookModel(ids.unit).charts.length, 1)
  assert.equal(f.studio.editor.history.units[ids.unit].undo.length, 2)
})

test('a concurrently requested old chart panel is refused while the menu owns a pending chart insertion', async t => {
  const f = fixture(t, { existing: true }), pivot = f.studio.getWorkbookModel(ids.unit).pivotTables.find(value => value.id === ids.primary)
  f.book.setActiveSheet(ids.host); f.book.getActiveSheet().getRange({ startRow: pivot.outputRange.startRow, endRow: pivot.outputRange.startRow,
    startColumn: pivot.outputRange.startCol, endColumn: pivot.outputRange.startCol }).activate()
  let release, start
  const gate = new Promise(resolve => { release = resolve }), started = new Promise(resolve => { start = resolve }), execute = f.studio.executeCommand
  f.studio.executeCommand = async function (id, ...args) {
    if (id === PIVOT_CHART_COMMANDS.insert) { start(); await gate }
    return execute.call(this, id, ...args)
  }
  t.onTestFinished(() => { release(); f.studio.executeCommand = execute })
  const pending = f.execute('chartOnly'); await started
  assert.equal(await f.studio.executeCommand(UI.openPanel, { unitId: ids.unit, subUnitId: ids.host, pivotChartId: ids.linked }), false)
  assert.equal(f.panels.length, 0); release(); assert.equal(await pending, true)
  assert.equal(f.panels.length, 1); assert.notEqual(f.panels[0].pivotChartId, ids.linked)
})

test('explicit foreign workbook and host input cannot use the mounted view', async t => {
  const f = fixture(t)
  assert.equal(await f.ui.execute(UI.insert, { mode: 'chartOnly', unitId: 'foreign' }), false)
  assert.equal(await f.ui.execute(UI.insert, { mode: 'chartOnly', hostId: 'foreign' }), false)
  assert.equal(f.studio.getWorkbookModel(ids.unit).charts.length, 0)
})

test('cross-sheet range picking preserves authoritative selection, navigation and content until real paired creation', async t => {
  const f = fixture(t, { picking: true }), source = f.studio.getWorkbookModel(ids.unit), revision = f.studio.getWorkbookRevision(ids.unit),
    navigation = f.studio.workbenchNavigationGeneration, selection = copy(f.studio.getSelectionState(ids.unit, ids.source)),
    history = f.studio.editor.history.units[ids.unit]
  const pending = f.execute(), request = await session(f)
  assert.equal(f.ui.beginPick(request.id, 'sourceReference', request.draft), true)
  assert.deepEqual(f.ui.rangeCanvas.value.guides[0].range, { startRow: 2, endRow: 6, startColumn: 3, endColumn: 7 })
  assert.equal(f.ui.pickRange(f.ui.rangeCanvas.value.owner, { startRow: 2, endRow: 6, startColumn: 3, endColumn: 7 }), true)
  const destination = { ...request.draft, positionType: 'existing', positionReference: '' }
  assert.equal(f.ui.beginPick(request.id, 'positionReference', destination), true)
  assert.equal(f.ui.displayPickSheet(ids.host), true); assert.equal(f.displayed.value, ids.host)
  assert.equal(f.ui.pickRange(f.ui.rangeCanvas.value.owner, { startRow: 9, endRow: 9, startColumn: 1, endColumn: 1 }), true)
  assert.equal(f.ui.picked.value.reference, "'Reports'!B10"); assert.equal(request.draft.positionReference, "'Reports'!B10")
  assert.equal(f.studio.getWorkbookModel(ids.unit), source); assert.equal(source.activeSheetId, ids.source)
  assert.equal(f.studio.getWorkbookRevision(ids.unit), revision); assert.equal(f.studio.workbenchNavigationGeneration, navigation)
  assert.deepEqual(copy(f.studio.getSelectionState(ids.unit, ids.source)), selection); assert.equal(history.undo.length, 0)
  assert.equal(await f.ui.confirm(request.id, request.draft), true); assert.equal(await pending, true)
  assert.equal(f.ui.picking.value, undefined); assert.equal(f.displayed.value, undefined); assert.equal(f.previewsClosed(), 2)
  const model = f.studio.getWorkbookModel(ids.unit)
  assert.equal(model.pivotTables[0].anchor.subUnitId, ids.host); assert.equal(model.pivotTables[0].anchor.row, 9)
  assert.equal(model.pivotTables[0].anchor.col, 1); assert.equal(model.charts[0].sheetId, ids.host)
  assert.equal(history.undo.length, 2); assert.equal(f.panels.length, 1)
})

test('canceling a range preview restores the host and retains only the current dialog draft', async t => {
  const f = fixture(t, { picking: true }), initial = copy(f.book.save()), navigation = f.studio.workbenchNavigationGeneration,
    selection = copy(f.studio.getSelectionState(ids.unit, ids.source)), pending = f.execute(), request = await session(f)
  const draft = { ...request.draft, positionType: 'existing', positionReference: "'Reports'!B10" }
  assert.equal(f.ui.beginPick(request.id, 'positionReference', draft), true); assert.equal(f.displayed.value, ids.host)
  const oldOwner = f.ui.rangeCanvas.value.owner
  f.ui.stopPick(request.id)
  assert.equal(f.displayed.value, undefined); assert.equal(f.ui.rangeCanvas.value, undefined)
  assert.equal(f.ui.pickRange(oldOwner, { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }), false)
  assert.equal(f.ui.open.value, true); assert.equal(f.studio.workbenchNavigationGeneration, navigation)
  assert.deepEqual(copy(f.studio.getSelectionState(ids.unit, ids.source)), selection)
  f.ui.cancel(request.id, request.draft); assert.equal(await pending, false); f.ui.closed(request.id)
  assert.equal(f.focused(), 1); assert.deepEqual(copy(f.book.save()), initial)
  const reopened = f.execute(), second = await session(f)
  assert.deepEqual(second.draft, draft); f.ui.cancel(second.id); assert.equal(await reopened, false)
})

test('an owner change during preview release closes and resolves confirmation without publishing content', async t => {
  const f = fixture(t, { picking: true }), pending = f.execute(), request = await session(f)
  assert.equal(f.ui.beginPick(request.id, 'sourceReference', request.draft), true)
  const preview = f.ui.picking.value.preview, close = preview.close
  preview.close = () => {
    close()
    Object.defineProperty(f.studio, 'currentUserId', { configurable: true, value: 'peer' })
  }
  assert.equal(await f.ui.confirm(request.id, request.draft), false)
  assert.equal(await pending, false); assert.equal(f.ui.open.value, false)
  assert.equal(f.previewsClosed(), 1); assert.equal(f.ui.picking.value, undefined)
  assert.equal(f.studio.getWorkbookModel(ids.unit).pivotTables.length, 0)
  assert.equal(f.studio.getWorkbookModel(ids.unit).charts.length, 0)
  assert.equal(f.studio.editor.history.units[ids.unit].undo.length, 0)
})

for (const change of ['selection', 'navigation', 'content', 'user', 'history', 'unmounted', 'scope']) {
  test(`range preview preserves the strict canonical ${change} guard`, async t => {
    const f = fixture(t, { picking: true }), pending = f.execute(), request = await session(f)
    assert.equal(f.ui.beginPick(request.id, 'positionReference', { ...request.draft, positionType: 'existing', positionReference: "'Reports'!B10" }), true)
    const oldOwner = f.ui.rangeCanvas.value.owner
    if (change === 'selection') f.book.getActiveSheet().getRange('D3:G7').activate()
    if (change === 'navigation') f.book.setActiveSheet(ids.other)
    if (change === 'content') f.book.getActiveSheet().getRange('J30').setValue('Changed while picking')
    if (change === 'user') {
      Object.defineProperty(f.studio, 'currentUserId', { configurable: true, value: 'peer' })
      assert.equal(await f.ui.confirm(request.id, request.draft), false)
    }
    if (change === 'history') f.studio.editor.history.clear(ids.unit)
    if (change === 'unmounted') f.owner.value = { ...f.owner.value, isConnected: false }
    if (change === 'scope') f.scope.stop()
    await nextTick(); assert.equal(await pending, false); assert.equal(f.ui.picking.value, undefined)
    assert.equal(f.previewsClosed(), 1); assert.equal(f.displayed.value, undefined)
    assert.equal(f.ui.pickRange(oldOwner, { startRow: 9, endRow: 9, startColumn: 1, endColumn: 1 }), false)
    assert.equal(f.studio.getWorkbookModel(ids.unit).pivotTables.length, 0); assert.equal(f.studio.getWorkbookModel(ids.unit).charts.length, 0)
  })
}

test('range picking rejects foreign sessions, hidden sheets and unavailable destination references', async t => {
  const f = fixture(t, { picking: true }), pending = f.execute(), request = await session(f)
  assert.equal(f.ui.beginPick(request.id + 1, 'sourceReference', request.draft), false)
  assert.equal(f.ui.beginPick(request.id, 'positionReference', request.draft), false)
  assert.equal(f.ui.beginPick(request.id, 'sourceReference', request.draft), true)
  assert.equal(f.ui.displayPickSheet('foreign-sheet'), false)
  assert.equal(f.ui.pickRange('foreign-owner', { startRow: 2, endRow: 6, startColumn: 3, endColumn: 7 }), false)
  assert.equal(f.ui.pickRange(f.ui.rangeCanvas.value.owner, { startRow: -1, endRow: 6, startColumn: 3, endColumn: 7 }), false)
  assert.equal(f.ui.open.value, true); f.ui.cancel(request.id); assert.equal(await pending, false)
})

test('nested selector owns a separate draft and rejects old drags after returning to the same tab', async t => {
  const f = fixture(t, { picking: true }), pending = f.execute(), request = await session(f)
  const draft = { ...request.draft, positionType: 'existing', positionReference: '' }
  assert.ok(f.ui.openRangeDialog(request.id, 'positionReference', draft))
  const dialog = f.ui.rangeDialog.value, old = f.ui.rangeCanvas.value
  assert.ok(f.ui.displayPickSheet(ids.host))
  f.ui.updateRangeDialog(dialog.id, 'B10')
  assert.ok(f.ui.displayPickSheet(ids.source))
  assert.equal(dialog.text, "'Reports'!B10")
  const point = { startRow: 2, endRow: 2, startColumn: 3, endColumn: 3 }
  assert.equal(old.canSelect(point), false)
  old.onPreview(point)
  assert.equal(dialog.text, "'Reports'!B10")
  assert.equal(request.draft.positionReference, '')
  assert.equal(await f.ui.confirm(request.id, draft), false)
  assert.ok(f.ui.finishRangeDialog(dialog.id))
  assert.equal(request.draft.positionReference, '')
  assert.ok(f.ui.openRangeDialog(request.id, 'positionReference', draft))
  const next = f.ui.rangeDialog.value
  assert.equal(f.ui.finishRangeDialog(dialog.id, true), false)
  next.composing = true
  assert.equal(f.ui.displayPickSheet(ids.host), false)
  assert.equal(f.ui.finishRangeDialog(next.id, true), false)
  next.composing = false
  assert.ok(f.ui.displayPickSheet(ids.host))
  f.ui.updateRangeDialog(next.id, 'B10,C11')
  assert.equal(f.ui.finishRangeDialog(next.id, true), false)
  assert.ok(next.error)
  f.ui.updateRangeDialog(next.id, 'B10')
  assert.ok(f.ui.finishRangeDialog(next.id, true))
  assert.equal(request.draft.positionReference, "'Reports'!B10")
  assert.equal(f.studio.editor.history.units[ids.unit].undo.length, 0)
  assert.ok(await f.ui.confirm(request.id, request.draft)); assert.ok(await pending)
  assert.equal(f.studio.editor.history.units[ids.unit].undo.length, 2)
})

test('replaced picker callbacks and pre-IME drag cannot edit or dismiss the next range', async t => {
  const f = fixture(t, { picking: true }), pending = f.execute(), request = await session(f)
  assert.ok(f.ui.openRangeDialog(request.id, 'sourceReference', request.draft))
  const previous = f.ui.rangeBindings.value
  previous.cancel()
  assert.ok(f.ui.openRangeDialog(request.id, 'sourceReference', request.draft))
  const active = f.ui.rangeBindings.value, drag = f.ui.rangeCanvas.value, draft = f.ui.rangeDialog.value
  previous.composition(true); previous.change('A1:B3'); previous.confirm(); previous.cancel()
  assert.equal(f.ui.rangeDialog.value, draft); assert.equal(draft.composing, false); assert.equal(draft.text, request.draft.sourceReference)
  active.composition(true); active.composition(false)
  drag.onPreview({ startRow: 2, endRow: 6, startColumn: 3, endColumn: 6 })
  assert.equal(draft.text, request.draft.sourceReference)
  f.ui.cancel(request.id); assert.equal(f.ui.open.value, true)
  active.cancel(); f.ui.cancel(request.id); assert.equal(await pending, false)
})
