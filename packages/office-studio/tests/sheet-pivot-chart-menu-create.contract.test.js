// Deferred drafts: execute in the final unified validation stage.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { bindWorkbookCommandGuard, workbookCommandGuard } from '../src/api/workbook-command-guards.ts'
import { clonePivotCommandInput } from '../src/api/pivot-command-runtime.ts'
import { resolvePivotChartTarget } from '../src/api/pivot-chart-commands.ts'
import { SHEET_PIVOT_CHART_UI_COMMANDS as UI, bindSheetPivotChartUiHost } from '../src/api/sheet-pivot-chart-ui-commands.ts'
import { insertSheetPivotChartFromMenu, insertSheetPivotTableFromRangeSelector } from '../src/features/pivot/services/sheet-pivot-chart-ui.ts'
import { PIVOT_CHART_COMMANDS } from '../src/features/pivot/services/pivot-chart-api-types.ts'
import { PIVOT_TABLE_COMMANDS } from '../src/features/pivot/services/pivot-report-api-types.ts'
import { pivotChartUIIds as ids, pivotChartUIWorkbook } from './fixtures/pivot-chart-ui-fixture.js'

const copy = value => JSON.parse(JSON.stringify(value))
function fixture(t, options = {}) {
  const studio = new OfficeStudio({ workbook: pivotChartUIWorkbook({ existing: options.existing ?? false }), currentUserId: 'owner' })
  t.onTestFinished(() => studio.dispose())
  const book = FOffice.newAPI(studio).getActiveWorkbook(), commands = [], requests = [], drafts = [], panels = []
  book.setActiveSheet(ids.source); book.getActiveSheet().getRange('D3:H7').activate()
  const listener = studio.events.addEvent('CommandExecuted', event => commands.push({ id: event.id, params: copy(event.params ?? {}) }))
  t.onTestFinished(() => listener.dispose())
  const host = {
    async choosePivotTableDestination(request, draft, submit) {
      drafts.push(copy(draft)); return options.cancel ? false : submit({ ...draft, ...options.draft })
    },
    refresh() {}, activateSheet(sheetId) { book.setActiveSheet(sheetId); return true },
    viewport() { return { width: 1000, height: 700, scrollLeft: 120, scrollTop: 60, zoom: 2 } },
    newSheetName() { return '工作表' },
    openPanel(_request, input, assertCurrent) { return studio.executeCommand(UI.openPanel, bindWorkbookCommandGuard(input, assertCurrent)) },
  }
  const registration = bindSheetPivotChartUiHost(studio, ids.unit, { id: 'menu-host', active: () => true, focused: () => true,
    run(request) {
      request.assertCurrent(); requests.push(request)
      if (request.commandId === UI.openPanel) { panels.push(request); return true }
      return request.commandId === UI.insert ? insertSheetPivotChartFromMenu(studio, request, host)
        : insertSheetPivotTableFromRangeSelector(studio, request, host)
    },
  })
  t.onTestFinished(() => registration.dispose())
  const model = () => studio.getWorkbookModel(ids.unit), history = () => studio.editor.history.units[ids.unit].undo.length
  return { studio, book, model, history, commands, requests, drafts, panels, registration,
    execute(input = {}) { return book.executePivotChartUiCommand(UI.insert, input) } }
}

for (const mode of [undefined, 'chartOnly']) test(`range menu mode=${mode ?? 'default'} creates one owned chart and opens the real panel`, async t => {
  const f = fixture(t), before = copy(f.model()), revision = f.studio.getWorkbookRevision(ids.unit), history = f.history()
  assert.equal(await f.execute(mode ? { mode } : {}), true)
  const chart = f.model().charts[0]
  assert.equal(f.model().charts.length, 1); assert.equal(chart.sheetId, ids.source); assert.ok(chart.ownedPivot); assert.equal(chart.pivotTableId, undefined)
  assert.deepEqual(chart.size, { width: 468, height: 369 }); assert.deepEqual(chart.position, { x: 65, y: 14 })
  assert.equal(chart.type, 'column'); assert.equal(chart.legend.position, 'right'); assert.equal(chart.legend.visible, true)
  assert.equal(f.model().pivotTables.length, 0); assert.deepEqual(f.model().sheets.map(sheet => sheet.cells), before.sheets.map(sheet => sheet.cells))
  assert.equal(f.history(), history + 1); assert.equal(f.studio.getWorkbookRevision(ids.unit), revision + 1)
  assert.equal(f.drafts.length, 0); assert.equal(f.panels.length, 1); assert.equal(f.panels[0].pivotChartId, chart.id)
  assert.deepEqual(f.commands.filter(event => [UI.insert, UI.selectPivotTableRange, UI.openPanel, PIVOT_CHART_COMMANDS.insert].includes(event.id))
    .map(event => event.id), [PIVOT_CHART_COMMANDS.insert, UI.openPanel, UI.insert])
  const saved = copy(f.book.save()); f.book.undo(); assert.equal(f.model().charts.length, 0); f.book.redo()
  assert.deepEqual(copy(f.book.save()), saved)
  const reopened = new OfficeStudio({ workbook: saved, currentUserId: 'owner' }); t.onTestFinished(() => reopened.dispose())
  const restored = FOffice.newAPI(reopened).getActiveWorkbook().getPivotChartById(chart.id)
  assert.equal(restored.getSourceKind(), 'range'); assert.equal(restored.getInfo().ownedPivot.id, chart.ownedPivot.id)
})

test('withPivotTable defaults to a localized new sheet, publishes table then chart, and preserves both histories on reopen', async t => {
  const f = fixture(t), before = copy(f.model()), revision = f.studio.getWorkbookRevision(ids.unit), history = f.history()
  assert.equal(await f.execute({ mode: 'withPivotTable' }), true)
  assert.deepEqual(f.drafts, [{ sourceReference: "'Data'!D3:H7", positionType: 'new', positionReference: '' }])
  const model = f.model(), pivot = model.pivotTables[0], chart = model.charts[0], destination = model.sheets.find(sheet => sheet.id === pivot.anchor.subUnitId)
  assert.equal(model.pivotTables.length, 1); assert.equal(model.charts.length, 1); assert.equal(model.sheets.length, before.sheets.length + 1)
  assert.equal(destination.name, '工作表'); assert.equal(model.activeSheetId, destination.id)
  assert.equal(pivot.anchor.row, 0); assert.equal(pivot.anchor.col, 0); assert.equal(chart.sheetId, destination.id)
  assert.equal(chart.pivotTableId, pivot.id); assert.equal(chart.ownedPivot, undefined); assert.equal(f.panels[0].sheetId, destination.id)
  assert.equal(f.history(), history + 2); assert.equal(f.studio.getWorkbookRevision(ids.unit), revision + 2)
  assert.deepEqual(model.sheets.find(sheet => sheet.id === ids.source).cells, before.sheets.find(sheet => sheet.id === ids.source).cells)
  assert.deepEqual(f.commands.filter(event => [UI.selectPivotTableRange, UI.openPanel, PIVOT_TABLE_COMMANDS.addOnNewSheet, PIVOT_CHART_COMMANDS.insert].includes(event.id))
    .map(event => event.id), [PIVOT_TABLE_COMMANDS.addOnNewSheet, UI.selectPivotTableRange, PIVOT_CHART_COMMANDS.insert, UI.openPanel])
  const saved = copy(f.book.save()); f.book.undo()
  assert.equal(f.model().charts.length, 0); assert.equal(f.model().pivotTables.length, 1); assert.ok(f.model().sheets.some(sheet => sheet.id === destination.id))
  f.book.undo(); assert.equal(f.model().pivotTables.length, 0); assert.equal(f.model().sheets.length, before.sheets.length)
  f.book.redo(); f.book.redo(); assert.deepEqual(copy(f.book.save()), saved)
  const reopened = new OfficeStudio({ workbook: saved, currentUserId: 'owner' }); t.onTestFinished(() => reopened.dispose())
  const restored = FOffice.newAPI(reopened).getActiveWorkbook().getPivotChartById(chart.id)
  assert.deepEqual(restored.getPivotTableReference(), { unitId: ids.unit, subUnitId: destination.id, pivotTableId: pivot.id })
})

test('an existing destination activates its own sheet and hosts the paired chart there', async t => {
  const f = fixture(t, { draft: { positionType: 'existing', positionReference: "'Reports'!B10" } }), before = copy(f.model())
  assert.equal(await f.execute({ mode: 'withPivotTable' }), true)
  const pivot = f.model().pivotTables[0], chart = f.model().charts[0]
  assert.equal(f.model().sheets.length, before.sheets.length); assert.equal(f.model().activeSheetId, ids.host)
  assert.deepEqual(pivot.anchor, { unitId: ids.unit, subUnitId: ids.host, row: 9, col: 1 })
  assert.equal(chart.sheetId, ids.host); assert.equal(chart.pivotTableId, pivot.id); assert.equal(f.history(), 2)
})

for (const mode of ['withPivotTable', 'chartOnly']) test(`existing reports take priority over mode=${mode} without duplicating a table`, async t => {
  const f = fixture(t, { existing: true }), pivot = f.model().pivotTables.find(item => item.id === ids.primary), history = f.history()
  f.book.setActiveSheet(ids.host); f.book.getActiveSheet().getRange({ startRow: pivot.outputRange.startRow, endRow: pivot.outputRange.startRow,
    startColumn: pivot.outputRange.startCol, endColumn: pivot.outputRange.startCol }).activate()
  const count = f.model().pivotTables.length, sheetCount = f.model().sheets.length, chartCount = f.model().charts.length
  assert.equal(await f.execute({ mode }), true)
  const chart = f.model().charts.at(-1)
  assert.equal(f.model().charts.length, chartCount + 1); assert.equal(f.model().pivotTables.length, count); assert.equal(f.model().sheets.length, sheetCount)
  assert.equal(chart.pivotTableId, pivot.id); assert.equal(chart.sheetId, ids.host); assert.equal(chart.ownedPivot, undefined)
  assert.equal(f.drafts.length, 0); assert.equal(f.history(), history + 1); assert.equal(f.panels.at(-1).pivotChartId, chart.id)
})

test('canceling the selector publishes neither table nor chart and does not open the settings panel', async t => {
  const f = fixture(t, { cancel: true }), initial = copy(f.book.save()), history = f.history()
  assert.equal(await f.execute({ mode: 'withPivotTable' }), false)
  assert.deepEqual(copy(f.book.save()), initial); assert.equal(f.history(), history); assert.equal(f.panels.length, 0)
  assert.equal(f.commands.some(event => event.id === PIVOT_CHART_COMMANDS.insert || event.id === PIVOT_TABLE_COMMANDS.addOnNewSheet), false)
})

test('canceling the chart content step keeps an already accepted table and its single undo entry', async t => {
  const f = fixture(t), listener = f.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === PIVOT_CHART_COMMANDS.insert) event.cancel = true })
  t.onTestFinished(() => listener.dispose())
  assert.equal(await f.execute({ mode: 'withPivotTable' }), false)
  assert.equal(f.model().pivotTables.length, 1); assert.equal(f.model().charts.length, 0); assert.equal(f.history(), 1); assert.equal(f.panels.length, 0)
  f.book.undo(); assert.equal(f.model().pivotTables.length, 0); assert.equal(f.model().sheets.length, 3)
})

test('rejecting the panel leaves the already published chart undoable', async t => {
  const f = fixture(t), listener = f.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === UI.openPanel) event.cancel = true })
  t.onTestFinished(() => listener.dispose())
  assert.equal(await f.execute({ mode: 'chartOnly' }), false)
  assert.equal(f.model().charts.length, 1); assert.equal(f.history(), 1); assert.equal(f.panels.length, 0)
  f.book.undo(); assert.equal(f.model().charts.length, 0)
})

for (const change of ['selection', 'guard']) test(`chart content preparation rechecks the original ${change} before the first publication`, async t => {
  const f = fixture(t), before = copy(f.model()), history = f.history(); let current = true
  const listener = f.studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id !== PIVOT_CHART_COMMANDS.insert) return
    if (change === 'selection') f.book.getActiveSheet().getRange('A1').activate()
    else current = false
  })
  t.onTestFinished(() => listener.dispose())
  const input = bindWorkbookCommandGuard({ mode: 'chartOnly' }, () => { if (!current) throw new Error('stale menu caller') })
  await assert.rejects(f.execute(input), /更改|stale menu caller/)
  assert.deepEqual(f.model(), before); assert.equal(f.history(), history); assert.equal(f.panels.length, 0)
})

test('a newer edit after chart publication cannot open a stale settings request', async t => {
  const f = fixture(t), listener = f.studio.events.addEvent('CommandExecuted', event => {
    if (event.id === PIVOT_CHART_COMMANDS.insert) f.book.getActiveSheet().getRange('J30').setValue('Newer edit')
  })
  t.onTestFinished(() => listener.dispose())
  await assert.rejects(f.execute({ mode: 'chartOnly' }), /更改/)
  assert.equal(f.model().charts.length, 1); assert.equal(f.history(), 2); assert.equal(f.panels.length, 0)
  assert.equal(f.book.getActiveSheet().getRange('J30').getValue(), 'Newer edit')
})

test('pivot DTO cloning and target normalization preserve private guards without putting functions in observer data', () => {
  let current = true
  const guard = () => { if (!current) throw new Error('retired pivot UI owner') }
  const input = bindWorkbookCommandGuard({ unitId: ids.unit, subUnitId: ids.source, pivotChartId: 'new-chart',
    chart: { source: { kind: 'range', range: { startRow: 2 } } } }, guard)
  const clone = clonePivotCommandInput(input), target = resolvePivotChartTarget(input)
  assert.notEqual(clone, input); assert.notEqual(clone.chart, input.chart)
  assert.equal(workbookCommandGuard(clone), guard); assert.equal(workbookCommandGuard(target), guard); assert.equal(target.sheetId, ids.source)
  assert.deepEqual(Object.keys(clone), Object.keys(input)); assert.deepEqual(Object.getOwnPropertySymbols(clone), [])
  current = false; assert.throws(() => workbookCommandGuard(clone)(), /retired pivot UI owner/)
  assert.throws(() => clonePivotCommandInput(input), /retired pivot UI owner/)
})

for (const mode of ['chartOnly', 'withPivotTable']) test(`Before product events recheck the original guard for ${mode}`, async t => {
  const f = fixture(t), before = copy(f.model()); let current = true
  const listener = f.studio.events.addEvent(mode === 'chartOnly' ? 'BeforePivotChartChange' : 'BeforePivotTableChange', () => { current = false })
  t.onTestFinished(() => listener.dispose())
  const input = bindWorkbookCommandGuard({ mode }, () => { if (!current) throw new Error('retired product-event UI owner') })
  await assert.rejects(f.execute(input), /retired product-event UI owner/)
  assert.deepEqual(f.model(), before); assert.equal(f.history(), 0); assert.equal(f.panels.length, 0)
})

for (const placement of ['new', 'existing']) for (const change of ['selection', 'guard']) {
  test(`asynchronous ${placement} table preparation rechecks ${change} after yielding`, async t => {
    const f = fixture(t, { draft: placement === 'existing' ? { positionType: 'existing', positionReference: "'Reports'!B10" } : {} })
    const before = copy(f.model()); let current = true, scheduled = false
    const listener = f.studio.events.addEvent('BeforePivotTableChange', () => {
      if (scheduled) return
      scheduled = true
      queueMicrotask(() => { if (change === 'selection') f.book.getActiveSheet().getRange('A1').activate(); else current = false })
    })
    t.onTestFinished(() => listener.dispose())
    const input = bindWorkbookCommandGuard({ mode: 'withPivotTable' }, () => { if (!current) throw new Error('retired async UI owner') })
    await assert.rejects(f.execute(input), /更改|retired async UI owner/)
    assert.equal(scheduled, true); assert.deepEqual(f.model(), before); assert.equal(f.history(), 0); assert.equal(f.panels.length, 0)
  })
}
