import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankSheet, createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { recalculateWorkbookFormulas } from '../src/features/formula/formula-engine.ts'
import { capturePivotTablePanelOwner } from '../src/features/pivot/services/pivot-table-panel-host.ts'
import { preparePivotTablePanelDependencies } from '../src/features/pivot/services/pivot-table-panel-dependencies.ts'
import { CONFIGURE_PIVOT_COMMAND, createPivotPanelDraft, preparePivotPanelInput } from '../src/features/pivot/services/pivot-panel-state.ts'
import { PIVOT_CHART_COMMANDS } from '../src/features/pivot/services/pivot-chart-api-types.ts'

// Detached model and parent-history drafts; real native Worker coverage is separate.
// None of these tests or build/type/browser/Office checks have run.
function setup({ formulas = false, cycle = false } = {}) {
  const model = createBlankWorkbook(), data = createBlankSheet('Data'), report = createBlankSheet('Report')
  model.id = 'panel-host-unit'; data.id = 'panel-data'; report.id = 'panel-report'; model.sheets = [data, report]; model.activeSheetId = report.id
  for (const sheet of model.sheets) { sheet.rowCount = 300; sheet.columnCount = 60 }
  ;[['Region', 'Amount'], ['East', 10], ['West', 20]].forEach((row, r) => row.forEach((value, c) => { data.cells[`${r}:${c}`] = createCell(r, c, value) }))
  if (formulas) {
    data.cells['0:4'] = createCell(0, 4, 10); data.cells['1:1'] = { ...createCell(1, 1, 0), formula: '=E1' }
    report.cells['0:3'] = { ...createCell(0, 3, 0), formula: '=SUM(B2:B3)' }
  }
  if (cycle) data.cells['1:1'] = { ...createCell(1, 1, 1), formula: '=Report!B2+1' }
  let view = toExcelWorkbookView(model), revision = 0, userId = 'local-user', navigationKey = 'same-selected-cell', pause
  const undo = [], redo = [], stages = [], preparations = []
  const compute = { memoryBudgetBytes: 128 * 1024 * 1024, submit() { throw new Error('Small test must stay on the bounded canonical planner') } }
  const standalone = {
    read: () => ({ view, unitId: model.id, sheetId: report.id, userId, region: 'en-US', revision, navigationKey, active: true }),
    prepare: async (candidate, before, task) => {
      if (pause) await pause.promise
      task.assertCurrent(); stages.push('prepare')
      preparations.push({ baseRevision: task.baseRevision, chartAuthoring: structuredClone(task.chartAuthoring),
        chartIds: candidate.charts?.map(chart => chart.id) ?? [] })
      return preparePivotTablePanelDependencies(candidate, before, compute, { documentId: model.id, modelRevision: task.baseRevision ?? revision,
        userId, signal: task.signal, assertCurrent: task.assertCurrent, remainingTimeoutMs: task.remainingTimeoutMs,
        recalculate: async (workbook, previous) => { stages.push('formulas'); return recalculateWorkbookFormulas(workbook, previous).workbook } })
    },
    publish: (candidate, owner) => {
      owner.current(); const next = toExcelWorkbookView(candidate); owner.accept(next)
      const before = structuredClone(view); view = next; revision += 2
      undo.push({ before, after: structuredClone(next) }); redo.length = 0
      return owner.sameTarget()
    },
    history: () => ({ canUndo: Boolean(undo.length), canRedo: Boolean(redo.length) }),
    navigateHistory: async direction => {
      const entry = (direction === 'undo' ? undo : redo).pop()
      if (!entry) return
      ;(direction === 'undo' ? redo : undo).push(entry)
      view = structuredClone(direction === 'undo' ? entry.before : entry.after); revision++
    },
  }
  const context = { studio: () => undefined, workbookId: () => view.id, sheetId: () => report.id, active: () => true, standalone: () => standalone }
  const capture = () => capturePivotTablePanelOwner(context)
  const configuration = (owner, pivotId = 'panel-pivot', update = false) => {
    const workbook = owner.getWorkbook(), draft = createPivotPanelDraft(workbook, report.id, 'A1:B3', update ? pivotId : '')
    draft.sourceSheetId = data.id; draft.sourceRange = 'A1:B3'; draft.targetSheetId = report.id; draft.targetAddress = 'A1'
    if (!update) draft.fields = [{ fieldId: 'row', sourceColumn: 0, fieldName: 'Region', area: 'row', aggregation: 'sum' },
      { fieldId: 'amount', sourceColumn: 1, fieldName: 'Amount', area: 'value', aggregation: 'sum' }]
    return { id: CONFIGURE_PIVOT_COMMAND, input: { ...preparePivotPanelInput(workbook, draft, pivotId), ...owner.context(), hostSheetId: report.id } }
  }
  return { capture, configuration, state: () => ({ view: structuredClone(view), undo: undo.length, redo: redo.length, stages: [...stages],
    preparations: structuredClone(preparations) }),
    replace: () => { view = structuredClone(view); revision++ }, changeUser: () => { userId = 'another-user' }, navigate: () => { navigationKey = 'different-selection' },
    hold: () => { let resolve; const promise = new Promise(done => { resolve = done }); pause = { promise, resolve }; return () => { pause.resolve(); pause = undefined } } }
}

test('standalone configuration publishes generated cells and one complete parent history record', async () => {
  const fixture = setup(), owner = fixture.capture(), before = fixture.state().view
  assert.equal(await owner.execute(fixture.configuration(owner)), true)
  const state = fixture.state(); assert.equal(state.undo, 1); assert.equal(state.view.pivotTables.length, 1)
  assert.ok(state.view.pivotTables[0].generatedCellKeys.length > 0)
  assert.equal(state.view.sheets[1].cells.B2.rawValue, 10); assert.equal(state.view.sheets[1].cells.B3.rawValue, 20)
  assert.equal(owner.current(), false); assert.equal(owner.current(true), true)
  await fixture.capture().navigateHistory('undo'); assert.deepEqual(fixture.state().view, before)
  await fixture.capture().navigateHistory('redo'); assert.deepEqual(fixture.state().view, state.view)
})

test('formula source and formula dependents settle around the pivot before the single parent commit', async () => {
  const fixture = setup({ formulas: true }), owner = fixture.capture(), before = fixture.state().view
  assert.equal(await owner.execute(fixture.configuration(owner)), true)
  const state = fixture.state(); assert.equal(state.undo, 1); assert.deepEqual(state.stages, ['prepare', 'formulas', 'formulas'])
  assert.equal(state.view.sheets[0].cells.B2.rawValue, 10); assert.equal(state.view.sheets[1].cells.D1.rawValue, 30)
  await fixture.capture().navigateHistory('undo'); assert.deepEqual(fixture.state().view, before)
  await fixture.capture().navigateHistory('redo'); assert.equal(fixture.state().view.sheets[1].cells.D1.rawValue, 30)
})

test('unconverged formula/report cycle rejects the whole candidate and creates no parent history', async () => {
  const fixture = setup({ cycle: true }), owner = fixture.capture(), before = fixture.state().view
  await assert.rejects(() => owner.execute(fixture.configuration(owner)), error => error.code === 'COMPUTE_INVALID_INPUT')
  assert.deepEqual(fixture.state().view, before); assert.equal(fixture.state().undo, 0)
})

test.each(['replace', 'changeUser', 'navigate'])('%s during dependency preparation cannot publish into a reused target', async action => {
  const fixture = setup(), owner = fixture.capture(), command = fixture.configuration(owner), release = fixture.hold()
  const promise = owner.execute(command); fixture[action](); release()
  await assert.rejects(() => promise, error => error.code === 'COMPUTE_STALE_RESULT')
  assert.equal(fixture.state().view.pivotTables?.length ?? 0, 0); assert.equal(fixture.state().undo, 0)
})

test('caller cancellation during preparation keeps the parent unchanged and a fresh command remains usable', async () => {
  const fixture = setup(), owner = fixture.capture(), before = fixture.state().view, release = fixture.hold(), controller = new AbortController()
  const command = fixture.configuration(owner); command.input.signal = controller.signal
  const promise = owner.execute(command); controller.abort(); release()
  await assert.rejects(() => promise, error => error.code === 'COMPUTE_CANCELLED')
  assert.deepEqual(fixture.state().view, before); assert.equal(fixture.state().undo, 0)
  const next = fixture.capture(); assert.equal(await next.execute(fixture.configuration(next)), true); assert.equal(fixture.state().undo, 1)
})

test('no-op configuration does not prepare dependencies or add a history record', async () => {
  const fixture = setup(), first = fixture.capture(); await first.execute(fixture.configuration(first))
  const before = fixture.state(), owner = fixture.capture()
  assert.equal(await owner.execute(fixture.configuration(owner, 'panel-pivot', true)), false)
  assert.deepEqual(fixture.state(), before)
})

test('the panel creates a real linked chart resource with the current pivot source and parent undo', async () => {
  const fixture = setup(), first = fixture.capture(); await first.execute(fixture.configuration(first))
  const before = fixture.state().view, owner = fixture.capture()
  assert.equal(await owner.execute({ id: PIVOT_CHART_COMMANDS.insert, input: { ...owner.context(), unitId: owner.unitId,
    hostSheetId: owner.sheetId, sheetId: owner.sheetId, pivotChartId: 'panel-chart', chart: { type: 'bar',
      source: { kind: 'pivotTable', pivotTableRef: { unitId: owner.unitId, subUnitId: owner.sheetId, pivotTableId: 'panel-pivot' } },
      position: { x: 20, y: 40 }, size: { width: 480, height: 300 } } } }), true)
  const state = fixture.state(); assert.equal(state.undo, 2); assert.equal(state.view.charts[0].pivotTableId, 'panel-pivot')
  assert.deepEqual(state.view.charts[0].source.range, state.view.pivotTables[0].outputRange)
  assert.deepEqual(state.preparations.at(-1), { baseRevision: 2,
    chartAuthoring: { chartId: 'panel-chart', authoring: { initializeDefaults: true } }, chartIds: ['panel-chart'] })
  await fixture.capture().navigateHistory('undo'); assert.deepEqual(fixture.state().view, before)
})

function linkedChartCommand(owner, id = 'panel-chart') {
  return { id: PIVOT_CHART_COMMANDS.insert, input: { ...owner.context(), unitId: owner.unitId,
    hostSheetId: owner.sheetId, sheetId: owner.sheetId, pivotChartId: id, chart: { type: 'column',
      source: { kind: 'pivotTable', pivotTableRef: { unitId: owner.unitId, subUnitId: owner.sheetId, pivotTableId: 'panel-pivot' } },
      position: { x: 300, y: 40 }, size: { width: 240, height: 160 } } } }
}

test('paired standalone insert forwards one authoring plan with the same base revision and commits report/chart together', async () => {
  const fixture = setup(), owner = fixture.capture(), before = fixture.state().view
  assert.equal(await owner.execute({ id: PIVOT_CHART_COMMANDS.insert, input: { ...owner.context(), unitId: owner.unitId,
    hostSheetId: owner.sheetId, sheetId: owner.sheetId, pivotChartId: 'paired-chart', chart: { type: 'column',
      source: { kind: 'range', sourceRangeInfo: { unitId: owner.unitId, subUnitId: 'panel-data', sheetName: 'Data',
        range: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 1 } } },
      initialFieldsConfig: { fields: [
        { id: 'row', sourceColumn: 0, name: 'Region', area: 'row', position: 0 },
        { id: 'amount', sourceColumn: 1, name: 'Amount', area: 'value', position: 0, aggregation: 'sum' },
      ], options: { showRowGrandTotal: false, showColGrandTotal: false, showRowSubtotals: false, showColSubtotals: false } },
      position: { x: 300, y: 40 }, size: { width: 240, height: 160 } },
    options: { pivotTable: { pivotTableId: 'paired-report', anchor: { unitId: owner.unitId, subUnitId: owner.sheetId, row: 8, col: 1 } } } } }), true)
  const state = fixture.state()
  assert.equal(state.undo, 1)
  assert.equal(state.view.pivotTables[0].id, 'paired-report')
  assert.equal(state.view.charts[0].pivotTableId, 'paired-report')
  assert.equal(state.view.charts[0].ownedPivot, undefined)
  assert.equal(state.view.sheets[0].cells.B2.rawValue, 10)
  assert.deepEqual(state.preparations[0], { baseRevision: 0,
    chartAuthoring: { chartId: 'paired-chart', authoring: { initializeDefaults: true } }, chartIds: ['paired-chart'] })
  await fixture.capture().navigateHistory('undo'); assert.deepEqual(fixture.state().view, before)
  await fixture.capture().navigateHistory('redo'); assert.deepEqual(fixture.state().view, state.view)
})

test('standalone chart configure and field buttons forward canonical previous/patch plans to preparation once', async () => {
  const fixture = setup(), initial = fixture.capture()
  await initial.execute(fixture.configuration(initial))
  const inserting = fixture.capture(); await inserting.execute(linkedChartCommand(inserting))
  const before = fixture.state(), configuring = fixture.capture()
  assert.equal(await configuring.execute({ id: PIVOT_CHART_COMMANDS.configure, input: { ...configuring.context(),
    unitId: configuring.unitId, hostSheetId: configuring.sheetId, sheetId: configuring.sheetId, pivotChartId: 'panel-chart',
    patch: { title: 'Revenue by region', size: { width: 360, height: 200 } } } }), true)
  const configured = fixture.state(), prepared = configured.preparations.at(-1)
  assert.equal(configured.undo, before.undo + 1)
  assert.equal(prepared.baseRevision, 4)
  assert.equal(prepared.chartAuthoring.chartId, 'panel-chart')
  assert.equal(prepared.chartAuthoring.authoring.previous.id, 'panel-chart')
  assert.equal(prepared.chartAuthoring.authoring.previous.size.width, 240)
  assert.deepEqual(prepared.chartAuthoring.authoring.patch, { title: 'Revenue by region', size: { width: 360, height: 200 } })
  const buttons = fixture.capture()
  assert.equal(await buttons.execute({ id: PIVOT_CHART_COMMANDS.setControls, input: { ...buttons.context(), unitId: buttons.unitId,
    hostSheetId: buttons.sheetId, sheetId: buttons.sheetId, pivotChartId: 'panel-chart',
    controls: { showFieldButtons: false, showExpandCollapseButtons: false } } }), true)
  const hidden = fixture.state(), controlPlan = hidden.preparations.at(-1)
  assert.equal(hidden.undo, configured.undo + 1)
  assert.equal(controlPlan.baseRevision, 6)
  assert.deepEqual(controlPlan.chartAuthoring.authoring.patch, { controls: { showFieldButtons: false, showExpandCollapseButtons: false } })
  assert.deepEqual(hidden.view.charts[0].controls, { showFieldButtons: false, showExpandCollapseButtons: false })
  await fixture.capture().navigateHistory('undo'); assert.deepEqual(fixture.state().view, configured.view)
  await fixture.capture().navigateHistory('undo'); assert.deepEqual(fixture.state().view, before.view)
})
