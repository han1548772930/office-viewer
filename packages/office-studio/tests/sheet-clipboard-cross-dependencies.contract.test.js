import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankSheet, createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { createChartDefinition } from '../src/features/charts/chart-engine.ts'
import { captureSheetClipboard } from '../src/features/sheet-workbench/sheet-clipboard-data.ts'
import { iterateCrossWorkbookCutPlan } from '../src/features/sheet-workbench/sheet-clipboard-cross-workbook.ts'
import { crossCutDependencyScopes } from '../src/features/sheet-workbench/sheet-clipboard-cross-dependencies.ts'
import { assertSheetClipboardWorkbookChangesEditable } from '../src/features/sheet-workbench/sheet-clipboard-permissions.ts'
import { drainSheetRangePlan } from '../src/features/sheet-workbench/sheet-range-execution.ts'
import { recalculateWorkbookFormulas } from '../src/features/formula/formula-engine.ts'
import { getPivotSourceAvailability } from '../src/features/pivot/services/pivot-source-lifecycle.ts'
import { pivotChartEngineWorkbook } from './fixtures/pivot-chart-engine-fixture.js'
import { OfficeStudio } from '../src/api/office-studio.ts'

// Implementation-stage drafts; execution belongs to the unified validation run.
const range = (startRow, endRow, startCol, endCol) => ({ startRow, endRow, startCol, endCol })
function fixture() {
  const source = createBlankWorkbook(), target = createBlankWorkbook(), data = createBlankSheet('Data')
  source.id = 'source'; source.name = 'source.xlsx'; target.id = 'target'; target.name = 'target.xlsx'
  source.calculationMode = target.calculationMode = 'manual'
  source.sheets.push(data)
  const host = source.sheets[0]
  host.name = 'Dashboard'; target.sheets[0].name = 'Destination'
  for (const [row, values] of [['Label', 'Value'], ['One', 7], ['Two', 0], ['Three', null]].entries()) {
    for (const [col, value] of values.entries()) data.cells[`${row}:${col}`] = createCell(row, col, value)
  }
  const chart = createChartDefinition(source, host.id, { type: 'line', source: { sheetId: data.id, range: range(0, 3, 0, 1), orientation: 'columns' },
    categoryField: 0, valueFields: [1], position: { x: 300, y: 40 }, size: { width: 240, height: 160 } }, 'chart')
  source.charts = [chart]
  const location = { unitId: source.id, sheetId: host.id, range: range(0, 15, 0, 8) }
  const destination = { unitId: target.id, sheetId: target.sheets[0].id, range: range(20, 20, 2, 2) }
  const capture = () => captureSheetClipboard(source, location, { copyType: 'cut', historyGeneration: 1 })
  const plan = () => drainSheetRangePlan(iterateCrossWorkbookCutPlan(source, target, destination, capture(),
    { userId: 'local-user', sourceHistoryGeneration: 1 }))
  return { source, target, host, data, chart, location, destination, capture, plan }
}

test('a moved chart keeps live foreign values, zero and blanks without moving its data', () => {
  const f = fixture(), before = JSON.stringify([f.source, f.target]), result = f.plan()
  assert.equal(result.result.accepted, true)
  assert.equal(JSON.stringify([f.source, f.target]), before)
  assert.equal(result.source.charts.length, 0)
  const copied = result.target.charts[0], helper = result.target.sheets.find(sheet => sheet.id === copied.source.sheetId)
  assert.equal(helper.visible, false)
  assert.equal(helper.metadata.hiddenState, 'veryHidden')
  assert.match(helper.cells['1:1'].formula, /\[1\]Data/)
  assert.equal(helper.cells['1:1'].value, 7)
  assert.equal(helper.cells['2:1'].value, 0)
  assert.equal(helper.cells['3:1'].value, '')
  assert.equal(result.source.sheets.find(sheet => sheet.id === f.data.id).cells['1:1'].value, 7)
  const cache = result.target.externalLinks.links[0]
  cache.sheets.find(sheet => cache.sheetNames[sheet.sheetId] === 'Data').cells.find(cell => cell.row === 1 && cell.col === 1).value = '19'
  const recalculated = recalculateWorkbookFormulas(result.target).workbook.sheets.find(sheet => sheet.id === helper.id)
  assert.equal(recalculated.cells['1:1'].value, 19)
  assert.equal(recalculated.cells['2:1'].value, 0)
  assert.equal(recalculated.cells['3:1'].value, '')
})

test('a retained chart follows a partially moved data range through both workbooks', () => {
  const f = fixture()
  f.location.sheetId = f.data.id; f.location.range = range(1, 1, 1, 1)
  const result = f.plan(), retained = result.source.charts[0], helper = result.source.sheets.find(sheet => sheet.id === retained.source.sheetId)
  assert.equal(result.target.charts?.length ?? 0, 0)
  assert.match(helper.cells['1:1'].formula, /\[1\]Destination/)
  assert.match(helper.cells['2:1'].formula, /Data!\$B\$3/)
  assert.equal(helper.cells['1:1'].value, 7)
  assert.equal(result.source.sheets.find(sheet => sheet.id === f.data.id).cells['1:1'], undefined)
  assert.equal(result.target.sheets[0].cells['20:2'].value, 7)
  assert.equal(crossCutDependencyScopes(f.source, f.capture()).cells, 8)
})

test('foreign helper data requires actual source permissions and explicit structural admission', () => {
  const f = fixture(), original = JSON.stringify(f.source)
  f.data.worksheetProtection = { id: 'private', permissionId: 'private', unitType: 'worksheet', ownerUserId: 'other',
    allowedUserIds: [], editState: 'onlyMe', viewState: 'noOneElseCanView' }
  assert.throws(f.plan, /权限/)
  delete f.data.worksheetProtection
  assert.equal(JSON.stringify(f.source), original)
  const result = f.plan()
  assert.throws(() => assertSheetClipboardWorkbookChangesEditable(f.target, result.target, 'local-user'), /结构/)
  const ids = new Set(result.target.sheets.filter(sheet => !f.target.sheets.some(before => before.id === sheet.id)).map(sheet => sheet.id))
  assert.doesNotThrow(() => assertSheetClipboardWorkbookChangesEditable(f.target, result.target, 'local-user', ids))
})

test('owned pivot charts keep their cache field identities and readable source after a cross cut', () => {
  const source = pivotChartEngineWorkbook(), target = createBlankWorkbook()
  source.name = 'pivot-source.xlsx'; target.id = 'target'; target.name = 'pivot-target.xlsx'
  source.calculationMode = target.calculationMode = 'manual'
  const original = source.charts[0], location = { unitId: source.id, sheetId: original.sheetId, range: range(0, 15, 0, 8) }
  const clipboard = captureSheetClipboard(source, location, { copyType: 'cut', historyGeneration: 1 })
  const result = drainSheetRangePlan(iterateCrossWorkbookCutPlan(source, target,
    { unitId: target.id, sheetId: target.sheets[0].id, range: range(20, 20, 2, 2) }, clipboard,
    { userId: 'local-user', sourceHistoryGeneration: 1 }))
  const report = result.target.charts[0].ownedPivot
  assert.equal(getPivotSourceAvailability(result.target, report), 'available')
  assert.notEqual(report.pivotCacheId, original.ownedPivot.pivotCacheId)
  assert.deepEqual(report.fields.map(field => field.sourceFieldId), original.ownedPivot.fields.map(field => field.sourceFieldId))
  assert.equal(result.target.sheets.find(sheet => sheet.id === report.source.subUnitId).cells['3:4'].value, 10)
})

function pivotCut(source, sheetId, selection) {
  const target = createBlankWorkbook()
  source.name = 'pivot-source.xlsx'; target.id = 'target'; target.name = 'pivot-target.xlsx'
  source.calculationMode = target.calculationMode = 'manual'
  const clipboard = captureSheetClipboard(source, { unitId: source.id, sheetId, range: selection }, { copyType: 'cut', historyGeneration: 1 })
  return drainSheetRangePlan(iterateCrossWorkbookCutPlan(source, target,
    { unitId: target.id, sheetId: target.sheets[0].id, range: range(20, 20, 2, 2) }, clipboard,
    { userId: 'local-user', sourceHistoryGeneration: 1 }))
}

test('moving a linked chart alone imports its real report without removing the original report', () => {
  const source = pivotChartEngineWorkbook({ ownership: 'linked' }), original = source.pivotTables[0]
  const result = pivotCut(source, 'reports', range(0, 7, 0, 8))
  const chart = result.target.charts[0], report = result.target.pivotTables.find(report => report.id === chart.pivotTableId)
  assert.ok(report)
  assert.notEqual(report.id, original.id)
  assert.equal(result.target.sheets.find(sheet => sheet.id === report.anchor.subUnitId).visible, false)
  assert.equal(getPivotSourceAvailability(result.target, report), 'available')
  assert.equal(result.source.pivotTables[0].id, original.id)
  assert.ok(Object.keys(result.target.sheets.find(sheet => sheet.id === report.anchor.subUnitId).cells).length)
})

test('moving a report keeps source-side linked charts attached to a hidden report', () => {
  const source = pivotChartEngineWorkbook({ ownership: 'linked' }), original = source.pivotTables[0]
  const result = pivotCut(source, 'reports', original.outputRange)
  const retained = result.source.pivotTables.find(report => report.id === original.id)
  assert.ok(retained)
  assert.notEqual(retained.anchor.subUnitId, original.anchor.subUnitId)
  assert.equal(result.source.sheets.find(sheet => sheet.id === retained.anchor.subUnitId).visible, false)
  for (const chart of result.source.charts) {
    assert.equal(chart.pivotTableId, retained.id)
    assert.equal(chart.source.sheetId, retained.anchor.subUnitId)
  }
  assert.equal(getPivotSourceAvailability(result.source, retained), 'available')
  assert.equal(result.target.pivotTables.length, 1)
})

test('moving a slicer alone carries its owned report and shared cache connection', () => {
  const source = pivotChartEngineWorkbook({ connected: true })
  const result = pivotCut(source, 'dashboard', range(0, 20, 0, 8))
  const slicer = result.target.slicers[0], chart = result.target.charts.find(chart => chart.id === slicer.ownedPivotChartId)
  assert.ok(chart?.ownedPivot)
  assert.equal(result.target.sheets.find(sheet => sheet.id === chart.sheetId).visible, false)
  assert.equal(getPivotSourceAvailability(result.target, chart.ownedPivot), 'available')
  const cache = result.target.slicerCaches.find(cache => cache.id === slicer.cacheId)
  assert.equal(cache.source.pivotCacheId, chart.ownedPivot.pivotCacheId)
  assert.deepEqual(cache.connections.ownedPivotCharts, [{ subUnitId: chart.sheetId, pivotChartId: chart.id }])
  assert.equal(result.source.slicers.length, 0)
  assert.equal(result.source.charts[0].id, 'chart-a')
})

test('moving an owned chart keeps a source-side slicer attached to a hidden owner', () => {
  const source = pivotChartEngineWorkbook({ connected: true })
  const result = pivotCut(source, 'reports', range(0, 7, 0, 8))
  const slicer = result.source.slicers[0], chart = result.source.charts.find(chart => chart.id === slicer.ownedPivotChartId)
  assert.ok(chart?.ownedPivot)
  assert.notEqual(chart.sheetId, 'reports')
  assert.equal(result.source.sheets.find(sheet => sheet.id === chart.sheetId).visible, false)
  assert.equal(getPivotSourceAvailability(result.source, chart.ownedPivot), 'available')
  assert.equal(result.target.charts[0].sheetId, result.target.activeSheetId)
})

test('hidden cross-cut dependencies share linked undo, redo and public snapshots', t => {
  const f = fixture(), studio = new OfficeStudio()
  t.onTestFinished(() => studio.dispose())
  studio.createWorkbook(f.source, false); studio.createWorkbook(f.target, false)
  studio.executeCommandSync('sheet.command.cut', f.location)
  assert.equal(studio.executeCommandSync('sheet.command.paste', { target: f.destination }).accepted, true)
  assert.equal(studio.getWorkbookModel('target').sheets.length, 2)
  const snapshot = JSON.stringify(studio.getWorkbookModel('target'))
  studio.executeCommandSync('sheet.command.undo', { unitId: 'source' })
  assert.equal(studio.getWorkbookModel('target').sheets.length, 1)
  assert.equal(studio.getWorkbookModel('source').charts.length, 1)
  studio.executeCommandSync('sheet.command.redo', { unitId: 'target' })
  assert.equal(JSON.stringify(studio.getWorkbookModel('target')), snapshot)
})
