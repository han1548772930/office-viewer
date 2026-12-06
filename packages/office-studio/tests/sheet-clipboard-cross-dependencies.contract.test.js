import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankSheet, createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { createChartDefinition } from '../src/features/charts/chart-engine.ts'
import { captureSheetClipboard } from '../src/features/sheet-workbench/sheet-clipboard-data.ts'
import { iterateCrossWorkbookCutPlan } from '../src/features/sheet-workbench/sheet-clipboard-cross-workbook.ts'
import { crossCutDependencyScopes } from '../src/features/sheet-workbench/sheet-clipboard-cross-dependencies.ts'
import { assertSheetClipboardWorkbookChangesEditable } from '../src/features/sheet-workbench/sheet-clipboard-permissions.ts'
import { drainSheetRangePlan } from '../src/features/sheet-workbench/sheet-range-execution.ts'
import { setSheetCellStyleProperties } from '../src/features/sheet-workbench/sheet-style-inheritance.ts'
import { recalculateWorkbookFormulas } from '../src/features/formula/formula-engine.ts'
import { getPivotSourceAvailability } from '../src/features/pivot/services/pivot-source-lifecycle.ts'
import { pivotChartEngineWorkbook } from './fixtures/pivot-chart-engine-fixture.js'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { applySheetClipboardPastePlan, createSheetClipboardPastePlan } from '../src/features/sheet-workbench/sheet-clipboard.ts'
import { parsePortableSheetClipboard, serializePortableSheetClipboard } from '../src/features/sheet-workbench/sheet-clipboard-portable.ts'
import { getSlicerCache } from '../src/features/slicer/slicer-connections.ts'
import { clearSlicerFilter, setSlicerRecordSelection } from '../src/features/slicer/slicer-engine.ts'
import { slicerTableRecordSelectionWorkbook } from './fixtures/pivot-filter-fixture.js'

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

const copy = (source, location) => captureSheetClipboard(source, location, { userId: 'local-user' })
const portable = snapshot => parsePortableSheetClipboard(serializePortableSheetClipboard(snapshot), snapshot.id)
const paste = (target, location, snapshot, mode = 'all') => {
  const plan = createSheetClipboardPastePlan(target, location, snapshot, mode, { userId: 'local-user' })
  assert.equal(plan.result.accepted, true)
  applySheetClipboardPastePlan(target, plan)
}

test('ordinary portable copy keeps chart data, visibility, zero and errors after the source closes', () => {
  const f = fixture()
  f.data.hiddenRows = [2]
  f.data.cells['3:1'] = { ...createCell(3, 1, '#DIV/0!'), dataType: 'error' }
  const sourceBefore = structuredClone(f.source), packageData = portable(copy(f.source, f.location))
  paste(f.target, f.destination, packageData)
  assert.deepEqual(f.source, sourceBefore)
  const chart = f.target.charts[0], data = f.target.sheets.find(sheet => sheet.id === chart.source.sheetId)
  assert.notEqual(chart.id, f.chart.id)
  assert.equal(data.visible, false)
  assert.deepEqual(data.hiddenRows, [2])
  assert.equal(data.cells['1:1'].value, 7)
  assert.equal(data.cells['2:1'].value, 0)
  assert.equal(data.cells['3:1'].dataType, 'error')
  assert.equal(f.target.externalLinks, undefined)
  const malformed = structuredClone(packageData)
  malformed.objectData[0].cells[0].row = 200
  assert.throws(() => createSheetClipboardPastePlan(f.target, f.destination, malformed, 'all', { userId: 'local-user' }), /数据值/)
})

test('portable chart dependencies preserve equations, scoped names and structured references through target collisions', () => {
  const f = fixture(), rates = createBlankSheet('Rates'), targetRates = createBlankSheet('Rates')
  f.source.sheets.push(rates); f.target.sheets.push(targetRates)
  rates.cells['0:0'] = createCell(0, 0, 'Amount')
  rates.cells['1:0'] = createCell(1, 0, 3)
  rates.cells['2:0'] = createCell(2, 0, 4)
  targetRates.cells['0:0'] = createCell(0, 0, 'Amount')
  targetRates.cells['1:0'] = createCell(1, 0, 999)
  const priceTable = (sheet, id) => ({ id, name: 'Prices', sheetId: sheet.id, range: range(0, 2, 0, 0),
    columns: [{ id: id + '-amount', name: 'Amount' }], showHeaderRow: true, showTotalsRow: false, styleName: 'TableStyleMedium2' })
  f.source.tables = [priceTable(rates, 'price-source')]
  f.target.tables = [priceTable(targetRates, 'price-target')]
  f.source.metadata = { definedNames: [{ name: 'Rate', refersTo: "='Rates'!$A$2" }] }
  f.target.metadata = { definedNames: [{ name: 'Rate', refersTo: '=1000' }] }
  f.data.cells['1:1'] = { ...createCell(1, 1, 13), formula: '=Rate*2+SUM(Prices[Amount])', dataType: 'formula', cachedDataType: 'number' }
  const snapshot = portable(copy(f.source, f.location))
  assert.ok(snapshot.objectFormulas)
  const malformed = structuredClone(snapshot)
  malformed.objectFormulas.cellCount += 1
  assert.throws(() => createSheetClipboardPastePlan(f.target, f.destination, malformed, 'all', { userId: 'local-user' }), /公式依赖/)
  paste(f.target, f.destination, snapshot)
  const chartData = f.target.sheets.find(sheet => sheet.id === f.target.charts[0].source.sheetId)
  const importedTable = f.target.tables.find(table => table.id !== 'price-target')
  const importedPrices = f.target.sheets.find(sheet => sheet.id === importedTable.sheetId)
  assert.ok(chartData.cells['1:1'].formula)
  assert.notEqual(importedTable.name, 'Prices')
  assert.notEqual(importedPrices.name, 'Rates')
  importedPrices.cells['1:0'] = createCell(1, 0, 5)
  const calculated = recalculateWorkbookFormulas(f.target).workbook
  assert.equal(calculated.sheets.find(sheet => sheet.id === chartData.id).cells['1:1'].value, 19)
  assert.equal(calculated.sheets.find(sheet => sheet.id === targetRates.id).cells['1:0'].value, 999)
  assert.equal(f.source.sheets.find(sheet => sheet.id === rates.id).cells['1:0'].value, 3)
})

test('portable formula data uses an authorized cache when a referenced range is private', () => {
  const f = fixture(), secret = createBlankSheet('Confidential')
  f.source.sheets.push(secret)
  secret.cells['0:0'] = createCell(0, 0, 'PRIVATE_BACKING_DATA')
  secret.worksheetProtection = { id: 'hidden', permissionId: 'hidden', unitType: 'worksheet', ownerUserId: 'other',
    allowedUserIds: [], editState: 'onlyMe', viewState: 'noOneElseCanView' }
  f.data.cells['1:1'] = { ...createCell(1, 1, 20), formula: '=LEN(Confidential!A1)', dataType: 'formula', cachedDataType: 'number' }
  const snapshot = copy(f.source, f.location), payload = serializePortableSheetClipboard(snapshot)
  assert.equal(snapshot.objectFormulas, undefined)
  assert.doesNotMatch(payload, /Confidential|PRIVATE_BACKING_DATA/)
  paste(f.target, f.destination, portable(snapshot))
  const chartData = f.target.sheets.find(sheet => sheet.id === f.target.charts[0].source.sheetId)
  assert.equal(chartData.cells['1:1'].value, 20)
  assert.equal(chartData.cells['1:1'].formula, null)
})

test('portable formulas keep empty out-of-axis sheets separate from identically named destination data', () => {
  const f = fixture(), empty = createBlankSheet('Empty'), occupied = createBlankSheet('Empty')
  empty.rowCount = empty.columnCount = 1
  f.source.sheets.push(empty); f.target.sheets.push(occupied)
  occupied.cells['99:25'] = createCell(99, 25, 999)
  f.data.cells['1:1'] = { ...createCell(1, 1, 0), formula: '=SUM(Empty!Z100)', dataType: 'formula', cachedDataType: 'number' }
  const snapshot = portable(copy(f.source, f.location))
  assert.ok(snapshot.objectFormulas.readSheets.includes(empty.id))
  assert.ok(snapshot.objectFormulas.reads.some(scope => scope.sheetId === empty.id && scope.range.endRow === 99 && scope.range.endCol === 25))
  paste(f.target, f.destination, snapshot)
  const backing = f.target.sheets.find(sheet => sheet.id === f.target.charts[0].source.sheetId)
  const imported = f.target.sheets.find(sheet => sheet.metadata?.chartDependencyImport?.sourceSheetName === 'Empty')
  assert.ok(imported)
  assert.notEqual(imported.name, occupied.name)
  assert.equal(Object.keys(imported.cells).length, 0)
  const calculated = recalculateWorkbookFormulas(f.target).workbook
  assert.equal(calculated.sheets.find(sheet => sheet.id === backing.id).cells['1:1'].value, 0)
  assert.equal(calculated.sheets.find(sheet => sheet.id === occupied.id).cells['99:25'].value, 999)
})

function arrayBacking(kind) {
  const f = fixture(), formula = '={10;20;30}'
  f.chart.source.range = range(2, 3, 0, 1)
  f.data.cells['1:1'] = { ...createCell(1, 1, 10), formula, dataType: 'formula', cachedDataType: 'number',
    metadata: kind === 'fixed' ? { nativeFormula: { type: 'array', formula, fixed: { rows: 3, columns: 1 } } }
      : { formulaSpill: { version: 1, rows: 3, columns: 1 } } }
  for (const [row, value] of [[2, 20], [3, 30]]) f.data.cells[row + ':1'] = { ...createCell(row, 1, value),
    ...(kind === 'fixed' ? {} : { metadata: { formulaSpillOwner: { version: 1, sheetId: f.data.id,
      row: 1, column: 1, rowOffset: row - 1, columnOffset: 0 } } }) }
  return f
}

for (const kind of ['fixed', 'dynamic']) test('portable chart data retains a ' + kind + ' array anchor outside its cached child selection', () => {
  const f = arrayBacking(kind), snapshot = portable(copy(f.source, f.location))
  assert.ok(snapshot.objectFormulas)
  paste(f.target, f.destination, snapshot)
  const backing = f.target.sheets.find(sheet => sheet.id === f.target.charts[0].source.sheetId)
  assert.equal(backing.cells['1:1'].formula, '={10;20;30}')
  assert.equal(backing.cells['2:1'].value, 20)
  const anchor = backing.cells['1:1']
  anchor.formula = '={5;6;7}'
  if (kind === 'fixed') {
    assert.deepEqual(anchor.metadata.nativeFormula.fixed, { rows: 3, columns: 1 })
    anchor.metadata.nativeFormula.formula = anchor.formula
  } else assert.equal(backing.cells['2:1'].metadata.formulaSpillOwner.sheetId, backing.id)
  const calculated = recalculateWorkbookFormulas(f.target).workbook.sheets.find(sheet => sheet.id === backing.id)
  assert.equal(calculated.cells['2:1'].value, 6)
  assert.equal(calculated.cells['3:1'].value, 7)
})

test('a hidden fixed-array anchor cannot disclose its formula through copied visible children', () => {
  const f = arrayBacking('fixed')
  f.data.nativeProtection = { version: 1, flags: { sheet: true } }
  setSheetCellStyleProperties(f.data.cells['1:1'], { protection: { hidden: true, locked: true } })
  const snapshot = portable(copy(f.source, f.location)), encoded = serializePortableSheetClipboard(snapshot)
  assert.doesNotMatch(encoded, /10;20;30/)
  paste(f.target, f.destination, snapshot)
  const backing = f.target.sheets.find(sheet => sheet.id === f.target.charts[0].source.sheetId)
  assert.equal(backing.cells['1:1']?.formula ?? null, null)
  assert.equal(backing.cells['2:1'].value, 20)
  assert.equal(backing.cells['3:1'].value, 30)
})

test('copy rechecks a name-only source worksheet after clipboard event reentry', t => {
  const f = fixture(), constants = createBlankSheet('Constants'), studio = new OfficeStudio()
  t.onTestFinished(() => studio.dispose())
  constants.metadata = { localDefinedNames: [{ name: 'Factor', refersTo: '=7', sheetId: constants.id }] }
  f.source.sheets.push(constants)
  f.data.cells['1:1'] = { ...createCell(1, 1, 7), formula: '=Constants!Factor', dataType: 'formula', cachedDataType: 'number' }
  const captured = copy(f.source, f.location)
  assert.ok(captured.objectFormulas.readSheets.includes(constants.id))
  assert.ok(!captured.objectFormulas.reads.some(scope => scope.sheetId === constants.id))
  studio.createWorkbook(f.source, false)
  studio.events.addEvent('BeforeClipboardChange', () => {
    studio.getWorkbookModel(f.source.id).sheets.find(sheet => sheet.id === constants.id).worksheetProtection = {
      id: 'private', permissionId: 'private', unitType: 'worksheet', ownerUserId: 'other',
      allowedUserIds: [], editState: 'onlyMe', viewState: 'noOneElseCanView' }
  })
  assert.throws(() => studio.executeCommandSync('sheet.command.copy', f.location), /权限|查看/)
  assert.equal(studio.sheetClipboard.getClipboard(), undefined)
  assert.equal(studio.editor.history.units[f.source.id]?.undo.length ?? 0, 0)
})

test('copy privileges include the outside data and target structure without disabling values paste', () => {
  const f = fixture()
  const unlocked = copy(f.source, f.location)
  f.data.worksheetProtection = { id: 'private', permissionId: 'private', unitType: 'worksheet', ownerUserId: 'other',
    allowedUserIds: [], editState: 'onlyMe', viewState: 'noOneElseCanView' }
  assert.throws(() => copy(f.source, f.location), /权限/)
  f.target.nativeProtection = { version: 1, flags: { structure: true } }
  const before = structuredClone(f.target)
  assert.throws(() => createSheetClipboardPastePlan(f.target, f.destination, unlocked, 'all', { userId: 'local-user' }), /结构/)
  assert.deepEqual(f.target, before)
  paste(f.target, f.destination, unlocked, 'values')
  assert.equal(f.target.sheets.length, 1)
})

test('optional paste removes the copied dependency in the same target history step', t => {
  const f = fixture(), studio = new OfficeStudio()
  t.onTestFinished(() => studio.dispose())
  f.host.cells['0:0'] = createCell(0, 0, 'Dashboard')
  studio.createWorkbook(f.source, false); studio.createWorkbook(f.target, false)
  studio.executeCommandSync('sheet.command.copy', f.location)
  assert.equal(studio.executeCommandSync('sheet.command.paste', { target: f.destination }).accepted, true)
  assert.equal(studio.getWorkbookModel('target').sheets.length, 2)
  assert.equal(studio.executeCommandSync('sheet.command.optional-paste', { mode: 'values' }).accepted, true)
  assert.equal(studio.getWorkbookModel('target').sheets.length, 1)
  assert.equal(studio.getWorkbookModel('target').charts?.length ?? 0, 0)
  studio.executeCommandSync('sheet.command.undo', { unitId: 'target' })
  assert.equal(studio.getWorkbookModel('target').sheets[0].cells['20:2'], undefined)
  studio.executeCommandSync('sheet.command.redo', { unitId: 'target' })
  assert.equal(studio.getWorkbookModel('target').sheets[0].cells['20:2'].value, 'Dashboard')
  assert.equal(studio.getWorkbookModel('source').charts.length, 1)
})

test('ordinary copy converts date serials and leaves time-only values and authored text intact', () => {
  const f = fixture()
  f.target.date1904 = true
  const dated = createCell(0, 0, 44600.25), time = createCell(0, 1, .25), text = createCell(0, 2, '44600')
  setSheetCellStyleProperties(dated, { numberFormat: 'yyyy-mm-dd hh:mm' })
  setSheetCellStyleProperties(time, { numberFormat: 'hh:mm' })
  setSheetCellStyleProperties(text, { numberFormat: 'yyyy-mm-dd' })
  f.host.cells = { '0:0': dated, '0:1': time, '0:2': text }
  f.location.range = range(0, 0, 0, 2)
  paste(f.target, f.destination, portable(copy(f.source, f.location)), 'values')
  const cells = f.target.sheets[0].cells
  assert.equal(cells['20:2'].value, 43138.25)
  assert.equal(cells['20:3'].value, .25)
  assert.equal(cells['20:4'].value, '44600')
})

test('portable table slicers preserve independent column identity and the distinction between manual and filtered rows', () => {
  const source = slicerTableRecordSelectionWorkbook(), f = fixture()
  const original = source.tables.find(table => table.id === 'typed-table')
  const sheet = source.sheets.find(sheet => sheet.id === original.sheetId)
  sheet.hiddenRows = [5]
  setSlicerRecordSelection(source, source.slicers[0], { mode: 'include', values: [1] })
  const location = { unitId: source.id, sheetId: 'dashboard', range: range(0, 25, 0, 12) }
  paste(f.target, f.destination, portable(copy(source, location)))
  const pasted = f.target.slicers[0], table = f.target.tables.find(table => table.id === pasted.tableId)
  const owner = f.target.sheets.find(sheet => sheet.id === table.sheetId), cache = getSlicerCache(f.target, pasted)
  assert.equal(f.target.slicers.length, 2)
  assert.equal(f.target.slicers[1].cacheId, pasted.cacheId)
  assert.equal(cache.source.columnId, table.columns[3].id)
  assert.notEqual(cache.source.columnId, original.columns[3].id)
  assert.deepEqual(owner.hiddenRows, [5])
  assert.ok(table.autoFilter.filteredRows.includes(4))
  clearSlicerFilter(f.target, pasted)
  assert.ok(!table.autoFilter.filteredRows.includes(4))
  assert.deepEqual(owner.hiddenRows, [5])
})

test('cross-cutting a table keeps its source-side slicer attached to bridged data', () => {
  const source = slicerTableRecordSelectionWorkbook(), original = source.tables.find(table => table.id === 'typed-table')
  const result = pivotCut(source, original.sheetId, original.range)
  const view = result.source.slicers[0], table = result.source.tables.find(table => table.id === view.tableId)
  const owner = result.source.sheets.find(sheet => sheet.id === table.sheetId)
  assert.equal(result.result.accepted, true)
  assert.equal(table.id, original.id)
  assert.notEqual(owner.id, original.sheetId)
  assert.equal(owner.visible, false)
  assert.match(owner.cells['3:6'].formula, /\[1\]/)
  assert.equal(result.target.tables.length, 1)
  assert.notEqual(result.target.tables[0].id, original.id)
})

test('a portable selection with just a linked pivot chart recreates its hidden report and editable data', () => {
  const source = pivotChartEngineWorkbook({ ownership: 'linked' }), f = fixture()
  const location = { unitId: source.id, sheetId: 'reports', range: range(0, 7, 0, 8) }
  const snapshot = portable(copy(source, location))
  assert.equal(snapshot.workbookResources.pivotTables.length, 0)
  assert.equal(snapshot.pivotDependencies.pivotTables.length, 1)
  paste(f.target, f.destination, snapshot)
  const chart = f.target.charts[0], report = f.target.pivotTables.find(item => item.id === chart.pivotTableId)
  assert.equal(f.target.sheets.find(sheet => sheet.id === report.anchor.subUnitId).visible, false)
  assert.equal(getPivotSourceAvailability(f.target, report), 'available')
  assert.equal(f.target.sheets.find(sheet => sheet.id === report.source.subUnitId).cells['3:4'].value, 10)
  assert.ok(Object.keys(f.target.sheets.find(sheet => sheet.id === report.anchor.subUnitId).cells).length)
})

test('a portable pivot slicer keeps its shared cache and associated independent chart owner', () => {
  const source = pivotChartEngineWorkbook({ connected: true }), f = fixture()
  const location = { unitId: source.id, sheetId: 'dashboard', range: range(0, 20, 0, 8) }
  paste(f.target, f.destination, portable(copy(source, location)))
  const slicer = f.target.slicers[0], chart = f.target.charts.find(item => item.id === slicer.ownedPivotChartId)
  assert.ok(chart?.ownedPivot)
  assert.equal(getSlicerCache(f.target, slicer).source.pivotCacheId, chart.ownedPivot.pivotCacheId)
  assert.deepEqual(getSlicerCache(f.target, slicer).connections.ownedPivotCharts, [{ subUnitId: chart.sheetId, pivotChartId: chart.id }])
})
