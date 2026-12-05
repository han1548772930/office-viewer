import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createBlankSheet, createCell } from '../src/domain/model.ts'
import { createChartDefinition } from '../src/features/charts/chart-engine.ts'
import { readChartNativeSourceTrace, readChartNativeSourceTraceAsync, chartNativeSourceVisibility } from '../src/features/charts/chart-native-source.ts'
import { readChartRecordsAsync } from '../src/features/charts/chart-source-compute.ts'
import { assertChartReadPermission, prepareChartReadPermissionGuard, ChartStatisticsService } from '../src/features/charts/services/chart-statistics-service.ts'
import { createFormulaExpressionSession } from '../src/features/formula/formula-engine.ts'
import { captureChartObjectClipboard, chartObjectPasteDefinition } from '../src/features/charts/chart-object-clipboard.ts'
import { planChartSourceImport } from '../src/features/charts/chart-source-import.ts'
import { ComputeError } from '../src/compute/errors.ts'
import { EXTERNAL_LINK_PATH_TYPE } from '../src/domain/sheet-external-links.ts'

// Deferred contracts for current native helper sources. No runner, browser or
// WASM task is started during the implementation batch.
const range = (startRow, endRow, startCol = 0, endCol = startCol) => ({ startRow, endRow, startCol, endCol })
const denial = bounds => ({ id: 'denied', permissionId: 'denied-permission', unitType: 'range', ownerUserId: 'other',
  allowedUserIds: [], editState: 'onlyMe', viewState: 'noOneElseCanView', ranges: [bounds] })
const permissionError = error => error.code === 'COMPUTE_INVALID_INPUT' && /权限/.test(error.message)
function sample(orientation = 'columns', samples = 2) {
  const workbook = createBlankWorkbook(), data = workbook.sheets[0], helper = createBlankSheet('Native helper'), privateSheet = createBlankSheet('Private')
  workbook.id = 'native-source-book'; data.id = 'data'; data.name = 'Data'; helper.id = 'helper'; privateSheet.id = 'private'
  workbook.activeSheetId = data.id; workbook.sheets.push(helper, privateSheet)
  helper.metadata = { officeNativeChartData: { version: 1, bindings: [{ sheetId: privateSheet.id }] }, hiddenState: 'veryHidden' }
  helper.visible = false
  data.cells = {}; helper.cells = {}; privateSheet.cells['0:0'] = createCell(0, 0, 999)
  for (let field = 0; field < 3; field++) {
    const row = orientation === 'columns' ? 0 : field, column = orientation === 'columns' ? field : 0
    helper.cells[`${row}:${column}`] = createCell(row, column, ['Category', 'First', 'Second'][field])
  }
  const set = (sample, field, formula, value) => {
    const row = orientation === 'columns' ? sample : field, column = orientation === 'columns' ? field : sample
    helper.cells[`${row}:${column}`] = { ...createCell(row, column, value), formula }
  }
  for (let row = 1; row <= samples; row++) {
    data.cells[`${row}:0`] = createCell(row, 0, `Label ${row}`)
    data.cells[`${row}:1`] = createCell(row, 1, row + 9)
    data.cells[`${row}:2`] = createCell(row, 2, row + 19)
    for (let field = 0; field < 3; field++) set(row, field, `=Data!${'ABC'[field]}${row + 1}`, data.cells[`${row}:${field}`].value)
  }
  const chart = createChartDefinition(workbook, data.id, { type: 'bar', categoryField: 0, valueFields: [1, 2],
    source: { sheetId: helper.id, orientation, range: orientation === 'columns' ? range(0, samples, 0, 2) : range(0, 2, 0, samples) },
    position: { x: 20, y: 20 }, size: { width: 360, height: 240 } }, 'native-chart')
  workbook.charts = [chart]
  return { workbook, data, helper, privateSheet, chart, set }
}
const covers = (trace, sheet, row, column) => trace.reads.some(read => read.sheetId === sheet.id && row >= read.range.startRow
  && row <= read.range.endRow && column >= read.range.startCol && column <= read.range.endCol)
function point(trace, field, offset) {
  const span = trace.fields[field].find(span => offset >= span.offset && offset < span.offset + span.count)
  return span ? [span.sheetId, span.row + (offset - span.offset) * span.rowStep, span.column + (offset - span.offset) * span.columnStep] : undefined
}

test('ordinary sheets need no native trace, and canonical sources follow current formulas rather than old import bindings', () => {
  const h = sample(), reads = []
  assert.equal(readChartNativeSourceTrace(h.workbook, { ...h.chart, source: { ...h.chart.source, sheetId: h.data.id } }), undefined)
  h.set(2, 1, '=Data!C3', 21)
  const trace = readChartNativeSourceTrace(h.workbook, h.chart, { assertNativeSourceRead: (id, bounds) => reads.push([id, bounds]) })
  assert.deepEqual(point(trace, 1, 2), ['data', 2, 2])
  assert.ok(trace.reads.every(read => read.sheetId !== h.privateSheet.id))
  assert.ok(reads.some(([id, bounds]) => id === h.data.id && bounds.endRow === 2 && bounds.endCol === 2))
})

test('native chart external caches have no local hidden-row identity and keep local branch permissions', async () => {
  const h = sample()
  h.workbook.externalLinks = { links: [{ relationshipId: 'rId1', relationships: [{ id: 'rId1', kind: EXTERNAL_LINK_PATH_TYPE, target: 'source.xlsx' }],
    sheetNames: ['Source'], definedNames: [], sheets: [{ sheetId: 0, cells: [{ row: 0, col: 0, kind: 'n', value: '47' }] }] }] }
  h.privateSheet.rangeProtectionRules = [denial(range(0, 0))]
  h.set(1, 1, "='[1]Source'!A1", 47)
  h.set(2, 1, "=IF(TRUE,'[1]Source'!A1,Private!A1)", 47)
  const guard = await prepareChartReadPermissionGuard(h.workbook, h.chart, 'local-user', { assertCurrent() {} })
  guard.assertAllowed()
  assert.equal(point(guard.nativeSourceTrace, 1, 1), undefined)
  assert.equal(point(guard.nativeSourceTrace, 1, 2), undefined)
  assert.ok(guard.nativeSourceTrace.reads.every(read => h.workbook.sheets.some(sheet => sheet.id === read.sheetId)))
  assert.deepEqual((await readChartRecordsAsync(h.workbook, h.chart, { nativeSourceTrace: guard.nativeSourceTrace })).records.map(row => row[1]), [47, 47])
  h.set(2, 1, "=IF(FALSE,'[1]Source'!A1,Private!A1)", 999)
  assert.throws(() => assertChartReadPermission(h.workbook, h.chart, 'local-user'), permissionError)
})

for (const orientation of ['columns', 'rows']) test(`INDIRECT/OFFSET/INDEX propagate independent source visibility in ${orientation} orientation`, async () => {
  const h = sample(orientation)
  h.set(1, 1, '=INDIRECT("Data!B2")', 10)
  h.set(1, 2, '=OFFSET(Data!C2,0,0)', 20)
  h.set(2, 1, '=INDEX(Data!B2:B3,2,1)', 11)
  h.set(2, 2, '=IF(TRUE,Data!C3,Private!A1)', 21)
  h.data.hiddenColumns = [1]
  h.data.autoFilter = { range: range(0, 2, 0, 2), columns: {}, filteredRows: [2] }
  const trace = await readChartNativeSourceTraceAsync(h.workbook, h.chart), visible = chartNativeSourceVisibility(h.workbook, trace)
  assert.deepEqual(point(trace, 1, 1), ['data', 1, 1]); assert.deepEqual(point(trace, 1, 2), ['data', 2, 1])
  assert.equal(visible(1, 1), false); assert.equal(visible(2, 1), true); assert.equal(visible(2, 2), false)
  const before = JSON.stringify(h.workbook), records = await readChartRecordsAsync(h.workbook, h.chart, { nativeSourceTrace: trace })
  assert.deepEqual(records.records, [['Label 1', null, 20], [null, null, null]])
  assert.deepEqual([...records.recordVisibility.hidden], [58])
  assert.equal(JSON.stringify(h.workbook), before)
  h.chart.options = { ...h.chart.options, plotVisibleOnly: false }
  assert.deepEqual((await readChartRecordsAsync(h.workbook, h.chart)).records, [['Label 1', 10, 20], ['Label 2', 11, 21]])
})

test('one expression session uses each helper address for relative R1C1 sources', () => {
  const h = sample(), formula = '=INDIRECT("Data!R[0]C[0]",FALSE)'
  h.set(1, 1, formula, 10); h.set(2, 1, formula, 11)
  const trace = readChartNativeSourceTrace(h.workbook, h.chart)
  assert.deepEqual(point(trace, 1, 1), ['data', 1, 1]); assert.deepEqual(point(trace, 1, 2), ['data', 2, 1])
  const session = createFormulaExpressionSession(h.workbook)
  for (const address of [{ row: -1, column: 0 }, { row: 0, column: 16_384 }, { row: 1_048_576, column: 0 }, { row: 0.5, column: 0 }]) {
    assert.deepEqual(session.readExpressionReference(formula, h.helper.id, undefined, address), { kind: 'error', code: '#REF!' })
  }
})

test('names and table columns resolve through the same current reference engine', () => {
  const h = sample()
  h.workbook.metadata = { definedNames: [{ name: 'PublicValues', refersTo: '=Data!B2:B3' }] }
  h.workbook.tables = [{ id: 'sales', name: 'Sales', sheetId: h.data.id, range: range(0, 2, 0, 2), showHeaderRow: true,
    showTotalsRow: false, styleName: 'TableStyleMedium2', columns: [{ id: 'label', name: 'Category' }, { id: 'first', name: 'First' }, { id: 'second', name: 'Second' }] }]
  h.set(1, 1, '=INDEX(PublicValues,1,1)', 10); h.set(2, 1, '=INDEX(Sales[First],2,1)', 11)
  const trace = readChartNativeSourceTrace(h.workbook, h.chart)
  assert.deepEqual(point(trace, 1, 1), ['data', 1, 1]); assert.deepEqual(point(trace, 1, 2), ['data', 2, 1])
})

test('IF and CHOOSE check only their selected branch, including live parameter permissions', async () => {
  const h = sample(); h.privateSheet.rangeProtectionRules = [denial(range(0, 0))]
  h.set(1, 1, '=IF(TRUE,Data!B2,Private!A1)', 10); h.set(2, 1, '=CHOOSE(1,Data!B3,Private!A1)', 11)
  const guard = await prepareChartReadPermissionGuard(h.workbook, h.chart, 'local-user', { assertCurrent() {} })
  assert.ok(guard.nativeSourceTrace.reads.every(read => read.sheetId !== h.privateSheet.id)); guard.assertAllowed()
  h.set(1, 1, '=IF(FALSE,Data!B2,Private!A1)', 999)
  assert.throws(() => assertChartReadPermission(h.workbook, h.chart, 'local-user'), permissionError)
})

for (const formula of ['=Data!B2', '=Data!B2+1', '=IF(ISBLANK(Data!B2),"",Data!B2)']) test(`recursive reads deny inaccessible formula caches for ${formula}`, () => {
  const h = sample(); h.data.cells['1:1'].formula = '=Private!A1'
  h.privateSheet.rangeProtectionRules = [denial(range(0, 0))]; h.set(1, 1, formula, 999)
  let privateReads = 0
  Object.defineProperty(h.privateSheet.cells['0:0'], 'value', { enumerable: true, get() { privateReads++; return 999 } })
  assert.throws(() => assertChartReadPermission(h.workbook, h.chart, 'local-user'), permissionError)
  assert.equal(privateReads, 0); assert.equal(h.helper.cells['1:1'].value, 999)
})

test('dynamic source text is checked before reading it and remains part of a retained guard', async () => {
  const h = sample(); h.data.cells['0:3'] = createCell(0, 3, 'Data!B2'); h.set(1, 1, '=INDIRECT(Data!D1)', 10)
  const guard = await prepareChartReadPermissionGuard(h.workbook, h.chart, 'local-user', { assertCurrent() {} })
  assert.ok(covers(guard.nativeSourceTrace, h.data, 0, 3)); assert.ok(covers(guard.nativeSourceTrace, h.data, 1, 1))
  h.data.rangeProtectionRules = [denial(range(0, 0, 3))]
  assert.throws(() => guard.assertAllowed(), permissionError)
  let textReads = 0
  Object.defineProperty(h.data.cells['0:3'], 'value', { enumerable: true, get() { textReads++; return 'Data!B2' } })
  await assert.rejects(prepareChartReadPermissionGuard(h.workbook, h.chart, 'local-user', { assertCurrent() {} }), permissionError)
  assert.equal(textReads, 0)
})

test('blank dynamic sources and the full geometry of a merged direct source obey range permissions', async () => {
  const h = sample(); h.set(1, 1, '=INDIRECT("Data!D10")', null)
  h.data.rangeProtectionRules = [denial(range(9, 9, 3))]
  await assert.rejects(prepareChartReadPermissionGuard(h.workbook, h.chart, 'local-user', { assertCurrent() {} }), permissionError)
  h.data.rangeProtectionRules = []; h.set(1, 1, '=Data!B2', 10); h.data.mergedRanges = [range(1, 2, 1, 2)]
  const guard = await prepareChartReadPermissionGuard(h.workbook, h.chart, 'local-user', { assertCurrent() {} })
  assert.ok(covers(guard.nativeSourceTrace, h.data, 2, 2))
  h.data.rangeProtectionRules = [denial(range(2, 2, 2))]
  assert.throws(() => guard.assertAllowed(), permissionError)
})

test('an imported INDIRECT formula uses its source aliases in the current workbook', () => {
  const h = sample(), formula = '=INDIRECT("Original!B2")'
  h.set(1, 1, formula, 10)
  h.helper.metadata.chartDependencyImport = { formulaAliases: { sheets: { original: 'Data' }, names: {}, tables: {} } }
  h.helper.cells['1:1'].metadata = { chartDependencyFormulaSource: { version: 1, formula, date1904: false, dateResult: false, aliasSheetId: h.helper.id } }
  assert.deepEqual(point(readChartNativeSourceTrace(h.workbook, h.chart), 1, 1), ['data', 1, 1])
  h.data.rangeProtectionRules = [denial(range(1, 1, 1))]
  assert.throws(() => assertChartReadPermission(h.workbook, h.chart, 'local-user'), permissionError)
})

test('spill children keep their individual source coordinates and inherited row visibility', () => {
  const h = sample(); h.set(1, 1, '=OFFSET(Data!B2,0,0,2,1)', 10)
  h.helper.cells['1:1'].metadata = { formulaSpill: { version: 1, rows: 2, columns: 1 } }
  h.helper.cells['2:1'] = { ...createCell(2, 1, 11), metadata: { formulaSpillOwner: { version: 1, sheetId: h.helper.id, row: 1, column: 1, rowOffset: 1, columnOffset: 0 } } }
  h.data.hiddenRows = [2]
  const trace = readChartNativeSourceTrace(h.workbook, h.chart), visible = chartNativeSourceVisibility(h.workbook, trace)
  assert.deepEqual(point(trace, 1, 1), ['data', 1, 1]); assert.deepEqual(point(trace, 1, 2), ['data', 2, 1])
  assert.equal(visible(1, 1), true); assert.equal(visible(1, 2), false)
  h.helper.cells['2:1'].metadata.formulaSpillOwner.rowOffset = 0
  assert.throws(() => readChartNativeSourceTrace(h.workbook, h.chart), error => error.code === 'COMPUTE_INVALID_INPUT' && /spill-owner-invalid/.test(error.details))
})

test('a shrinking current spill refuses the old cached child footprint', () => {
  const h = sample(); h.set(1, 1, '=OFFSET(Data!B2,0,0,1,1)', 10)
  h.helper.cells['1:1'].metadata = { formulaSpill: { version: 1, rows: 2, columns: 1 } }
  h.helper.cells['2:1'] = { ...createCell(2, 1, 11), metadata: { formulaSpillOwner: { version: 1, sheetId: h.helper.id, row: 1, column: 1, rowOffset: 1, columnOffset: 0 } } }
  assert.throws(() => readChartNativeSourceTrace(h.workbook, h.chart), error => error.code === 'COMPUTE_STALE_RESULT')
})

test('a chart containing only spill children still requires permission on their helper anchor', () => {
  const h = sample('columns', 3); h.set(1, 1, '=OFFSET(Data!B2,0,0,3,1)', 10)
  h.helper.cells['1:1'].metadata = { formulaSpill: { version: 1, rows: 3, columns: 1 } }
  for (const row of [2, 3]) h.helper.cells[`${row}:1`] = { ...createCell(row, 1, row + 9), metadata: {
    formulaSpillOwner: { version: 1, sheetId: h.helper.id, row: 1, column: 1, rowOffset: row - 1, columnOffset: 0 } } }
  h.chart.source.range = range(2, 3, 0, 2)
  h.helper.rangeProtectionRules = [denial(range(1, 1, 1))]
  assert.throws(() => assertChartReadPermission(h.workbook, h.chart, 'local-user'), permissionError)
})

test('ordinary formula errors retain actual reads, and calculated arrays do not invent a worksheet visibility source', () => {
  const h = sample(); h.set(1, 1, '=Data!B2/0', '#DIV/0!'); h.set(2, 1, '=TRANSPOSE(Data!B2:B3)', 10)
  const before = JSON.stringify(h.workbook), trace = readChartNativeSourceTrace(h.workbook, h.chart)
  assert.ok(covers(trace, h.data, 1, 1)); assert.ok(covers(trace, h.data, 2, 1))
  assert.equal(point(trace, 1, 1), undefined); assert.equal(point(trace, 1, 2), undefined)
  assert.equal(chartNativeSourceVisibility(h.workbook, trace)(1, 2), true)
  assert.equal(JSON.stringify(h.workbook), before)
})

test('additional source policies apply to direct formulas and preserve their original rejection', async () => {
  const h = sample(), rejection = new Error('Host source policy rejected the read')
  await assert.rejects(prepareChartReadPermissionGuard(h.workbook, h.chart, 'local-user', { assertCurrent() {},
    assertNativeSourceRead: (id, bounds) => { if (id === h.data.id && bounds.startCol <= 1 && bounds.endCol >= 1) throw rejection } }), error => error === rejection)
})

test('cancelled dynamic preparation releases its temporary evaluator without modifying the workbook', async () => {
  const h = sample('columns', 300), controller = new AbortController(); h.set(1, 1, '=INDIRECT("Data!B2")', 10)
  const before = JSON.stringify(h.workbook), pending = readChartNativeSourceTraceAsync(h.workbook, h.chart, { signal: controller.signal })
  controller.abort(); await assert.rejects(pending, error => error.code === 'COMPUTE_CANCELLED')
  assert.equal(JSON.stringify(h.workbook), before)
})

test('owner changes at a cooperative boundary reject a trace before publication', async () => {
  const h = sample('columns', 300); h.set(1, 1, '=INDIRECT("Data!B2")', 10)
  const before = JSON.stringify(h.workbook); let checks = 0
  await assert.rejects(readChartNativeSourceTraceAsync(h.workbook, h.chart, { assertCurrent() {
    if (++checks >= 3) throw new ComputeError('COMPUTE_STALE_RESULT', 'Owner revision changed')
  } }), error => error.code === 'COMPUTE_STALE_RESULT')
  assert.equal(JSON.stringify(h.workbook), before)
})

test('the same admission bounds the sparse formula index and derived arrays without retaining partial traces', () => {
  const h = sample('columns', 1); h.set(1, 1, '=INDIRECT("Data!B2")', 10)
  assert.throws(() => readChartNativeSourceTrace(h.workbook, h.chart, { memoryBudgetBytes: 4096 }), error => error.code === 'COMPUTE_MEMORY_LIMIT')
  h.data.cells['1:1'].formula = '=SEQUENCE(128,1)'; delete h.data.cells['2:1']
  const before = JSON.stringify(h.workbook)
  assert.throws(() => readChartNativeSourceTrace(h.workbook, h.chart, { memoryBudgetBytes: 8192 }), error => error.code === 'COMPUTE_MEMORY_LIMIT')
  assert.equal(JSON.stringify(h.workbook), before)
  delete h.data.cells['1:1'].formula; h.set(1, 1, '=SEQUENCE(128,1)', 1)
  assert.throws(() => readChartNativeSourceTrace(h.workbook, h.chart, { memoryBudgetBytes: 8192 }), error => error.code === 'COMPUTE_MEMORY_LIMIT')
})

test('cross-workbook copying retains native helper formulas, source aliases and independently editable dependencies', () => {
  const h = sample(); h.set(1, 1, '=INDIRECT("Data!B2")', 10)
  const target = createBlankWorkbook(); target.id = 'target-native-book'; target.sheets[0].name = 'Data'
  const clipboard = captureChartObjectClipboard(h.workbook, { unitId: h.workbook.id, sheetId: h.data.id, chartId: h.chart.id, snapshot: JSON.stringify(h.chart) })
  const plan = planChartSourceImport(h.workbook, target, clipboard, { userId: 'local-user', targetSheetId: target.activeSheetId })
  const chart = chartObjectPasteDefinition(target, clipboard, { unitId: target.id, sheetId: target.activeSheetId, newChartId: 'copied-native-chart', clipboardId: clipboard.id },
    { sourceWorkbook: h.workbook, userId: 'local-user', sourceImport: plan })
  target.charts = [chart]
  const data = target.sheets.find(sheet => sheet.metadata?.chartDependencyImport?.sourceSheetId === h.data.id)
  const helper = target.sheets.find(sheet => sheet.id === chart.source.sheetId)
  assert.equal(helper.metadata.officeNativeChartData.version, 1)
  assert.equal(helper.cells['1:1'].formula, '=INDIRECT("Data!B2")')
  const trace = readChartNativeSourceTrace(target, chart)
  assert.deepEqual(point(trace, 1, 1), [data.id, 1, 1])
  data.hiddenRows = [1]
  assert.equal(chartNativeSourceVisibility(target, trace)(1, 1), false)
  h.data.cells['1:1'].value = 777; assert.equal(data.cells['1:1'].value, 10)
  const reopened = JSON.parse(JSON.stringify(target)), reopenedChart = reopened.charts[0]
  assert.deepEqual(point(readChartNativeSourceTrace(reopened, reopenedChart), 1, 1), [data.id, 1, 1])
})

test('cross-workbook copying remaps a spill owner and imports its complete current footprint', () => {
  const h = sample(); h.set(1, 1, '=OFFSET(Data!B2,0,0,2,1)', 10)
  h.helper.cells['1:1'].metadata = { formulaSpill: { version: 1, rows: 2, columns: 1 } }
  h.helper.cells['2:1'] = { ...createCell(2, 1, 11), metadata: {
    formulaSpillOwner: { version: 1, sheetId: h.helper.id, row: 1, column: 1, rowOffset: 1, columnOffset: 0 } } }
  const target = createBlankWorkbook(); target.id = 'target-spill-book'
  const clipboard = captureChartObjectClipboard(h.workbook, { unitId: h.workbook.id, sheetId: h.data.id, chartId: h.chart.id, snapshot: JSON.stringify(h.chart) })
  const plan = planChartSourceImport(h.workbook, target, clipboard, { userId: 'local-user', targetSheetId: target.activeSheetId })
  const helper = plan.sheets.find(sheet => sheet.metadata.chartDependencyImport.sourceSheetId === h.helper.id)
  const data = plan.sheets.find(sheet => sheet.metadata.chartDependencyImport.sourceSheetId === h.data.id)
  assert.equal(helper.cells['2:1'].metadata.formulaSpillOwner.sheetId, helper.id)
  assert.equal(h.helper.cells['2:1'].metadata.formulaSpillOwner.sheetId, h.helper.id)
  const candidate = { ...target, sheets: [...target.sheets, ...plan.sheets] }
  assert.deepEqual(point(readChartNativeSourceTrace(candidate, plan.chart), 1, 2), [data.id, 2, 1])
  assert.ok(plan.sourceRanges.some(({ sheetId, range }) => sheetId === h.helper.id && range.startRow <= 1 && range.endRow >= 2))
})

test('the statistics service refuses a denied dynamic source before Worker submission or cache publication', async () => {
  const h = sample(); h.set(1, 1, '=INDIRECT("Private!A1")', 999); h.privateSheet.rangeProtectionRules = [denial(range(0, 0))]
  let submissions = 0
  const service = new ChartStatisticsService({ setDocumentRevision() {}, isCurrent() { return true }, submit() { submissions++; throw new Error('Unexpected Worker submission') } })
  const context = { documentId: h.workbook.id, modelRevision: 1, userId: 'local-user' }
  service.setDocumentRevision(h.workbook.id, 1)
  try {
    const before = JSON.stringify(h.workbook), request = service.request(h.workbook, h.chart, context)
    await assert.rejects(request.promise, permissionError)
    assert.equal(submissions, 0); assert.equal(service.getCached(h.chart, context), undefined)
    assert.equal(JSON.stringify(h.workbook), before)
  } finally { service.dispose() }
})
