import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { resolve } from 'node:path'
import { createServer } from 'vite'
import { applyExcelWorkbookView, toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'

let server
let apiModule
let chartEngine
let pivotPanelState
let pivotEngine
let workbookNormalizer

beforeAll(async () => {
  server = await createServer({
    configFile: resolve(process.cwd(), 'vite.config.ts'),
    root: process.cwd(),
    server: { middlewareMode: true, hmr: false },
    appType: 'custom',
    logLevel: 'error',
  })
  apiModule = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
  chartEngine = await server.ssrLoadModule('/packages/office-studio/src/features/charts/chart-engine.ts')
  pivotPanelState = await server.ssrLoadModule('/packages/office-studio/src/features/pivot/services/pivot-panel-state.ts')
  pivotEngine = await server.ssrLoadModule('/packages/office-studio/src/features/pivot/services/pivot-engine.ts')
  workbookNormalizer = await server.ssrLoadModule('/packages/office-studio/src/parser/workbookNormalizer.ts')
})

afterAll(async () => {
  await server?.close()
})

function setup() {
  const studio = new apiModule.OfficeStudio()
  const officeApi = apiModule.FOffice.newAPI(studio)
  const workbook = officeApi.getActiveWorkbook()
  const source = workbook.getActiveSheet()
  const target = workbook.insertSheet('Pivot')
  source.getRange('A1:C5').setValues([
    ['Region', 'Quarter', 'Sales'],
    ['East', 'Q1', 100],
    ['East', 'Q2', 150],
    ['West', 'Q1', 80],
    ['West', 'Q2', 120],
  ])
  return { studio, officeApi, workbook, source, target }
}

async function addBasicPivot(workbook, source, target) {
  const pivot = await workbook.addPivotTable(
    {
      unitId: workbook.getId(),
      subUnitId: source.getSheetId(),
      sheetName: source.getSheetName(),
      range: { startRow: 0, startColumn: 0, endRow: 4, endColumn: 2 },
    },
    apiModule.PositionTypeEnum.Existing,
    { unitId: workbook.getId(), subUnitId: target.getSheetId(), row: 0, col: 0 },
  )
  await pivot.addField(0, 'row')
  await pivot.addField(1, 'column')
  await pivot.addField(2, 'value')
  return pivot
}

test('a pivot snapshot is detached and reconfigures duplicate measures in one undoable mutation', async () => {
  const { studio, workbook, source, target } = setup()
  try {
    const pivot = await addBasicPivot(workbook, source, target)
    const existing = pivot.getConfig()
    const fields = existing.fieldsConfig
    assert.equal(workbook.getPivotTableById(pivot.getId()).getPivotTableId(), pivot.getId())
    assert.equal(existing.targetCellInfo.sheetName, 'Pivot')
    assert.equal(existing.sourceRangeInfo.range.endRow, 4)
    assert.equal(pivot.getSourceFieldsInfo()[2].fieldDataType, 2)
    const before = studio.getWorkbookRevision(workbook.getId())
    await pivot.setFieldsConfig(fields)
    assert.equal(studio.getWorkbookRevision(workbook.getId()), before)
    fields.measure['mean-sales'] = { ...fields.measure['2'], id: 'mean-sales', subtotal: 'average', displayName: 'Average Sales' }
    fields.valueFields.unshift('mean-sales')
    assert.equal(pivot.getFieldSetting('mean-sales'), undefined)
    await pivot.setFieldsConfig(fields)
    assert.deepEqual(pivot.getFieldIdsByArea(3), ['mean-sales', '2'])
    await pivot.updateFieldPosition('2', 3, 0)
    assert.deepEqual(pivot.getFieldIdsByArea('value'), ['2', 'mean-sales'])
    assert.equal(pivot.getFieldSetting('mean-sales').subtotal, 'average')
    workbook.undo()
    assert.deepEqual(pivot.getFieldIdsByArea('value'), ['mean-sales', '2'])
    await pivot.setValueFilter('0', { operator: 'valueBetween', expected: [200, 260], valueFieldId: '2' })
    assert.deepEqual(pivot.getValueFilters(), [{ fieldId: '0', filterInfo: {
      type: 2, operator: 'valueBetween', expected: [200, 260], valueFieldId: '2',
    } }])
    await pivot.reset(apiModule.PivotTableFieldAreas.Value)
    assert.deepEqual(pivot.getFieldIdsByArea('value'), [])
    assert.equal(pivot.getValueFilter('0'), undefined)
    assert.equal(pivot.getConfig().isEmpty, true)
    workbook.undo()
    assert.equal(pivot.getValueFilter('0').valueFieldId, '2')
  } finally { studio.dispose() }
})

test('source and destination changes keep report IDs, bind by reordered headers, and reject a conflicting destination', async () => {
  const { studio, workbook, source, target } = setup()
  try {
    const pivot = await addBasicPivot(workbook, source, target)
    const next = workbook.insertSheet('Updated source')
    next.getRange('B2:D4').setValues([['Sales', 'Quarter', 'Region'], [20, 'Q4', 'New'], [40, 'Q4', 'New']])
    const destination = workbook.insertSheet('Moved result')
    destination.getRange('F4').setValue('occupied')
    const newSource = { unitId: workbook.getId(), subUnitId: next.getSheetId(), sheetName: next.getSheetName(),
      range: { startRow: 1, startColumn: 1, endRow: 3, endColumn: 3 } }
    await pivot.updateSourceRange(newSource)
    assert.equal(pivot.getSourceRangeInfo().subUnitId, next.getSheetId())
    assert.equal(pivot.getFieldSetting('0').sourceName, 'Region')
    assert.equal(pivot.getFieldSetting('2').sourceName, 'Sales')
    assert.deepEqual(pivot.getData()[2], ['New', 60, 60])
    const movedBase = studio.getWorkbookRevision(workbook.getId())
    await assert.rejects(() => pivot.move('Moved result', 3, 5), /overlaps existing content/)
    assert.equal(studio.getWorkbookRevision(workbook.getId()), movedBase)
    await pivot.move('Moved result', 8, 5)
    assert.equal(pivot.getSubUnitId(), destination.getSheetId())
    assert.equal(target.getRange('A1:B3').getValue(), null)
    assert.equal(pivot.getPivotTableMatrixInfo().matrix.getValue(10, 6).v, 60)
    assert.deepEqual(pivot.getPivotTableRangeInfo(), [{ startRow: 8, endRow: 11, startColumn: 5, endColumn: 7 }])
    workbook.undo()
    assert.equal(pivot.getSubUnitId(), target.getSheetId())
    assert.equal(pivot.getPivotTableMatrixInfo().matrix.getValue(2, 1).v, 60)
    workbook.undo()
    assert.equal(pivot.getSourceRangeInfo().subUnitId, source.getSheetId())
    assert.equal(pivot.getPivotTableMatrixInfo().matrix.getValue(2, 1).v, 100)
  } finally { studio.dispose() }
})

test('layout changes project different worksheet geometry and cell coordinates collapse a real parent', async () => {
  const { studio, workbook, source, target } = setup()
  try {
    const pivot = await addBasicPivot(workbook, source, target)
    await pivot.updateFieldPosition('1', 'row', 1)
    assert.equal(pivot.getLayout(), apiModule.PivotTableLayouts.tabular)
    assert.deepEqual(pivot.getData()[1], ['East', 'Q1', 100])
    await pivot.setLayout(apiModule.PivotTableLayouts.outline)
    assert.deepEqual(pivot.getData()[1], ['East Total', null, 250])
    await pivot.setLayout('compact')
    assert.deepEqual(pivot.getData().slice(0, 3), [['Row Labels', 'Sales'], ['East', 250], ['Q1', 100]])
    assert.equal(pivot.getPivotTableMatrixInfo().matrix.getValue(2, 0).style.indent, 1)
    await pivot.setCellCollapse(1, 0, true)
    assert.equal(pivot.getCollapse('0', 'East'), true)
    assert.deepEqual(pivot.getData()[1], ['East', 250])
    assert.deepEqual(pivot.getData()[2], ['West', 200])
    workbook.undo()
    assert.deepEqual(pivot.getData()[2], ['Q1', 100])
    await assert.rejects(() => pivot.setCellCollapse(30, 0, true), /outside the pivot report/)
  } finally { studio.dispose() }
})

test('drilling down on an absolute data coordinate creates one worksheet with the matched records', async () => {
  const { studio, workbook, source, target } = setup()
  try {
    const pivot = await addBasicPivot(workbook, source, target)
    await pivot.move('Pivot', 6, 5)
    const worksheetCount = workbook.getNumSheets()
    await assert.rejects(() => pivot.drillDownToSheet(7, 6), /does not contain drill-down detail/)
    assert.equal(workbook.getNumSheets(), worksheetCount)
    const detail = await pivot.drillDownToSheet(8, 6)
    assert.equal(workbook.getNumSheets(), worksheetCount + 1)
    assert.deepEqual(detail.getRange('A1:C2').getValues(), [['Region', 'Quarter', 'Sales'], ['East', 'Q1', 100]])
    assert.equal(workbook.getActiveSheet().getSheetId(), detail.getSheetId())
    workbook.undo()
    assert.equal(workbook.getNumSheets(), worksheetCount)
    workbook.redo()
    assert.deepEqual(workbook.getSheetBySheetId(detail.getSheetId()).getRange('A2:C2').getValues(), [['East', 'Q1', 100]])
  } finally { studio.dispose() }
})

test('new-sheet insertion and pivot creation are one history mutation', async () => {
  const { studio, workbook, source } = setup()
  try {
    const count = workbook.getNumSheets(), sheetId = 'new-pivot-target', unitId = workbook.getId()
    const pivot = await workbook.addPivotTable({ unitId, subUnitId: source.getSheetId(), sheetName: source.getSheetName(),
      range: { startRow: 0, startColumn: 0, endRow: 4, endColumn: 2 } }, apiModule.PositionTypeEnum.New,
    { unitId, subUnitId: sheetId, sheetName: 'Pivot on new sheet', row: 4, col: 2 })
    assert.equal(workbook.getNumSheets(), count + 1)
    assert.equal(workbook.getActiveSheet().getSheetId(), sheetId)
    assert.equal(pivot.getTargetCellInfo().sheetName, 'Pivot on new sheet')
    assert.equal(pivot.getTargetCellInfo().row, 4)
    workbook.undo()
    assert.equal(workbook.getSheetBySheetId(sheetId), null)
    assert.equal(pivot.getConfig(), null)
    workbook.redo()
    assert.equal(workbook.getSheetBySheetId(sheetId).getSheetName(), 'Pivot on new sheet')
    assert.equal(pivot.getConfig().isEmpty, true)
  } finally { studio.dispose() }
})

test('the previous matrix is detached, survives unrelated edits and advances with the rendered report', async () => {
  const { studio, workbook, source, target } = setup()
  try {
    const pivot = await addBasicPivot(workbook, source, target)
    const first = pivot.getPivotTableMatrixInfo()
    assert.deepEqual(first.oldMatrix.getMatrix(), {})
    await pivot.setLabelManualFilter('0', ['West'])
    const filtered = pivot.getPivotTableMatrixInfo()
    assert.equal(filtered.matrix.getValue(2, 1).v, 80)
    assert.equal(filtered.oldMatrix.getValue(2, 1).v, 100)
    filtered.oldMatrix.getValue(2, 1).style.font.bold = true
    target.getRange('L1').setValue('unrelated')
    assert.equal(pivot.getPivotTableMatrixInfo().oldMatrix.getValue(2, 1).style.font.bold, false)
    workbook.undo()
    workbook.undo()
    const restored = pivot.getPivotTableMatrixInfo()
    assert.equal(restored.matrix.getValue(2, 1).v, 100)
    assert.equal(restored.oldMatrix.getValue(2, 1).v, 80)
  } finally { studio.dispose() }
})

test('hidden fields keep a distinct identity and filter results without moving the visible fields', async () => {
  const { studio, workbook, source, target } = setup()
  try {
    const pivot = await addBasicPivot(workbook, source, target)
    const visibleRows = pivot.getFieldIdsByArea('row')
    await pivot.addField(0, apiModule.PivotTableFieldAreas.Hidden)
    const [hidden] = pivot.getFieldIdsByArea(5)
    assert.ok(hidden && hidden !== visibleRows[0])
    const fields = pivot.getConfig().fieldsConfig
    assert.deepEqual(fields.hiddenFields, [hidden])
    assert.equal(fields.dimension[hidden].dataFieldId, '0')
    await pivot.setLabelManualFilter(hidden, ['West'])
    assert.deepEqual(pivot.getData()[2], ['West', 80, 120, 200])
    assert.deepEqual(pivot.getFieldIdsByArea('row'), visibleRows)
    await pivot.reset('hidden')
    assert.deepEqual(pivot.getData()[2], ['East', 100, 150, 250])
    workbook.undo()
    assert.deepEqual(pivot.getConfig().fieldsConfig.hiddenFields, [hidden])
    assert.deepEqual(pivot.getData()[2], ['West', 80, 120, 200])
  } finally { studio.dispose() }
})

test('generic pivots share the report engine and isolate input, duplicate measures, numeric filters and removal', () => {
  const { studio, officeApi, workbook } = setup()
  try {
    const source = [['Region', 'Sales', 'Date'], ['East', 10, new Date('2026-10-01T00:00:00Z')], ['East', 30, null], ['West', 50, null]]
    const report = officeApi.generatePivotTable(source)
    const before = studio.getWorkbookRevision(workbook.getId())
    const { PivotTableFiledAreaEnum: area, PivotSubtotalTypeEnum: subtotal, PivotFilterTypeEnum: type, PivotFilterOperatorEnum: operators } = officeApi.Enum
    assert.equal(report.getFieldDataTypeByFieldName('Date'), 4)
    assert.equal(report.getNameWithColumnIndex(1), 'Sales')
    const label = report.addFieldWithName('Region', area.Row)
    const sum = report.addValueFieldWithName('Sales', { subtotal: subtotal.sum })
    const mean = report.addValueFieldWithName('Sales', { subtotal: subtotal.average })
    assert.notEqual(sum.id, mean.id)
    assert.deepEqual(report.getDimensionInfo(), { row: ['Region'], value: ['Sales', 'Sales'] })
    source[1][1] = 999
    report.getPivotSourceData()[1][2].setUTCFullYear(1900)
    assert.equal(report.getPivotSourceData()[1][2].getUTCFullYear(), 2026)
    const { dataArr, dataArrWithSplit } = report.getResultByCalculate({ showRowGrandTotal: true })
    assert.deepEqual(dataArr.slice(1), [['East', 40, 20], ['West', 50, 50], ['Grand total', 90, 30]])
    assert.deepEqual(dataArrWithSplit[0], dataArr)
    report.addFilterFieldWithName('Sales', { type: type.CustomFilter, operator: operators.valueGreaterThan, expected: 15 })
    assert.deepEqual(report.getResultByCalculate().dataArr.slice(1), [['East', 30, 30], ['West', 50, 50]])
    report.resetDimension(area.Filter)
    report.removeFieldWithName('Sales')
    assert.deepEqual(report.getDimensionInfo(), { row: ['Region'] })
    assert.notEqual(label.id, sum.id)
    report.remove()
    assert.throws(() => report.getResultByCalculate(), /removed/)
    assert.equal(studio.getWorkbookRevision(workbook.getId()), before)
  } finally { studio.dispose() }
})

test('generic custom data managers supply field names and a typed record predicate before aggregation', () => {
  const { studio, officeApi } = setup()
  try {
    class Manager extends apiModule.DefaultDataFieldManager {
      getRangeData(source) { return { ...super.getRangeData(source), header: ['Territory', 'Amount'] } }
      compileRecordFilter() { return member => member.type === 'number' && member.value > 20 }
    }
    const generic = officeApi.generatePivotTable([['Region', 'Sales'], ['East', 12], ['West', 40]], Manager)
    generic.addFieldWithName('Territory', 'row')
    generic.addValueFieldWithName('Amount')
    generic.addFilterFieldWithName('Amount', { type: 4, selection: { mode: 'all' } })
    assert.equal(generic.getNameWithColumnIndex(0), 'Territory')
    assert.deepEqual(generic.getPivotSourceData()[0], ['Region', 'Sales'])
    assert.deepEqual(generic.getResultByCalculate().dataArr.slice(1), [['West', 40]])
  } finally { studio.dispose() }
})

test('generic partitions advance at subtotals even when those rows are hidden and respect the report totals options', () => {
  const { studio, officeApi } = setup()
  try {
    const pivot = officeApi.generatePivotTable([
      ['Region', 'Product', 'Sales'], ['North', 'A', 12], ['North', 'B', 18], ['South', 'A', 20], ['South', 'B', 30],
    ])
    pivot.addFieldWithName('Region', 'row')
    pivot.addFieldWithName('Product', 'row')
    pivot.addValueFieldWithName('Sales', { format: '0.00' })
    const withoutTotals = pivot.getResultByCalculate()
    assert.deepEqual(withoutTotals.dataArrWithSplit.map(block => block.slice(1).map(row => row[2])), [
      ['12.00', '18.00'],
      ['20.00', '30.00'],
    ])
    const withTotals = pivot.getResultByCalculate({ showRowSubTotal: true, showRowGrandTotal: true })
    assert.deepEqual(withTotals.dataArrWithSplit.map(block => block.at(-1)[2]), ['30.00', '50.00', '80.00'])
    pivot.setOptions({ showRowSubtotals: false, showRowGrandTotal: false })
    const disabled = pivot.getResultByCalculate({ showRowSubTotal: true, showRowGrandTotal: true })
    assert.deepEqual(disabled.dataArrWithSplit, [withoutTotals.dataArr])
  } finally { studio.dispose() }
})

test('native pivot output is rebound on reopen and can be refreshed without clearing adjacent workbook content', async () => {
  const cells = rows => rows.flatMap((values, row) => values.map((value, col) => ({ row, col, value })))
  const model = workbookNormalizer.normalizeWorkbook({ fileName: 'native-pivot.xlsx', format: 'xlsx', parserVersion: 'fixture',
    payload: { data: {
      sheets: [
        { name: 'Data', cells: cells([['Group', 'Amount'], ['A', 5], ['B', 7]]) },
        { name: 'Report', cells: [...cells([['Group', 'Amount'], ['A', 5], ['B', 7], ['Grand total', 12]]),
          { row: 0, col: 2, value: 'Adjacent' }] },
      ],
      pivotTables: [{
        id: 'native-report', source: { sheetName: 'Data', range: { startRow: 0, startCol: 0, endRow: 2, endCol: 1 } },
        anchor: { subUnitId: 'Report', row: 0, col: 0 }, outputRange: { startRow: 0, startCol: 0, endRow: 3, endCol: 1 },
        fields: [
          { id: '0', name: 'Group', sourceColumn: 0, area: 'row', position: 0 },
          { id: '1', name: 'Amount', sourceColumn: 1, area: 'value', position: 0, aggregation: 'sum' },
        ],
      }],
    } } })
  const pivot = model.pivotTables[0], report = model.sheets.find(sheet => sheet.name === 'Report')
  assert.equal(report.cells['1:1'].metadata.pivotTableId, pivot.id)
  assert.equal(report.cells['0:2'].metadata.pivotTableId, undefined)
  assert.equal(pivot.generatedCellKeys.length, 8)
  const studio = new apiModule.OfficeStudio({ workbook: model })
  try {
    const workbook = apiModule.FOffice.newAPI(studio).getActiveWorkbook()
    const opened = workbook.getPivotTableById(pivot.id)
    assert.deepEqual(opened.drillDown(1, 1).rows, [['A', 5]])
    workbook.getSheetByName('Data').getRange('B2').setValue(11)
    await opened.refresh()
    assert.deepEqual(opened.getData()[1], ['A', 11])
    assert.equal(workbook.getSheetByName('Report').getRange('C1').getValue(), 'Adjacent')
    workbook.undo()
    assert.deepEqual(opened.getData()[1], ['A', 5])
  } finally { studio.dispose() }
})

test('creates and renders a pivot with row, column, value fields and grand totals', async () => {
  const { studio, workbook, source, target } = setup()
  const rendered = []
  const subscription = apiModule.FOffice.newAPI(studio).addEvent('PivotTableRendered', (event) => rendered.push(event))
  const pivot = await addBasicPivot(workbook, source, target)

  assert.deepEqual(pivot.getSourceFieldsInfo().map((field) => field.fieldName), ['Region', 'Quarter', 'Sales'])
  assert.deepEqual(pivot.getFieldIdsByArea('row'), ['0'])
  assert.deepEqual(pivot.getFieldIdsByArea('column'), ['1'])
  assert.deepEqual(pivot.getFieldIdsByArea('value'), ['2'])
  assert.deepEqual(pivot.getData(), [
    ['Sales', 'Quarter', null, null],
    ['Region', 'Q1', 'Q2', 'Grand total'],
    ['East', 100, 150, 250],
    ['West', 80, 120, 200],
    ['Grand total', 180, 270, 450],
  ])
  assert.equal(workbook.getPivotTableByCell(target.getSheetId(), 2, 1)?.getPivotTableId(), pivot.getPivotTableId())
  assert.equal(target.getPivotTableByCell(2, 1)?.getPivotTableId(), pivot.getPivotTableId())
  assert.ok(rendered.length >= 3)
  subscription.dispose()
  studio.dispose()
})

test('supports label filtering, sorting, value settings, refresh and drill down', async () => {
  const { studio, officeApi, workbook, source, target } = setup()
  const pivot = await addBasicPivot(workbook, source, target)
  await pivot.setLabelManualFilter('0', ['West'])
  await pivot.setLabelSort('0', { type: 'descending' })
  await pivot.setFieldSetting('2', { displayName: 'Total Sales', subtotalType: 'sum', format: '$#,##0' })
  assert.equal(pivot.getData()[2][0], 'West')
  assert.equal(pivot.getData()[2][1], 80)
  assert.equal(pivot.getData()[2][2], 120)
  const detail = pivot.drillDown(2, 1)
  assert.deepEqual(detail.headers, ['Region', 'Quarter', 'Sales'])
  assert.deepEqual(detail.rows, [['West', 'Q1', 80]])
  const beforeRevision = studio.getWorkbookModel(workbook.getId()).pivotTables[0].revision
  await pivot.refresh()
  assert.ok(studio.getWorkbookModel(workbook.getId()).pivotTables[0].revision > beforeRevision)
  assert.equal(officeApi.getPivotTableByCell(workbook.getId(), target.getSheetId(), 2, 1)?.getPivotTableId(), pivot.getPivotTableId())
  studio.dispose()
})

test('pivot panel field sorting is applied, persisted through history, and cleared when the field changes area', async () => {
  const { studio, workbook, source, target } = setup()
  const model = studio.getWorkbookModel(workbook.getId())
  const draft = pivotPanelState.createPivotPanelDraft(model, source.getSheetId(), 'A1:C5')
  draft.targetSheetId = target.getSheetId()
  draft.fields.find(field => field.fieldId === '0').area = 'row'
  draft.fields.find(field => field.fieldId === '0').sort = 'descending'
  draft.fields.find(field => field.fieldId === '2').area = 'value'

  const input = pivotPanelState.preparePivotPanelInput(model, draft, 'pivot-panel-sort')
  await studio.executeCommand(pivotPanelState.CONFIGURE_PIVOT_COMMAND, input)
  let pivot = studio.getWorkbookModel(workbook.getId()).pivotTables[0]
  assert.equal(pivot.fields.find(field => field.id === '0').sort, 'descending')
  assert.equal(target.getRange('E2').getValue(), 'West')

  workbook.undo()
  assert.equal(studio.getWorkbookModel(workbook.getId()).pivotTables.length, 0)
  workbook.redo()
  pivot = studio.getWorkbookModel(workbook.getId()).pivotTables[0]
  assert.equal(pivot.fields.find(field => field.id === '0').sort, 'descending')

  const reopenedDraft = pivotPanelState.createPivotPanelDraft(studio.getWorkbookModel(workbook.getId()), source.getSheetId(), 'A1:C5', 'pivot-panel-sort')
  assert.equal(reopenedDraft.fields.find(field => field.fieldId === '0').sort, 'descending')
  reopenedDraft.fields.find(field => field.fieldId === '0').area = 'filter'
  await studio.executeCommand(pivotPanelState.CONFIGURE_PIVOT_COMMAND, pivotPanelState.preparePivotPanelInput(studio.getWorkbookModel(workbook.getId()), reopenedDraft, 'pivot-panel-sort'))
  assert.equal(studio.getWorkbookModel(workbook.getId()).pivotTables[0].fields.find(field => field.id === '0').sort, undefined)
  studio.dispose()
})

test('pivot aggregation functions follow numeric cell types and apply value formats to generated cells', async () => {
  const { studio, workbook, source, target } = setup()
  source.getRange('D1:D6').setValues([
    ['Measure'],
    [2],
    [3],
    ['7'],
    [true],
    [null],
  ])
  const model = studio.getWorkbookModel(workbook.getId())
  const pivot = pivotEngine.createPivotTable(model, {
    unitId: model.id,
    subUnitId: source.getSheetId(),
    sheetName: source.getSheetName(),
    range: { startRow: 0, startColumn: 3, endRow: 5, endColumn: 3 },
  }, { unitId: model.id, subUnitId: target.getSheetId(), row: 0, col: 0 }, 'pivot-aggregations')
  pivot.fields = [{ id: '0', sourceColumn: 3, name: 'Measure', area: 'value', position: 0, aggregation: 'count' }]
  pivotEngine.refreshPivotTable(model, pivot)
  const output = pivot.outputRange
  assert.ok(output)
  const values = () => pivotEngine.pivotOutputValues(model, pivot).flat().filter(value => typeof value === 'number')
  assert.deepEqual(values(), [4])

  const expected = new Map([
    ['countNums', 2], ['sum', 5], ['average', 2.5], ['product', 6], ['min', 2], ['max', 3],
    ['stdDev', Math.sqrt(0.5)], ['var', 0.5], ['stdDevp', 0.5], ['varp', 0.25],
  ])
  for (const [aggregation, result] of expected) {
    pivot.fields[0].aggregation = aggregation
    pivotEngine.refreshPivotTable(model, pivot)
    assert.equal(values()[0], result, `${aggregation} aggregation`)
  }
  pivot.fields[0].aggregation = 'sum'
  pivot.fields[0].format = '$#,##0.00'
  pivotEngine.refreshPivotTable(model, pivot)
  const targetModel = model.sheets.find(sheet => sheet.id === target.getSheetId())
  const generated = pivot.generatedCellKeys.map(key => targetModel.cells[key])
  assert.ok(generated.some(cell => cell.style.numberFormat === '$#,##0.00'))
  studio.dispose()
})

test('linked pivot charts follow pivot fields and filtering, and become available again after same-id restoration', async () => {
  const { studio, workbook, source, target } = setup()
  const pivot = await addBasicPivot(workbook, source, target)
  const chart = await pivot.insertChart(pivot.newChart('line').setPosition('F2').setSize(480, 300).setTitle('Sales by region').build())
  assert.equal(workbook.save().charts[0].pivotTableId, pivot.getPivotTableId())
  assert.deepEqual(chart.getData().categories, ['East', 'West'])
  assert.deepEqual(chart.getData().series.map((series) => series.values), [[100, 80], [150, 120]])
  assert.deepEqual(chart.getData().series.map((series) => series.name), ['Q1 · Sales', 'Q2 · Sales'])
  await chart.update({ type: 'bar', title: 'Filtered sales', position: { x: 720, y: 48 }, legend: { visible: false, position: 'top' } })
  assert.equal(chart.getInfo().type, 'bar')
  assert.equal(chart.getInfo().title, 'Filtered sales')
  assert.deepEqual(chart.getInfo().position, { x: 720, y: 48 })
  assert.deepEqual(chart.getInfo().legend, { visible: false, position: 'top' })
  await chart.update({ type: 'line', title: 'Sales by region', position: { x: 480, y: 24 }, legend: { visible: true, position: 'bottom' } })
  await pivot.setLabelManualFilter('0', ['West'])
  assert.deepEqual(chart.getData().categories, ['West'])
  assert.deepEqual(chart.getData().series.map((series) => series.values), [[80], [120]])
  source.getRange('C5').setValue(130)
  await pivot.refresh()
  assert.deepEqual(chart.getData().series.map((series) => series.values), [[80], [130]])
  await pivot.updateValuePosition('row')
  assert.deepEqual(pivot.getData()[2], ['West', 80, 130, 210])
  assert.deepEqual(chart.getData().categories, ['West'])
  assert.deepEqual(chart.getData().series.map((series) => series.values), [[80], [130]])
  await pivot.updateValuePosition('column')

  const movedTarget = workbook.insertSheet('Moved pivot')
  await source.setName('Renamed source')
  const model = studio.getWorkbookModel(workbook.getId())
  const draft = pivotPanelState.createPivotPanelDraft(model, source.getSheetId(), 'A1:C5', pivot.getPivotTableId())
  draft.targetSheetId = movedTarget.getSheetId()
  draft.targetAddress = 'H6'
  await studio.executeCommand(pivotPanelState.CONFIGURE_PIVOT_COMMAND, pivotPanelState.preparePivotPanelInput(model, draft, pivot.getPivotTableId()))
  assert.deepEqual(chart.getData().categories, ['West'])
  assert.deepEqual(chart.getData().series.map((series) => series.values), [[80], [130]])

  const current = studio.getWorkbookModel(workbook.getId())
  const view = toExcelWorkbookView(current)
  const exported = applyExcelWorkbookView(current, view)
  assert.equal(exported.pivotTables[0].id, pivot.getPivotTableId())
  assert.equal(exported.pivotTables[0].anchor.subUnitId, movedTarget.getSheetId())
  assert.deepEqual(chartEngine.readChartData(exported, exported.charts.find((item) => item.id === chart.getChartId())).categories, ['West'])
  const chartId = chart.getChartId()
  await pivot.remove()
  assert.throws(() => chart.getData(), error => error.code === 'COMPUTE_INVALID_INPUT' && /源数据或输出/.test(error.message))
  workbook.undo()
  assert.deepEqual(target.getChartById(chartId).getData().categories, ['West'])
  studio.dispose()
})

test('rejects pivot output conflicts and records pivot operations in workbook history', async () => {
  const { studio, workbook, source, target } = setup()
  target.getRange('A1').setValue('occupied')
  await assert.rejects(() => addBasicPivot(workbook, source, target), /overlaps existing content/)
  target.getRange('A1').clear()
  const pivot = await addBasicPivot(workbook, source, target)
  assert.ok(pivot)
  await pivot.removeField('0')
  assert.equal(pivot.getFieldIdsByArea('row').length, 0)
  workbook.undo()
  assert.equal(workbook.getPivotTables()[0].getFieldIdsByArea('row').length, 1)
  workbook.redo()
  assert.equal(workbook.getPivotTables()[0].getFieldIdsByArea('row').length, 0)
  studio.dispose()
})

