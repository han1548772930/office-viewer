import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createCell, createBlankDocument } from '../src/domain/model.ts'
import { drawingAffineFromFrame } from '../src/domain/drawing-affine.ts'
import { createDocumentChartGridWorkbook, readDocumentChartGridWorkbook } from '../src/features/document/charts/document-chart-grid.ts'
import { normalizeDocumentCharts, setDocumentChartAtom } from '../src/features/document/charts/document-chart-model.ts'
import { documentChartReplacementPatch } from '../src/features/document/charts/document-chart-settings.ts'
import { planWorkbookAxisStructureCommand } from '../src/features/sheet-workbench/sheet-axis-structure-command.ts'
import { recalculateWorkbookFormulas } from '../src/features/formula/formula-engine.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'

function chartAndDocument() {
  const model = createBlankDocument()
  model.id = 'grid-document'
  const block = model.blocks[0], run = block.runs[0]
  setDocumentChartAtom(run, 'grid-chart')
  const [chart] = normalizeDocumentCharts([{
    id: 'grid-chart', type: 'column', revision: 0, categoryField: 0, valueFields: [1],
    data: { fields: ['Date', 'Total', 'Source'], records: [[1, 0.25, 0.125], [null, null, null], [3, false, '']],
      formattedRecords: [['1904-01-02', '25,0 %', null], [null, null, null], [null, null, null]], date1904: true,
      cells: { '1:0': { numberFormat: 'yyyy-mm-dd' }, '1:1': { formula: '=C2*2', cachedDataType: 'number', numberFormat: '0.0%' } } },
    geometry: drawingAffineFromFrame({ left: 0, top: 0, width: 360, height: 220 }),
    placement: { anchor: { paragraphId: block.id, runId: run.id }, wrappingStyle: 'inline' },
    seriesToCategory: { 1: [0] }, options: { series: { 1: { nameField: 2, dataPoints: { 2: { color: '#ff0000' } } } } },
    legend: { visible: true, position: 'bottom' }, xAxis: { scaleType: 'linear' }, yAxis: { scaleType: 'linear' },
  }], model)
  model.charts = [chart]
  return { model, chart }
}

test('a chart grid keeps sparse scalars, source display, date system and trailing blank records', () => {
  const { chart } = chartAndDocument()
  const workbook = createDocumentChartGridWorkbook(chart.data, 'temp-chart')
  const [sheet] = workbook.sheets
  assert.equal(sheet.rowCount, 4)
  assert.equal(sheet.cells['2:1'], undefined)
  assert.equal(sheet.cells['3:2'].value, '')
  assert.equal(sheet.cells['1:1'].formula, '=C2*2')
  assert.equal(sheet.cells['1:1'].display, '25,0 %')
  assert.deepEqual(readDocumentChartGridWorkbook(chart, workbook, sheet.id, 'en-US').data, chart.data)

  sheet.cells['1:2'] = createCell(1, 2, 0.2)
  const result = recalculateWorkbookFormulas(workbook).workbook
  const edited = readDocumentChartGridWorkbook(chart, result, sheet.id, 'en-US').data
  assert.equal(edited.records[0][1], 0.4)
  assert.equal(edited.formattedRecords[0][1], '40.0%')
  assert.equal(edited.formattedRecords[0][0], '1904-01-02')
  assert.deepEqual(edited.cells['1:1'], chart.data.cells['1:1'])
  assert.deepEqual(chart.data.records[0], [1, 0.25, 0.125])
})

test('normal Sheet axis edits move chart bindings and retain empty rows and columns', () => {
  const { chart } = chartAndDocument()
  const workbook = createDocumentChartGridWorkbook(chart.data, 'temp-axis')
  const sheetId = workbook.activeSheetId
  const result = planWorkbookAxisStructureCommand(workbook, sheetId, [
    { axis: 'column', kind: 'move', start: 2, count: 1, destination: 0 },
    { axis: 'column', kind: 'insert', start: 1, count: 1 },
    { axis: 'row', kind: 'move', start: 3, count: 1, destination: 1 },
  ])
  const edited = readDocumentChartGridWorkbook(chart, result.workbook, sheetId, 'en-US')
  assert.deepEqual(edited.data.fields, ['Source', '', 'Date', 'Total'])
  assert.deepEqual(edited.data.records, [['', null, 3, false], [0.125, null, 1, 0.25], [null, null, null, null]])
  assert.equal(edited.categoryField, 2)
  assert.deepEqual(edited.valueFields, [3])
  assert.deepEqual(edited.seriesToCategory, { 3: [2] })
  assert.deepEqual(edited.options.series[3], { nameField: 0, dataPoints: { 0: { color: '#ff0000' } } })
  assert.equal(edited.data.cells['2:3'].formula, '=A3*2')
  const removed = planWorkbookAxisStructureCommand(result.workbook, sheetId, [{ axis: 'column', kind: 'delete', start: 3, count: 1 }])
  const withoutSeries = readDocumentChartGridWorkbook(chart, removed.workbook, sheetId, 'en-US')
  assert.deepEqual(withoutSeries.valueFields, [])
  assert.deepEqual(withoutSeries.options.series, {})
  assert.deepEqual(withoutSeries.seriesToCategory, {})
})

test('a changed grid commits via one document transaction and follows edit permissions', () => {
  const { model, chart } = chartAndDocument()
  const studio = new OfficeStudio({ document: model })
  const document = FOffice.newAPI(studio).getDocument(model.id)
  assert.ok(document)
  const workbook = createDocumentChartGridWorkbook(chart.data, 'grid-detached')
  const point = { blockId: model.blocks[0].id, offset: 0 }
  const selection = { anchor: point, focus: point }
  try {
    workbook.sheets[0].cells['1:2'] = createCell(1, 2, 0.5)
    const recalculated = recalculateWorkbookFormulas(workbook).workbook
    const edited = readDocumentChartGridWorkbook(chart, recalculated, workbook.activeSheetId, 'en-US')
    const pending = documentChartReplacementPatch(chart, edited)
    const history = studio.editor.history.units[model.id]
    assert.equal(history.undo.length, 0)
    assert.deepEqual(document.getModel().charts[0].data, chart.data)
    assert.equal(document.executeCommand({ id: 'doc.command.update-chart', chartId: chart.id, patch: pending }, selection).changed, true)
    assert.equal(history.undo.length, 1)
    assert.equal(document.getModel().charts[0].data.records[0][1], 1)
    document.undo()
    assert.deepEqual(document.getModel().charts[0].data, chart.data)
    document.redo()
    assert.deepEqual(document.getModel().charts[0].data.cells, edited.data.cells)
    document.setPermissionRules([{ id: 'no-edit', scope: 'entity', targetId: chart.id, action: 'edit', effect: 'deny' }])
    const baseline = history.undo.length
    assert.throws(() => document.executeCommand({ id: 'doc.command.update-chart', chartId: chart.id, patch: { data: chart.data } }, selection))
    assert.equal(history.undo.length, baseline)
    assert.equal(document.getModel().charts[0].data.records[0][1], 1)
  } finally { studio.dispose() }
})
