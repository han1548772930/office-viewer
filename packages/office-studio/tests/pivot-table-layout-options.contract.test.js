// Deferred drafts: execute during the final unified validation stage.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createBlankSheet, createCell } from '../src/domain/model.ts'
import { applyPivotCalculation, calculatePivotReport, createPivotTable, pivotDrillDown, setPivotDateGroupingMode,
  setPivotField, setPivotOptions } from '../src/features/pivot/services/pivot-engine.ts'
import { assertPivotTableLayoutOptions, pivotTablePageLayout } from '../src/features/pivot/services/pivot-table-layout-options.ts'
import { preparePivotTableCellPresentation } from '../src/features/pivot/services/pivot-table-cell-style.ts'
import { FGenericPivotTable } from '../src/features/pivot/services/generic-pivot-table.ts'
import { normalizePivotAxisOutput } from '../src/features/pivot/services/pivot-axis-output-normalization.ts'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { readOwnedPivotChartSource, readPivotChartSource } from '../src/features/charts/chart-pivot-data.ts'

const records = [
  ['Region', 'Item', 'Year', 'Quarter', 'Amount', 'Date', 'Filter B', 'Filter C', 'Filter D', 'Filter E'],
  ['North', 'A', 2024, 'Q1', 10, '2026-01-01', 'B', 'C', 'D', 'E'],
  ['North', 'B', 2024, 'Q2', 20, '2026-02-01', 'B', 'C', 'D', 'E'],
  ['South', 'C', 2025, 'Q1', 30, '2026-03-01', 'B', 'C', 'D', 'E'],
]
function fixture() {
  const workbook = createBlankWorkbook(), source = workbook.sheets[0], host = createBlankSheet('Report')
  workbook.id = 'layout-workbook'; source.id = 'data'; source.name = 'Data'; host.id = 'report'
  workbook.sheets.push(host); workbook.activeSheetId = host.id
  records.forEach((row, index) => row.forEach((value, column) => {
    source.cells[`${index + 2}:${column + 3}`] = createCell(index + 2, column + 3, value)
  }))
  const report = createPivotTable(workbook, { unitId: workbook.id, subUnitId: source.id, sheetName: source.name,
    range: { startRow: 2, endRow: 5, startColumn: 3, endColumn: 12 } }, { unitId: workbook.id, subUnitId: host.id, row: 8, col: 1 }, 'layout-report')
  for (const [column, area] of [[0, 'row'], [1, 'row'], [2, 'column'], [3, 'column'], [4, 'value']])
    setPivotField(workbook, report, column, area, undefined, 'deferred')
  setPivotOptions(workbook, report, { showRowGrandTotal: false, showColGrandTotal: false, showRowSubtotals: false,
    showColSubtotals: false, layout: 'tabular' }, 'deferred')
  return { workbook, report, source, host }
}

test('five page fields wrap in both directions with two cells and a separator', () => {
  const f = fixture()
  for (let column = 5; column < 10; column++) setPivotField(f.workbook, f.report, column, 'filter', undefined, 'deferred')
  for (const [over, rows, columns, coordinates] of [
    [false, 2, 8, [[0, 0], [1, 0], [0, 3], [1, 3], [0, 6]]],
    [true, 3, 5, [[0, 0], [0, 3], [1, 0], [1, 3], [2, 0]]],
  ]) {
    const page = pivotTablePageLayout(f.report.fields, { ...f.report.options, pageWrap: 2, pageOverThenDown: over })
    assert.equal(page.rows, rows); assert.equal(page.columns, columns)
    assert.deepEqual(page.fields.map(item => [item.row, item.column]), coordinates)
  }
  assert.deepEqual(pivotTablePageLayout([], f.report.options), { rows: 0, columns: 0, fields: [] })
})

test('page filters shift actual aggregates, format keys, drill-down and row coordinates together', () => {
  const f = fixture(), before = calculatePivotReport(f.workbook, f.report), sourceBefore = JSON.stringify(f.source.cells)
  for (let column = 5; column < 10; column++) setPivotField(f.workbook, f.report, column, 'filter', undefined, 'deferred')
  setPivotOptions(f.workbook, f.report, { pageWrap: 2, pageOverThenDown: false }, 'deferred')
  f.report.fields.find(field => field.area === 'value').format = '0.00'
  const output = calculatePivotReport(f.workbook, f.report), offset = 3
  assert.equal(output.headerRows, before.headerRows + offset)
  assert.equal(output.values[0][0], 'Date'); assert.equal(output.values[1][0], 'Filter B')
  assert.equal(output.values[0][3], 'Filter C'); assert.equal(output.values[1][3], 'Filter D'); assert.equal(output.values[0][6], 'Filter E')
  assert.ok(output.values[2].every(value => value === null))
  assert.deepEqual(output.values.slice(offset).map(row => row.slice(0, before.values[0].length)), before.values)
  assert.deepEqual(output.columnAxis, before.columnAxis)
  assert.deepEqual(output.rowAxis.map(row => ({ ...row, index: row.index - offset })), before.rowAxis)
  for (const [key, entry] of Object.entries(before.drillDownMap)) {
    const [row, column] = key.split(':').map(Number)
    assert.deepEqual(output.drillDownMap[`${row + offset}:${column}`], entry)
    assert.equal(output.numberFormats[`${row + offset}:${column}`], '0.00')
  }
  applyPivotCalculation(f.workbook, f.report, output)
  assert.deepEqual(pivotDrillDown(f.workbook, f.report, output.rowAxis[0].index, output.columnAxis[0].index).rows, [records[1]])
  assert.equal(JSON.stringify(f.source.cells), sourceBefore)
  assert.equal(f.host.cells['8:1'].metadata.pivotPageFieldId, f.report.fields.find(field => field.area === 'filter').id)
})

test('column repetition fills branches while a leaf spanning several measures stays single', () => {
  const f = fixture()
  setPivotField(f.workbook, f.report, 4, 'value', undefined, 'deferred', null)
  const initial = calculatePivotReport(f.workbook, f.report), first = initial.columnAxis[0].index, next = initial.columnAxis[1].index
  assert.equal(initial.values[1][first], 2024); assert.equal(initial.values[1][next], null)
  assert.equal(initial.values[2][first], 'Q1'); assert.equal(initial.values[2][next], null)
  setPivotOptions(f.workbook, f.report, { repeatColLabels: true }, 'deferred')
  const repeated = calculatePivotReport(f.workbook, f.report)
  assert.equal(repeated.values[1][next], 2024); assert.equal(repeated.values[2][next], null)
  assert.deepEqual(repeated.values.slice(repeated.headerRows), initial.values.slice(initial.headerRows))
  assert.deepEqual(repeated.drillDownMap, initial.drillDownMap)
})

test('outline honors top and bottom subtotals while compact remains at the top', () => {
  const f = fixture()
  setPivotOptions(f.workbook, f.report, { showRowSubtotals: true, layout: 'outline', rowSubtotalPosition: 'top' }, 'deferred')
  const top = calculatePivotReport(f.workbook, f.report)
  assert.equal(top.rowAxis[0].kind, 'subtotal'); assert.deepEqual(top.rowAxis[0].labels, ['North'])
  setPivotOptions(f.workbook, f.report, { rowSubtotalPosition: 'bottom' }, 'deferred')
  const bottom = calculatePivotReport(f.workbook, f.report)
  assert.equal(bottom.rowAxis[0].kind, 'detail'); assert.equal(bottom.rowAxis[2].kind, 'subtotal')
  const subtotals = output => output.rowAxis.filter(row => row.kind === 'subtotal').map(row => ({ labels: row.labels, values: output.values[row.index] }))
  assert.deepEqual(subtotals(bottom), subtotals(top))
  setPivotOptions(f.workbook, f.report, { layout: 'compact' }, 'deferred')
  assert.equal(calculatePivotReport(f.workbook, f.report).rowAxis[0].kind, 'subtotal')
})

test('invalid public options refuse the change and cached calculations validate the same parameters', () => {
  const f = fixture(), initial = JSON.stringify(f.report)
  for (const options of [{ pageWrap: 0 }, { pageWrap: 1.5 }, { pageWrap: 1_048_577 }, { pageWrap: '2' },
    { repeatColLabels: 1 }, { pageOverThenDown: 'true' }, { rowSubtotalPosition: 'middle' }]) {
    assert.throws(() => assertPivotTableLayoutOptions(options))
    assert.throws(() => setPivotOptions(f.workbook, f.report, options, 'deferred'))
    assert.equal(JSON.stringify(f.report), initial)
  }
  f.report.options.pageWrap = 0
  assert.throws(() => calculatePivotReport(f.workbook, f.report), /pageWrap/)
})

test('changing date mode removes grouped captions and collapse state, retaining real date predicates', () => {
  const f = fixture()
  setPivotField(f.workbook, f.report, 5, 'filter', undefined, 'deferred')
  const field = f.report.fields.find(item => item.area === 'filter')
  Object.assign(field, { dateGroupType: 'month', selectedItems: ['2026-01'], groupedItems: ['2026-01'], partialItems: ['2026-02'],
    labelFilter: { operator: 'captionEqual', expected: '2026-01' }, recordSelection: { mode: 'exclude', values: [] },
    timelineDateRange: { startDate: 46_023, endDate: 46_113, useWholeDay: true } })
  f.report.collapseInfo = { [field.id]: true, [f.report.fields[0].id]: false }
  const otherFields = JSON.stringify(f.report.fields.filter(item => item.id !== field.id))
  setPivotDateGroupingMode(f.workbook, f.report, 'excelLike', 'deferred')
  const changed = f.report.fields.find(item => item.id === field.id)
  for (const key of ['dateGroupType', 'selectedItems', 'groupedItems', 'partialItems', 'labelFilter']) assert.equal(Object.hasOwn(changed, key), false)
  assert.deepEqual(changed.recordSelection, field.recordSelection); assert.deepEqual(changed.timelineDateRange, field.timelineDateRange)
  assert.equal(Object.hasOwn(f.report.collapseInfo, field.id), false)
  assert.equal(JSON.stringify(f.report.fields.filter(item => item.id !== field.id)), otherFields)
  assert.equal(f.report.dateGroupingMode, 'excelLike')
  const settled = JSON.stringify(f.report)
  setPivotDateGroupingMode(f.workbook, f.report, 'excelLike', 'deferred'); assert.equal(JSON.stringify(f.report), settled)
})

test('page cells, separators, corner, header and body use the fixed distinct presentation', () => {
  const f = fixture()
  setPivotField(f.workbook, f.report, 5, 'filter', undefined, 'deferred')
  const result = calculatePivotReport(f.workbook, f.report), presentation = preparePivotTableCellPresentation(f.report, result)
  assert.equal(presentation.style(0, 0).fill, '#f4f4f5'); assert.equal(presentation.style(0, 0).font, undefined)
  assert.equal(presentation.style(0, 0).border.top.color, '#b2b2b2')
  assert.deepEqual(presentation.style(1, 0), {})
  assert.equal(presentation.style(2, 0).fill, '#eceeff')
  assert.equal(presentation.style(2, result.columnAxis[0].index).fill, '#1d32e9')
  assert.equal(presentation.style(2, result.columnAxis[0].index).font.color, '#ffffff')
  assert.equal(presentation.style(result.rowAxis[0].index, 0).fill, '#f4f4f5')
  assert.equal(presentation.style(result.rowAxis[0].index, result.columnAxis[0].index).fill, undefined)
})

test('wide page filters keep their own headings and padding out of linked and owned chart records', () => {
  const { workbook, report } = fixture()
  for (let column = 5; column < 10; column++) setPivotField(workbook, report, column, 'filter', undefined, 'deferred')
  setPivotOptions(workbook, report, { pageWrap: 1, valuePosition: 'row' }, 'deferred')
  const output = calculatePivotReport(workbook, report)
  applyPivotCalculation(workbook, report, output)
  assert.equal(output.values[0].length, 14)
  const linked = readPivotChartSource(workbook, report.id, true, true)
  const owned = readOwnedPivotChartSource(workbook, report, true)
  assert.equal(linked.fields.length, 5)
  assert.deepEqual(linked.valueFields, [2, 3, 4])
  assert.deepEqual(linked.records.map(row => row.slice(0, 2)), [['North', 'A'], ['North', 'B'], ['South', 'C']])
  assert.deepEqual(linked.records.map((row, index) => row[index + 2]), [10, 20, 30])
  assert.deepEqual(linked.pivotAxis.recordRows, output.rowAxis)
  assert.deepEqual(linked.pivotAxis.valueColumns, output.columnAxis)
  assert.deepEqual(linked.worksheetCells[0][2], { row: report.anchor.row + output.headerRows, col: report.anchor.col + 2 })
  assert.deepEqual(owned.records, linked.records)
  assert.deepEqual(owned.formattedRecords, linked.formattedRecords)
  assert.deepEqual(owned.fields, linked.fields)
})

test('generic cubes retain their pure table shape with many page filters', () => {
  const generic = new FGenericPivotTable(records)
  generic.addFieldWithName('Region', 'row'); generic.addValueFieldWithName('Amount')
  const before = generic.getResultByCalculate()
  for (const name of records[0].slice(5)) generic.addFilterFieldWithName(name, { type: 3, list: [], isAll: true })
  generic.setOptions({ pageWrap: 1 })
  assert.deepEqual(generic.getResultByCalculate(), before)
  generic.setOptions({ pageWrap: 2, pageOverThenDown: true })
  assert.deepEqual(generic.getResultByCalculate(), before)
})

test('derived offsets normalize within the actual matrix bounds and never alias their source', () => {
  const f = fixture()
  setPivotField(f.workbook, f.report, 5, 'filter', undefined, 'deferred')
  const result = calculatePivotReport(f.workbook, f.report)
  applyPivotCalculation(f.workbook, f.report, result)
  assert.equal(f.report.axisOutput.headerRows, result.headerRows)
  const raw = structuredClone(f.report.axisOutput), normalized = normalizePivotAxisOutput(raw, f.report)
  assert.deepEqual(normalized, raw); normalized.rowAxis[0].labels[0] = 'Independent normalized label'
  assert.notEqual(normalized.rowAxis[0].labels[0], raw.rowAxis[0].labels[0])
  assert.deepEqual(normalizePivotAxisOutput({ headerRows: result.headerRows }, f.report),
    { headerRows: result.headerRows, rowAxis: [], columnAxis: [] })
  for (const headerRows of [-1, 1.5, '4', false, f.report.outputRange.endRow - f.report.outputRange.startRow + 2])
    assert.equal(normalizePivotAxisOutput({ ...raw, headerRows }, f.report), undefined)
  const invalid = structuredClone(raw); invalid.rowAxis[0].index = result.values.length
  assert.equal(normalizePivotAxisOutput(invalid, f.report), undefined)
  const beforeData = structuredClone(raw); beforeData.rowAxis[0].index = result.headerRows - 1
  assert.equal(normalizePivotAxisOutput(beforeData, f.report), undefined)
  const repeated = structuredClone(raw); repeated.rowAxis.push(structuredClone(raw.rowAxis[0]))
  assert.equal(normalizePivotAxisOutput(repeated, f.report), undefined)
  const reversed = structuredClone(raw); reversed.rowAxis.reverse(); reversed.columnAxis.reverse()
  assert.deepEqual(normalizePivotAxisOutput(reversed, f.report), raw)
  const tooManyMembers = structuredClone(raw), fieldId = f.report.fields.find(field => field.area === 'row').id
  tooManyMembers.rowAxis[0].fieldMembers[fieldId] = Array.from({ length: f.report.source.range.endRow - f.report.source.range.startRow + 1 }, () => 'North')
  assert.equal(normalizePivotAxisOutput(tooManyMembers, f.report), undefined)
  for (const outputRange of [{ ...f.report.outputRange, endCol: 16_384 }, { ...f.report.outputRange, endRow: 1_048_576 },
    { ...f.report.outputRange, startRow: f.report.outputRange.endRow + 1 }]) {
    assert.equal(normalizePivotAxisOutput(raw, { ...f.report, outputRange }), undefined)
  }
  const legacy = structuredClone(raw); delete legacy.headerRows
  assert.equal(Object.hasOwn(normalizePivotAxisOutput(legacy, f.report), 'headerRows'), false)
  const view = toExcelWorkbookView(f.workbook), report = view.pivotTables.find(item => item.id === f.report.id)
  report.axisOutput.rowAxis[0].labels[0] = 'Independent view label'
  assert.notEqual(report.axisOutput.rowAxis[0].labels[0], f.report.axisOutput.rowAxis[0].labels[0])
})
