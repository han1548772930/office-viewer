// Deferred drafts: execute in the final unified validation stage.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createCell } from '../src/domain/model.ts'
import { createSheetRangeProtectionRule, createWorksheetProtectionRule } from '../src/features/sheet-protection/range-protection.ts'
import { readPivotChartMenuSource } from '../src/features/pivot/services/pivot-chart-menu-source.ts'
import { createSheetPivotTableInsertDraft, prepareSheetPivotTableInsert, sheetPivotChartInsertPosition,
  sheetPivotChartMenuInfo, SHEET_PIVOT_CHART_INSERT_SIZE } from '../src/features/pivot/services/sheet-pivot-chart-ui.ts'
import { pivotChartUIIds as ids, pivotChartUIRange as range, pivotChartUIWorkbook } from './fixtures/pivot-chart-ui-fixture.js'

const copy = value => JSON.parse(JSON.stringify(value))
const sourceInfo = () => ({ unitId: ids.unit, subUnitId: ids.source, sheetName: 'Data',
  range: { startRow: 2, endRow: 6, startColumn: 3, endColumn: 7 } })
const draft = (extra = {}) => ({ sourceReference: "'Data'!D3:H7", positionType: 'new', positionReference: '', ...extra })

test('menu source keeps the last selected range rather than a union or the first range', () => {
  const workbook = pivotChartUIWorkbook({ existing: false }), first = { startRow: 0, endRow: 0, startCol: 0, endCol: 0 }
  const result = readPivotChartMenuSource(workbook, ids.source, { ranges: [first, range], primary: { row: 2, column: 3 } })
  assert.deepEqual(result.range, range); assert.deepEqual(result.sourceRangeInfo, sourceInfo()); assert.equal(result.pivotTable, undefined)
  result.range.startRow = 99; result.sourceRangeInfo.range.startColumn = 99
  assert.equal(range.startRow, 2); assert.equal(range.startCol, 3)
})

test('the primary cell determines an existing report, independently of range bounds and drawing selection', () => {
  const workbook = pivotChartUIWorkbook(), report = workbook.pivotTables.find(item => item.id === ids.primary)
  const result = readPivotChartMenuSource(workbook, ids.host, { ranges: [range],
    primary: { row: report.outputRange.startRow, column: report.outputRange.startCol } })
  assert.equal(result.pivotTable, report); assert.deepEqual(result.range, range)
  assert.equal(readPivotChartMenuSource(workbook, ids.host, { ranges: [report.outputRange], primary: { row: 0, column: 0 } }).pivotTable, undefined)
})

test('missing sheets and chart sheets have no grid menu source', () => {
  const workbook = pivotChartUIWorkbook({ existing: false })
  assert.equal(readPivotChartMenuSource(workbook, ids.source, { ranges: [] }), undefined)
  assert.equal(readPivotChartMenuSource(workbook, 'missing', { ranges: [range] }), undefined)
  workbook.sheets[0].metadata = { hiddenState: 'veryHidden' }
  assert.equal(readPivotChartMenuSource(workbook, ids.source, { ranges: [range] }), undefined)
  workbook.sheets[0].metadata = { officeChartSheet: { version: 1, primaryChartId: 'drawing-only' } }
  assert.equal(readPivotChartMenuSource(workbook, ids.source, { ranges: [range] }), undefined)
})

test('single-cell insert drafts expand the continuous data source and preserve quoted sheet names', () => {
  const workbook = pivotChartUIWorkbook({ existing: false }), info = sourceInfo()
  info.range = { startRow: 3, endRow: 3, startColumn: 4, endColumn: 4 }
  workbook.sheets[0].name = "Data's source"
  assert.deepEqual(createSheetPivotTableInsertDraft({ source: workbook, sourceRangeInfo: info }),
    { sourceReference: "'Data''s source'!D3:H7", positionType: 'new', positionReference: '' })
})

test('an explicit multi-cell range stays selected and new-sheet placement is the default', () => {
  const workbook = pivotChartUIWorkbook({ existing: false }), info = sourceInfo()
  info.range.endColumn = 6
  assert.deepEqual(createSheetPivotTableInsertDraft({ source: workbook, sourceRangeInfo: info }), draft({ sourceReference: "'Data'!D3:G7" }))
  const plan = prepareSheetPivotTableInsert(workbook, ids.source, draft(), 'owner')
  assert.deepEqual(plan.source, sourceInfo()); assert.deepEqual(plan.sourceRange, range)
  assert.equal(plan.positionType, 'new'); assert.equal(plan.targetSheetId, undefined); assert.equal(plan.targetRange, undefined)
})

test('cross-sheet references resolve by name and existing placement uses its first cell', () => {
  const workbook = pivotChartUIWorkbook({ existing: false }), plan = prepareSheetPivotTableInsert(workbook, ids.source,
    draft({ positionType: 'existing', positionReference: "'Reports'!B10:D12" }), 'owner')
  assert.equal(plan.targetSheetId, ids.host)
  assert.deepEqual(plan.targetRange, { startRow: 9, endRow: 11, startCol: 1, endCol: 3 })
  assert.deepEqual(plan.source, sourceInfo())
  assert.equal(prepareSheetPivotTableInsert(workbook, ids.source,
    draft({ positionType: 'existing', positionReference: 'A10' }), 'owner').targetSheetId, ids.source)
})

for (const [sourceReference, message] of [['D3:H3', /标题行/], ['A1:B2', /为空/], ["'Missing'!D3:H7", /不可用/], ['XFE1:XFE2', /范围|区域|越界|列/]]) {
  test(`source ${sourceReference} rejects unavailable or insufficient source data`, () => {
    assert.throws(() => prepareSheetPivotTableInsert(pivotChartUIWorkbook({ existing: false }), ids.source, draft({ sourceReference }), 'owner'), message)
  })
}

test('sparse cell presence follows the source matrix rather than requiring a nonempty displayed value', () => {
  const workbook = pivotChartUIWorkbook({ existing: false })
  workbook.sheets[0].cells['0:0'] = createCell(0, 0, null)
  assert.deepEqual(prepareSheetPivotTableInsert(workbook, ids.source, draft({ sourceReference: 'A1:A2' }), 'owner').sourceRange,
    { startRow: 0, endRow: 1, startCol: 0, endCol: 0 })
})

test('same-sheet overlapping destinations reject before the content command', () => {
  const workbook = pivotChartUIWorkbook({ existing: false })
  for (const positionReference of ['D3', 'H7:J8', 'C2:D3']) assert.throws(() => prepareSheetPivotTableInsert(workbook,
    ids.source, draft({ positionType: 'existing', positionReference }), 'owner'), /重叠/)
})

test('structure protection blocks new sheets while permitted existing destinations stay usable', () => {
  const workbook = pivotChartUIWorkbook({ existing: false }); workbook.nativeProtection = { flags: { structure: true } }
  assert.throws(() => prepareSheetPivotTableInsert(workbook, ids.source, draft(), 'owner'), /结构保护/)
  assert.equal(prepareSheetPivotTableInsert(workbook, ids.source,
    draft({ positionType: 'existing', positionReference: "'Reports'!B10" }), 'owner').targetSheetId, ids.host)
})

test('source read permission and actual destination edit permission are independently enforced', () => {
  const workbook = pivotChartUIWorkbook({ existing: false }), source = workbook.sheets[0], target = workbook.sheets[1]
  source.rangeProtectionRules = [createSheetRangeProtectionRule({ editState: 'onlyMe',
    viewState: 'noOneElseCanView', allowedUserIds: [] }, [copy(range)], 'peer')]
  assert.throws(() => prepareSheetPivotTableInsert(workbook, ids.source, draft(), 'owner'), /查看/)
  source.rangeProtectionRules = []
  target.worksheetProtection = createWorksheetProtectionRule({ editState: 'onlyMe', viewState: 'othersCanView', allowedUserIds: [] }, 'peer')
  assert.throws(() => prepareSheetPivotTableInsert(workbook, ids.source,
    draft({ positionType: 'existing', positionReference: "'Reports'!B10" }), 'owner'), /编辑/)
})

test('the fixed default chart shape is column, right legend and 468 by 369 with independent source data', () => {
  const input = { sourceRangeInfo: sourceInfo() }, info = sheetPivotChartMenuInfo(input)
  assert.equal(info.type, 'column'); assert.equal(info.title, ''); assert.deepEqual(info.legend, { visible: true, position: 'right' })
  assert.deepEqual(info.size, { width: 468, height: 369 }); assert.deepEqual(SHEET_PIVOT_CHART_INSERT_SIZE, info.size)
  assert.deepEqual(info.position, { x: 200, y: 200 }); assert.equal(info.source.kind, 'range')
  info.source.sourceRangeInfo.range.startRow = 99; assert.equal(input.sourceRangeInfo.range.startRow, 2)
  const reference = { unitId: ids.unit, subUnitId: ids.host, pivotTableId: ids.primary }
  const linked = sheetPivotChartMenuInfo(input, reference); assert.deepEqual(linked.source, { kind: 'pivotTable', pivotTableRef: reference })
  linked.source.pivotTableRef.subUnitId = ids.other; assert.equal(reference.subUnitId, ids.host)
})

test('insertion centers in the logical visible area, rounds and clamps without dividing scroll twice', () => {
  assert.deepEqual(sheetPivotChartInsertPosition({ width: 1000, height: 700, scrollLeft: 120, scrollTop: 60, zoom: 2 }), { x: 65, y: 14 })
  assert.deepEqual(sheetPivotChartInsertPosition({ width: 100, height: 100, scrollLeft: 0, scrollTop: 0, zoom: 1 }), { x: 0, y: 0 })
  assert.deepEqual(sheetPivotChartInsertPosition({ width: 1000, height: 700, scrollLeft: 120, scrollTop: 60, zoom: 0 }), { x: 200, y: 200 })
  assert.deepEqual(sheetPivotChartInsertPosition({ width: 0, height: 0, scrollLeft: NaN, scrollTop: 0, zoom: 1 }), { x: 200, y: 200 })
})
