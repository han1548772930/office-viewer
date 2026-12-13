// Deferred drafts: execute in the final unified validation stage.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { canPickSheetPivotTableRange, sheetPivotTablePickedReference, sheetPivotTableRangeGuide,
  sheetPivotTableReferenceSheet } from '../src/features/pivot/services/sheet-pivot-table-range-pick.ts'
import { createSheetRangeProtectionRule } from '../src/features/sheet-protection/range-protection.ts'
import { pivotChartUIIds as ids, pivotChartUIWorkbook } from './fixtures/pivot-chart-ui-fixture.js'

const data = { startRow: 2, endRow: 6, startCol: 3, endCol: 7 }, target = { startRow: 9, endRow: 9, startCol: 1, endCol: 1 }
const copy = value => JSON.parse(JSON.stringify(value))

test('a single picked range includes the real escaped sheet name and leaves all workbook state unchanged', () => {
  const workbook = pivotChartUIWorkbook({ existing: false }), source = workbook.sheets[0]
  source.name = "报表 '来源'"
  const initial = copy(workbook)
  assert.equal(sheetPivotTablePickedReference(workbook, ids.source, data, 'sourceReference', 'owner'), "'报表 ''来源'''!D3:H7")
  assert.equal(sheetPivotTablePickedReference(workbook, ids.host, target, 'positionReference', 'owner'), "'Reports'!B10")
  assert.deepEqual(copy(workbook), initial)
})

test('range highlighting is limited to the displayed source and preserves one cross-sheet reference', () => {
  const workbook = pivotChartUIWorkbook({ existing: false })
  assert.deepEqual(sheetPivotTableRangeGuide(workbook, ids.source, "'Data'!D3:H7", 'sourceReference', 'owner'), data)
  assert.equal(sheetPivotTableRangeGuide(workbook, ids.host, "'Data'!D3:H7", 'sourceReference', 'owner'), undefined)
  assert.deepEqual(sheetPivotTableRangeGuide(workbook, ids.host, 'B10', 'positionReference', 'owner'), target)
  assert.equal(sheetPivotTableRangeGuide(workbook, ids.source, 'D3:H7,J3:J7', 'sourceReference', 'owner'), undefined)
  assert.equal(sheetPivotTableReferenceSheet(workbook, ids.source, "'Reports'!B10"), ids.host)
  assert.equal(sheetPivotTableReferenceSheet(workbook, ids.source, "'Missing'!A1"), ids.source)
  assert.equal(sheetPivotTableReferenceSheet(workbook, ids.source, 'invalid'), ids.source)
})

test('source visibility and destination editability apply to the actual picked region', () => {
  const workbook = pivotChartUIWorkbook({ existing: false }), source = workbook.sheets[0], destination = workbook.sheets[1]
  source.rangeProtectionRules = [createSheetRangeProtectionRule({ editState: 'onlyMe',
    viewState: 'noOneElseCanView', allowedUserIds: [] }, [copy(data)], 'peer')]
  assert.equal(canPickSheetPivotTableRange(workbook, ids.source, data, 'sourceReference', 'owner'), false)
  assert.equal(sheetPivotTableRangeGuide(workbook, ids.source, "'Data'!D3:H7", 'sourceReference', 'owner'), undefined)
  assert.throws(() => sheetPivotTablePickedReference(workbook, ids.source, data, 'sourceReference', 'owner'), /当前范围/)
  destination.rangeProtectionRules = [createSheetRangeProtectionRule({ editState: 'onlyMe',
    viewState: 'othersCanView', allowedUserIds: [] }, [copy(target)], 'peer')]
  assert.equal(canPickSheetPivotTableRange(workbook, ids.host, target, 'sourceReference', 'owner'), true)
  assert.equal(canPickSheetPivotTableRange(workbook, ids.host, target, 'positionReference', 'owner'), false)
  assert.equal(canPickSheetPivotTableRange(workbook, ids.host, target, 'positionReference', 'peer'), true)
})

test('hidden and chart sheets cannot become an implicit picker destination', () => {
  const workbook = pivotChartUIWorkbook({ existing: false }), targetSheet = workbook.sheets[1]
  targetSheet.visible = false
  assert.equal(sheetPivotTableReferenceSheet(workbook, ids.source, "'Reports'!B10"), ids.source)
  assert.equal(canPickSheetPivotTableRange(workbook, ids.host, target, 'positionReference', 'owner'), false)
  targetSheet.visible = true
  for (const hiddenState of [1, 2, 'hidden', 'veryHidden']) {
    targetSheet.metadata = { hiddenState }
    assert.equal(sheetPivotTableReferenceSheet(workbook, ids.source, "'Reports'!B10"), ids.source)
    assert.equal(canPickSheetPivotTableRange(workbook, ids.host, target, 'positionReference', 'owner'), false)
  }
  targetSheet.metadata = { officeChartSheet: { version: 1, primaryChartId: 'chart' } }
  assert.equal(sheetPivotTableReferenceSheet(workbook, ids.source, "'Reports'!B10"), ids.source)
  assert.equal(canPickSheetPivotTableRange(workbook, ids.host, target, 'positionReference', 'owner'), false)
})

test('picker geometry rejects non-finite, reversed, fractional and out-of-sheet coordinates', () => {
  const workbook = pivotChartUIWorkbook({ existing: false })
  for (const range of [{ ...data, startRow: -1 }, { ...data, endRow: Infinity }, { ...data, startCol: .5 },
    { ...data, endRow: 1 }, { ...data, endCol: 2 }, { ...data, endRow: 120 }, { ...data, endCol: 30 }]) {
    assert.equal(canPickSheetPivotTableRange(workbook, ids.source, range, 'sourceReference', 'owner'), false)
    assert.throws(() => sheetPivotTablePickedReference(workbook, ids.source, range, 'sourceReference', 'owner'), /当前范围/)
  }
})

test('sparse pivot sources without explicit axes use the same limits as A1 references', () => {
  const workbook = pivotChartUIWorkbook({ existing: false }), source = workbook.sheets[0]
  delete source.rowCount
  delete source.columnCount
  const last = { startRow: 1048575, endRow: 1048575, startCol: 16383, endCol: 16383 }
  assert.deepEqual(sheetPivotTableRangeGuide(workbook, ids.source, 'XFD1048576', 'sourceReference', 'owner'), last)
  for (const invalid of [{ ...last, endRow: 1048576 }, { ...last, endCol: 16384 }]) {
    assert.equal(canPickSheetPivotTableRange(workbook, ids.source, invalid, 'sourceReference', 'owner'), false)
  }
})
