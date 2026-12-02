import assert from 'node:assert/strict'
import { test } from 'vitest'
import { ComputeError } from '../src/compute/errors.ts'
import { calculatePivotReport, calculatePivotReportAsync, selectPivotSourceRecords, selectPivotSourceRecordsAsync } from '../src/features/pivot/services/pivot-engine.ts'
import { consumePivotCalculation, consumePivotCalculationAsync, sortPivotCalculationItems } from '../src/features/pivot/services/pivot-calculation-scheduler.ts'
import { PIVOT_SHOW_DATA_AS_RULES } from '../src/features/pivot/services/pivot-show-data-as.ts'
import { PIVOT_SHOW_DATA_AS_RECORDS, pivotShowDataAsWorkbook } from './fixtures/pivot-show-data-as-fixture.js'

// Drafts for unified validation. No test, type/build, Worker or benchmark ran.
const owner = workbook => workbook.charts[0].ownedPivot
const rule = type => ({ type, baseFieldId: type === 'percentOfParent' ? 'region-label'
  : ['percentOf', 'differenceFrom', 'percentDifferenceFrom', 'runningTotal', 'percentRunningTotal', 'rankAscending', 'rankDescending'].includes(type) ? 'product-label' : '',
  baseItem: ['percentOf', 'differenceFrom', 'percentDifferenceFrom'].includes(type) ? 'B' : '' })
const scheduler = () => { const state = { checkpoints: 0, yields: 0 }; return { state, check() { state.checkpoints++ }, async yieldWork() { state.yields++ } } }

test.each(PIVOT_SHOW_DATA_AS_RULES.filter(item => !item.compatibilityOnly).map(item => [item.type]))('%s cooperative planner matches the complete synchronous matrix and metadata', async type => {
  const workbook = pivotShowDataAsWorkbook(), report = owner(workbook), before = structuredClone(workbook), execution = scheduler()
  report.fields.find(field => field.id === 'amount-value').showDataAs = rule(type)
  const authored = structuredClone(workbook), expected = calculatePivotReport(workbook, report)
  assert.deepEqual(await calculatePivotReportAsync(workbook, report, undefined, execution), expected)
  assert.deepEqual(workbook, authored)
  assert.deepEqual(workbook.sheets, before.sheets)
})

test('cooperative source selection preserves typed filters and stable grouped row identities over many chunks', async () => {
  const records = Array.from({ length: 8192 }, (_, index) => [...PIVOT_SHOW_DATA_AS_RECORDS[index % PIVOT_SHOW_DATA_AS_RECORDS.length]])
  const workbook = pivotShowDataAsWorkbook({ records }), report = owner(workbook), execution = scheduler()
  report.fields.find(field => field.id === 'region-label').selectedItems = ['North']
  report.fields.find(field => field.id === 'product-label').sort = 'descending'
  const authored = structuredClone(workbook), expected = calculatePivotReport(workbook, report)
  assert.deepEqual(await selectPivotSourceRecordsAsync(workbook, report, execution), selectPivotSourceRecords(workbook, report))
  assert.deepEqual(await calculatePivotReportAsync(workbook, report, undefined, execution), expected)
  assert.ok(execution.state.yields > 8)
  assert.deepEqual(workbook, authored)
})

test('cancellation at a source/grouping checkpoint rejects the isolated plan without returning partial output', async () => {
  const records = Array.from({ length: 8192 }, (_, index) => [...PIVOT_SHOW_DATA_AS_RECORDS[index % 8]])
  const workbook = pivotShowDataAsWorkbook({ records }), authored = structuredClone(workbook)
  let yields = 0
  await assert.rejects(() => calculatePivotReportAsync(workbook, owner(workbook), undefined, {
    check() { if (yields === 3) throw new ComputeError('COMPUTE_CANCELLED', 'cancelled at a real checkpoint') },
    async yieldWork() { yields++ },
  }), error => error.code === 'COMPUTE_CANCELLED')
  assert.equal(yields, 3); assert.deepEqual(workbook, authored)
})

test('merge checkpoints keep Array.sort tie and NaN comparison semantics without changing the input', async () => {
  const input = Array.from({ length: 4099 }, (_, id) => ({ id, key: id % 13 })), authored = structuredClone(input)
  const compare = (first, second) => first.key === second.key ? Number.NaN : first.key - second.key
  const expected = [...input].sort(compare), execution = scheduler()
  assert.deepEqual(consumePivotCalculation(sortPivotCalculationItems(input, compare)), expected)
  assert.deepEqual(await consumePivotCalculationAsync(sortPivotCalculationItems(input, compare), execution), expected)
  assert.ok(execution.state.yields > 3); assert.deepEqual(input, authored)
})

test('async output reservations reject the same real matrix budget as the sync consumer', async () => {
  const workbook = pivotShowDataAsWorkbook(), report = owner(workbook), authored = structuredClone(workbook)
  assert.throws(() => calculatePivotReport(workbook, report, { maxOutputCells: 2 }))
  await assert.rejects(() => calculatePivotReportAsync(workbook, report, { maxOutputCells: 2 }, scheduler()))
  assert.deepEqual(workbook, authored)
})
