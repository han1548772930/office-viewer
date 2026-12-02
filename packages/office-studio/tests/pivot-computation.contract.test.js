import assert from 'node:assert/strict'
import { test } from 'vitest'
import { ComputeError } from '../src/compute/errors.ts'
import { encodeFormulaWorkbook } from '../src/compute/formula-workbook-codec.ts'
import { formulaWorkbookByteLength } from '../src/compute/formula-workbook-protocol.ts'
import { validatePivotTask } from '../src/compute/pivot-tasks.ts'
import { invalidateStaleOwnedPivotReports, pendingPivotReports, prepareCandidatePivotReports } from '../src/features/pivot/services/pivot-computation.ts'
import { sheetCellRecordValue } from '../src/features/sheet-workbench/sheet-record-value.ts'
import { PIVOT_SHOW_DATA_AS_RECORDS, pivotShowDataAsWorkbook } from './fixtures/pivot-show-data-as-fixture.js'

// Contract drafts only; the production Worker/WASM and all runs remain deferred.
const sourceCell = workbook => workbook.sheets.find(sheet => sheet.id === 'show-data').cells['2:4']
const clone = value => structuredClone(value)
const changes = [
  ['number format retypes a numeric member as Date', cell => { cell.style.numberFormat = 'yyyy-mm-dd' }],
  ['explicit Date storage', cell => { cell.dataType = 'date' }],
  ['formula cached Date storage', cell => { cell.formula = '=2024'; cell.cachedDataType = 'date' }],
  ['error metadata with unchanged raw scalar', cell => { cell.metadata = { ...cell.metadata, error: '#DIV/0!' } }],
]

test.each(changes)('%s invalidates both worksheet output and an owned chart cache', (_name, change) => {
  const before = pivotShowDataAsWorkbook({ ownership: 'linked' }), candidate = clone(before)
  assert.deepEqual(pendingPivotReports(before, candidate), [])
  const raw = sourceCell(candidate).value; change(sourceCell(candidate))
  assert.equal(sourceCell(candidate).value, raw)
  assert.notDeepEqual(sheetCellRecordValue(sourceCell(before)), sheetCellRecordValue(sourceCell(candidate)))
  assert.deepEqual(pendingPivotReports(before, candidate).map(report => report.id), ['show-table'])
  const ownedBefore = pivotShowDataAsWorkbook(), ownedCandidate = clone(ownedBefore)
  change(sourceCell(ownedCandidate)); invalidateStaleOwnedPivotReports(ownedBefore, ownedCandidate)
  assert.equal(ownedCandidate.charts[0].ownedPivot.calculatedReport, undefined)
  assert.ok(ownedBefore.charts[0].ownedPivot.calculatedReport)
})

test('unrelated font changes retain source caches, while the workbook date system invalidates them', () => {
  const before = pivotShowDataAsWorkbook({ ownership: 'linked' }), candidate = clone(before)
  sourceCell(candidate).style.font.bold = true
  assert.deepEqual(pendingPivotReports(before, candidate), [])
  candidate.date1904 = true
  assert.deepEqual(pendingPivotReports(before, candidate).map(report => report.id), ['show-table'])
})

test('current formula snapshot values drive the pivot source count and invalid counts are rejected', async () => {
  const workbook = pivotShowDataAsWorkbook({ ownership: 'linked' }), snapshot = await encodeFormulaWorkbook(workbook, 128 * 1024 * 1024, () => {})
  const pivot = workbook.pivotTables[0], task = { kind: 'pivotReport', snapshot, params: {
    sourceCells: snapshot.values.length, snapshotBytes: formulaWorkbookByteLength(snapshot), maxOutputCells: 4096,
    reports: [{ id: pivot.id, revision: pivot.revision, sourceRows: pivot.source.range.endRow - pivot.source.range.startRow,
      sourceColumns: 5, dimensionCount: 4, valueColumns: 1 }],
  } }
  assert.equal(snapshot.cells, undefined); assert.equal(snapshot.positions.length / 8, snapshot.values.length)
  assert.doesNotThrow(() => validatePivotTask(task))
  assert.throws(() => validatePivotTask({ ...task, params: { ...task.params, sourceCells: task.params.sourceCells + 1 } }), error => error.code === 'COMPUTE_INVALID_INPUT')
})

test('large candidate dispatch validates current snapshot before cancellation and never applies partial output', async () => {
  const records = Array.from({ length: 100 }, (_, index) => [...PIVOT_SHOW_DATA_AS_RECORDS[index % 8]])
  const before = pivotShowDataAsWorkbook({ ownership: 'linked', records }), candidate = clone(before)
  sourceCell(candidate).value++; const authored = clone(candidate)
  let submitted = 0
  const compute = { memoryBudgetBytes: 128 * 1024 * 1024, submit(task, context) {
    validatePivotTask(task); submitted++; assert.equal(task.params.sourceCells, task.snapshot.values.length)
    assert.equal(context.documentId, candidate.id); assert.equal(context.ownership, 'transfer')
    return { promise: Promise.reject(new ComputeError('COMPUTE_CANCELLED', 'cancelled after dispatch')) }
  } }
  await assert.rejects(() => prepareCandidatePivotReports(candidate, before, compute,
    { documentId: candidate.id, modelRevision: 0, userId: 'local-user', assertCurrent() {} }), error => error.code === 'COMPUTE_CANCELLED')
  assert.equal(submitted, 1); assert.deepEqual(candidate, authored)
})
