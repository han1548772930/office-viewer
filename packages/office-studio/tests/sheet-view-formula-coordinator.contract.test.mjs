import { assertModelSnapshot } from './fixtures/assert-model-snapshot.mjs'
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { SheetViewFormulaCoordinator } from '../src/features/sheet-workbench/sheet-view-formula-coordinator.ts'

// Implementation-phase drafts; these contracts have not been executed.
function harness(mode = 'auto') {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  workbook.id = 'author-view'; workbook.calculationMode = mode; sheet.id = workbook.activeSheetId = 'data'
  sheet.cells['0:0'] = createCell(0, 0, 41)
  sheet.cells['0:1'] = { ...createCell(0, 1, 0), formula: '=A1+1', display: '0', dataType: 'formula', cachedDataType: 'number' }
  const state = { view: toExcelWorkbookView(workbook), owner: {}, revision: 7, userId: 'local-user', region: 'en-US', active: true }
  const jobs = [], publications = [], statuses = [], requests = new Map(), revisions = new Map()
  let disposed = false
  const service = {
    setRevision(id, revision) { revisions.set(id, revision) },
    recalculate(source, options) {
      const requestId = `pending-${jobs.length + 1}`
      requests.set(options.documentId, requestId); revisions.set(options.documentId, options.modelRevision)
      return new Promise((resolve, reject) => jobs.push({ source, options, reject, finish(value = 42) {
        const candidate = cloneModel(source), target = candidate.sheets[0]
        target.cells['0:1'] = { ...target.cells['0:1'], value, display: String(value), cachedDataType: 'number' }
        resolve({ workbook: candidate, graph: { dependencies: {}, dependents: {} }, diagnostics: [], recalculatedCells: 1,
          requestId, documentId: options.documentId, modelRevision: options.modelRevision })
      } }))
    },
    isCurrent(candidate) { return !disposed && requests.get(candidate.documentId) === candidate.requestId && revisions.get(candidate.documentId) === candidate.modelRevision },
    cancel(id) { if (id === undefined) requests.clear(); else requests.delete(id) },
    forgetDocument(id) { requests.delete(id); revisions.delete(id) },
    dispose() { disposed = true; requests.clear() },
  }
  const coordinator = new SheetViewFormulaCoordinator('standalone-live', {
    read: () => state,
    publish(view, current) { assert.equal(current(), true); state.view = view; publications.push(view) },
    state: value => statuses.push(value),
  }, service)
  return { state, jobs, publications, statuses, coordinator }
}

test('live caches wait for a complete candidate and retain the author revision and formula text', async () => {
  const h = harness(), source = cloneModel(h.state.view), owner = h.state.owner
  const pending = h.coordinator.request(); await Promise.resolve()
  assert.equal(h.jobs.length, 1); assert.equal(h.publications.length, 0); assertModelSnapshot(h.state.view, source)
  assert.equal(h.jobs[0].source.id, 'standalone-live')
  h.jobs[0].finish(); await pending
  assert.equal(h.publications.length, 1); assert.equal(h.state.revision, 7); assert.equal(h.state.owner, owner)
  assert.equal(h.state.view.id, 'author-view'); assert.equal(h.state.view.sheets[0].cells.B1.formula, '=A1+1')
  assert.equal(h.state.view.sheets[0].cells.B1.cachedValue, '42'); assert.equal(h.state.view.sheets[0].cells.B1.rawValue, 42)
  assert.deepEqual(h.statuses.map(value => value.status), ['queued', 'calculating', 'applied'])
  h.coordinator.dispose()
})

test('a selection or unfinished draft changes no author owner and cannot cancel valid derived caches', async () => {
  const h = harness(), input = { selection: 'A1', draft: '' }
  const pending = h.coordinator.request(); await Promise.resolve()
  input.selection = 'B9'; input.draft = '=SUM('
  h.jobs[0].finish(); await pending
  assert.equal(h.publications.length, 1); assert.deepEqual(input, { selection: 'B9', draft: '=SUM(' })
  h.coordinator.dispose()
})

test('an authored revision or reopened owner rejects a late result even when the document ID matches', async () => {
  for (const change of ['revision', 'owner', 'userId', 'region', 'active']) {
    const h = harness(), source = cloneModel(h.state.view)
    const pending = h.coordinator.request(); await Promise.resolve()
    if (change === 'revision') { h.state.revision++; h.coordinator.invalidate(h.state.revision) }
    else if (change === 'owner') h.state.owner = {}
    else if (change === 'active') h.state.active = false
    else h.state[change] = 'different'
    h.jobs[0].finish(); await pending
    assert.equal(h.publications.length, 0, change); assertModelSnapshot(h.state.view, source, change)
    assert.equal(h.statuses.at(-1).status, 'cancelled', change)
    h.coordinator.dispose()
  }
})

test('manual views preserve caches until a forced calculation is requested', async () => {
  const h = harness('manual')
  await h.coordinator.request(); assert.equal(h.jobs.length, 0)
  const pending = h.coordinator.request(true); await Promise.resolve()
  assert.equal(h.jobs.length, 1); assert.equal(h.statuses[0].forceCalculation, true)
  h.jobs[0].finish(); await pending; assert.equal(h.state.view.sheets[0].cells.B1.rawValue, 42)
  h.coordinator.dispose()
})

test('cancellation isolates the next request and waiting receives a real calculation failure', async () => {
  const h = harness()
  const old = h.coordinator.request(); await Promise.resolve(); h.coordinator.cancel()
  const next = h.coordinator.request(); await Promise.resolve()
  assert.equal(h.jobs.length, 2)
  h.jobs[0].finish(99); await old; assert.equal(h.publications.length, 0)
  h.jobs[1].finish(42); await next; assert.equal(h.publications.length, 1)
  const failed = h.coordinator.request(true); await Promise.resolve()
  h.jobs[2].reject(new Error('numeric kernel failed'))
  await assert.rejects(failed, error => error.code === 'COMPUTE_FAILED' && error.details === 'numeric kernel failed')
  await assert.rejects(h.coordinator.wait(), error => error.code === 'COMPUTE_FAILED' && error.details === 'numeric kernel failed')
  h.coordinator.dispose()
})
