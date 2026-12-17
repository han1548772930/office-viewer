import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createPinia } from 'pinia'
import { cloneModel } from '../src/domain/serialization.ts'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { ComputeError } from '../src/compute/errors.ts'
import { WorkbookFormulaCoordinator } from '../src/features/formula/workbook-formula-coordinator.ts'
import { captureFormulaCalculationResult } from '../src/api/formula-results.ts'
import { createWorkbookSnapshotHistory, equivalentWorkbookFormulaInputs, prepareWorkbookSnapshotHistoryAmend, prepareWorkbookFormulaHistoryRebase } from '../src/features/formula/workbook-formula-history.ts'
import { useHistoryStore } from '../src/stores/historyStore.ts'
import { applyExcelCellView, toExcelCellView } from '../src/services/excelViewAdapter.ts'

// Behavioral drafts for the unified validation stage; no Worker timings are claimed.
const tick = () => new Promise(queueMicrotask)
function workbook(value = 1) {
  const model = createBlankWorkbook()
  model.id = 'book'
  model.sheets[0].cells = { '0:0': { ...createCell(0, 0, value), formula: '=1+1', dataType: 'formula', cachedDataType: 'number' } }
  return model
}
function fixture(onState = () => {}) {
  let model = workbook(), revision = 1, owner = {}, history = { unitId: 'book', revision: 1, generation: 1 }
  const queue = [], events = [], states = []
  const port = {
    recalculate(input, options) {
      let resolve, reject
      const promise = new Promise((res, rej) => { resolve = res; reject = rej })
      const item = { input, options, reject, resolve(value) {
        const result = cloneModel(input)
        result.sheets[0].cells['0:0'].value = value
        resolve({ workbook: result, documentId: 'book', modelRevision: options.modelRevision, requestId: `request-${queue.indexOf(item)}`,
          graph: { dependencies: new Map(), dependents: new Map(), diagnostics: [] }, recalculatedCells: [], diagnostics: [] })
      } }
      queue.push(item)
      return promise
    }, setRevision() {}, isCurrent: () => true, cancel() {}, forgetDocument() {}, dispose() {},
  }
  const capture = () => ({ documentId: 'book', modelRevision: revision, history: { ...history }, historyOwner: owner, userId: 'user', region: 'en-US' })
  const current = value => !!model && value.modelRevision === revision && value.historyOwner === owner
    && value.history.generation === history.generation && value.history.revision === history.revision
  const coordinator = new WorkbookFormulaCoordinator(port, {
    read: () => model, capture, current,
    publish: (_source, candidate) => { model = candidate.workbook; return ++revision },
    state: (_id, value) => { states.push(value); onState(value) },
    started: (_context, generation) => events.push(['start', generation]), progress() {}, applied: (_c, generation) => events.push(['result', generation]),
    ended: (_context, generation, status) => events.push(['end', generation, status]),
  })
  return { coordinator, queue, events, states, read: () => model, advance() { revision++; history.revision++; coordinator.invalidate('book', revision) },
    reopen() { coordinator.forgetDocument('book'); model = workbook(); owner = {}; revision = 0; history = { ...history, revision: 10, generation: history.generation + 1 } } }
}

test('latest-result waits follow newer author inputs while an older Worker request fails', async () => {
  const app = fixture()
  try {
    const old = app.coordinator.request('book')
    await tick()
    const wait = app.coordinator.wait('book')
    app.advance()
    const latest = app.coordinator.request('book')
    await tick()
    app.queue[0].reject(new ComputeError('COMPUTE_FAILED', 'old Worker failed'))
    app.queue[1].resolve(22)
    await assert.rejects(old, error => error.code === 'COMPUTE_FAILED')
    await latest; await wait
    assert.equal(app.read().sheets[0].cells['0:0'].value, 22)
    assert.deepEqual(app.events.filter(item => item[0] === 'end').map(item => item.slice(1)), [[1, 'cancelled'], [2, 'applied']])
  } finally { app.coordinator.dispose() }
})

test('all readers follow a replacement calculation without waiting for the retired Worker', async () => {
  const app = fixture()
  try {
    const old = app.coordinator.request('book')
    await tick()
    const readers = Promise.all([app.coordinator.wait('book', { timeoutMs: 1000 }), app.coordinator.wait('book', { timeoutMs: 1000 })])
    app.advance()
    const current = app.coordinator.request('book')
    await tick()
    app.queue[1].resolve(42)
    await current
    await readers
    assert.equal(app.read().sheets[0].cells['0:0'].value, 42)
    app.queue[0].resolve(17)
    await old
    assert.equal(app.read().sheets[0].cells['0:0'].value, 42)
  } finally { app.coordinator.dispose() }
})

test('a stopped calculation can restart immediately at the same revision', async () => {
  const app = fixture()
  try {
    const old = app.coordinator.request('book')
    await tick()
    app.coordinator.stop('book')
    await assert.rejects(app.coordinator.wait('book', { timeoutMs: 1000 }), error => error.code === 'COMPUTE_CANCELLED')
    const current = app.coordinator.request('book')
    await tick()
    assert.equal(app.queue.length, 2)
    app.queue[1].resolve(44)
    await current
    app.queue[0].resolve(17)
    await old
    await app.coordinator.wait('book')
    assert.equal(app.read().sheets[0].cells['0:0'].value, 44)
  } finally { app.coordinator.dispose() }
})

test('a failed calculation can be retried by a state observer before the old promise settles', async () => {
  let retry
  const app = fixture(state => {
    if (state.status === 'failed') retry = app.coordinator.request('book')
  })
  try {
    const old = app.coordinator.request('book')
    await tick()
    const reader = app.coordinator.wait('book')
    app.queue[0].reject(new ComputeError('COMPUTE_FAILED', 'Worker failed to start'))
    await assert.rejects(old, error => error.code === 'COMPUTE_FAILED')
    assert.equal(app.queue.length, 2)
    app.queue[1].resolve(45)
    await retry
    await reader
    assert.equal(app.read().sheets[0].cells['0:0'].value, 45)
    assert.deepEqual(app.events.filter(item => item[0] === 'end').map(item => item.slice(1)), [[1, 'failed'], [2, 'applied']])
  } finally { app.coordinator.dispose() }
})

test('stop and same-ID reopening cannot report a stale result as the latest cache', async () => {
  const app = fixture()
  try {
    const pending = app.coordinator.request('book')
    await tick()
    const wait = app.coordinator.wait('book')
    app.reopen()
    app.queue[0].resolve(77)
    await pending
    await assert.rejects(wait, error => error.code === 'COMPUTE_STALE_RESULT')
    assert.equal(app.read().sheets[0].cells['0:0'].value, 1)
    const next = app.coordinator.request('book')
    await tick()
    app.coordinator.stop('book'); app.queue[1].resolve(88)
    await next
    await assert.rejects(app.coordinator.wait('book'), error => error.code === 'COMPUTE_CANCELLED')
  } finally { app.coordinator.dispose() }
})

test('a waiting caller can time out or abort without canceling the workbook calculation', async () => {
  const app = fixture()
  try {
    const calculation = app.coordinator.request('book')
    await tick()
    await assert.rejects(app.coordinator.wait('book', { timeoutMs: 2 }), error => error.code === 'COMPUTE_TIMEOUT')
    const controller = new AbortController()
    const wait = app.coordinator.wait('book', { signal: controller.signal }); controller.abort()
    await assert.rejects(wait, error => error.code === 'COMPUTE_CANCELLED')
    app.queue[0].resolve(99); await calculation
    assert.equal(app.read().sheets[0].cells['0:0'].value, 99)
  } finally { app.coordinator.dispose() }
})

test('the public result captures computed scalars, errors and cleared spill children before later edits', () => {
  const before = workbook(), after = cloneModel(before), sheet = after.sheets[0]
  before.sheets[0].cells['0:1'] = { ...createCell(0, 1, 7), metadata: { formulaSpillOwner: { version: 1, sheetId: sheet.id, row: 0, column: 0, rowOffset: 0, columnOffset: 1 } } }
  sheet.cells['0:0'] = { ...sheet.cells['0:0'], value: '#DIV/0!', cachedDataType: 'error', metadata: { formulaError: '#DIV/0!' } }
  sheet.cells['0:1'] = createCell(0, 1, null)
  const result = captureFormulaCalculationResult(after, [{ sheetId: sheet.id, row: 0, column: 0 }], before)
  after.sheets[0].cells['0:0'].value = 'later edit'
  assert.deepEqual(result.unitData.book[sheet.id][0][0], { v: '#DIV/0!', t: 1 })
  assert.deepEqual(result.unitData.book[sheet.id][0][1], { v: null, t: null })
  assert.equal(result.sourceFormulaData.book[sheet.id][0][0].f, '=1+1')
  assert.equal(Object.keys(result.unitOtherData).length, 0)
})

test('new formula results survive view mapping while changed author formulas shed old presentation', () => {
  const old = workbook().sheets[0].cells['0:0']
  old.metadata = { formulaError: '#NAME?', formulaPresentation: { version: 1, kind: 'hyperlink', target: 'https://old.example' }, authorProperty: 'keep' }
  const actual = { ...cloneModel(old), formula: '=1/0', value: '#DIV/0!', cachedDataType: 'error', metadata: { formulaError: '#DIV/0!', authorProperty: 'keep' } }
  const mapped = applyExcelCellView({ row: 0, col: 0 }, toExcelCellView(actual), old)
  assert.equal(mapped.metadata.formulaError, '#DIV/0!')
  const author = { ...toExcelCellView(old), formula: '=SUM(A2)', rawValue: null, cachedDataType: null }
  const changed = applyExcelCellView({ row: 0, col: 0 }, author, old)
  assert.equal(changed.metadata.formulaError, undefined)
  assert.equal(changed.metadata.formulaPresentation, undefined)
  assert.equal(changed.metadata.authorProperty, 'keep')
})

test('replacing a blocked spill discards the blocker cache while keeping author metadata', () => {
  const before = workbook(), old = before.sheets[0].cells['0:0']
  Object.assign(old, { formula: '=SEQUENCE(2)', value: '#SPILL!', display: '#SPILL!', cachedDataType: 'error',
    metadata: { formulaError: '#SPILL!', formulaSpillBlocked: '=SEQUENCE(2)', authorProperty: 'keep' } })
  const next = cloneModel(before)
  Object.assign(next.sheets[0].cells['0:0'], { value: 1, display: '1', cachedDataType: 'number',
    metadata: { formulaSpill: { version: 1, rows: 2, columns: 1 }, authorProperty: 'keep' } })
  assert.equal(equivalentWorkbookFormulaInputs(before, next), true)
  const captured = toExcelCellView(old)
  const edited = applyExcelCellView({ row: 0, col: 0 }, { ...captured, formula: '=7', rawValue: null, cachedDataType: null }, old)
  assert.deepEqual(edited.metadata, { authorProperty: 'keep' })
  const latest = applyExcelCellView({ row: 0, col: 0 }, captured, next.sheets[0].cells['0:0'])
  assert.deepEqual(latest.metadata, next.sheets[0].cells['0:0'].metadata)
})

test('derived cache publication rebases the current history side without adding an author step', () => {
  const history = useHistoryStore(createPinia())
  history.activate('book')
  let live = workbook(1)
  const before = cloneModel(live), after = workbook(2)
  const callbacks = createWorkbookSnapshotHistory(before, after, model => { live = cloneModel(model) })
  try {
    const receipt = history.execute('book', 'author', callbacks.redo, callbacks.undo)
    const result = workbook(8)
    const caches = prepareWorkbookFormulaHistoryRebase(history.units.book.undo, after, result, receipt.revision)
    history.publishDerived('book', caches.commit)
    assert.deepEqual(history.captureSavepoint('book'), receipt)
    assert.equal(history.units.book.undo.length, 1)
    history.undo(); assert.equal(live.sheets[0].cells['0:0'].value, 1)
    history.redo(); assert.equal(live.sheets[0].cells['0:0'].value, 8)
  } finally { history.$dispose() }
})

test('failed adapter validation rolls back an amendment snapshot owner as well as live content', () => {
  const history = useHistoryStore(createPinia())
  history.activate('book')
  let live = workbook(1), reject = false
  history.bindContentAdapter('book', { capture: () => cloneModel(live), validate: () => { if (reject) throw new Error('ACL changed') },
    restore: (_base, target) => { live = cloneModel(target) } })
  const callbacks = createWorkbookSnapshotHistory(cloneModel(live), workbook(2), model => { live = cloneModel(model) })
  try {
    const receipt = history.execute('book', 'author', callbacks.redo, callbacks.undo)
    const amendment = prepareWorkbookSnapshotHistoryAmend(history.units.book.undo[0], workbook(3), model => { live = cloneModel(model) })
    reject = true
    assert.throws(() => history.amendWithReceipt('book', receipt, 'candidate', amendment.redo, amendment), /ACL changed/)
    assert.equal(live.sheets[0].cells['0:0'].value, 2)
    callbacks.undo(); callbacks.redo()
    assert.equal(live.sheets[0].cells['0:0'].value, 2)
    assert.deepEqual(history.captureSavepoint('book'), receipt)
  } finally { history.$dispose() }
})
