import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { resolve } from 'node:path'
import { createServer } from 'vite'
import { createCell } from '../src/domain/model.ts'
import { slicerDrawingWorkbook } from './fixtures/slicer-drawing-model-fixture.js'
import { nodeComputeWorkerOptions } from './fixtures/node-compute-worker.js'

// Integration drafts use the real preparation pipeline; the gate only delays it.
let server, api, computeOptions
beforeAll(async () => {
  server = await createServer({ configFile: resolve(process.cwd(), 'vite.config.ts'), root: process.cwd(),
    server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  api = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
  computeOptions = await nodeComputeWorkerOptions()
})
afterAll(async () => { await server?.close() })
const json = value => JSON.parse(JSON.stringify(value))
function deferred() {
  let resolve
  const promise = new Promise(done => { resolve = done })
  return { promise, resolve }
}
function setup(kind) {
  const model = slicerDrawingWorkbook({ filtered: true })
  model.calculationMode = 'automatic'
  model.sheets[0].columnCount = 28
  const formula = createCell(0, 25, 2); formula.formula = '=1+1'
  model.sheets[0].cells['0:25'] = formula
  const compute = new api.OfficeComputeClient(computeOptions)
  const studio = new api.OfficeStudio({ workbook: model, computeClient: compute, formulaRecalculationOptions: computeOptions,
    initialFormulaComputing: api.CalculationMode.NO_CALCULATION }), book = api.FOffice.newAPI(studio).getActiveWorkbook()
  const unitId = book.getId(), target = kind === 'pivot' ? book.getPivotTableById('date-pivot') : book.getSlicer('s')
  const execute = context => kind === 'pivot' ? target.setLayout('compact', context) : target.setItems(null, context)
  return { studio, book, unitId, execute, dispose: () => { studio.dispose(); compute.dispose() } }
}
function gate(studio) {
  const entered = deferred(), release = deferred(), calls = []
  const original = studio.prepareWorkbookCandidate.bind(studio)
  studio.prepareWorkbookCandidate = async (candidate, options) => {
    calls.push(options); entered.resolve(options)
    await release.promise
    return original(candidate, options)
  }
  return { entered, release, calls }
}
const history = fixture => fixture.studio.editor.history.units[fixture.unitId].undo.length

for (const kind of ['pivot', 'slicer']) {
  test(kind + ' preserves cancellation ownership through Facade, preparation and atomic history rejection', async () => {
    const f = setup(kind), task = gate(f.studio), controller = new AbortController()
    try {
      const before = json(f.book.save()), count = history(f), revision = f.studio.getWorkbookRevision(f.unitId)
      const pending = f.execute({ signal: controller.signal, timeoutMs: 4000 })
      const options = await task.entered.promise
      assert.ok(options.signal instanceof AbortSignal); assert.equal(options.signal.aborted, false)
      assert.ok(options.timeoutMs > 0 && options.timeoutMs <= 4000)
      assert.equal(history(f), count); assert.deepEqual(json(f.book.save()), before)
      controller.abort(); assert.equal(options.signal.aborted, true)
      task.release.resolve()
      await assert.rejects(pending, error => error.code === 'COMPUTE_CANCELLED')
      assert.deepEqual(json(f.book.save()), before); assert.equal(history(f), count)
      assert.equal(f.studio.getWorkbookRevision(f.unitId), revision)
    } finally { task.release.resolve(); f.dispose() }
  })

  test(kind + ' detects leaving and returning to a workbench inside BeforeCommandExecute before launching preparation', async () => {
    const f = setup(kind), task = gate(f.studio)
    try {
      const before = json(f.book.save()), count = history(f)
      f.studio.events.addEvent('BeforeCommandExecute', event => {
        if (event.unitId !== f.unitId) return
        f.studio.activateDocument(f.studio.activeDocumentId); f.studio.activateWorkbook(f.unitId)
      })
      await assert.rejects(f.execute({ host: 'workbench', expectedNavigationGeneration: f.studio.workbenchNavigationGeneration }),
        error => error.code === 'COMPUTE_STALE_RESULT')
      assert.equal(task.calls.length, 0); assert.equal(history(f), count); assert.deepEqual(json(f.book.save()), before)
    } finally { task.release.resolve(); f.dispose() }
  })

  test(kind + ' rejects a content and history change while real preparation is pending', async () => {
    const f = setup(kind), task = gate(f.studio)
    try {
      const count = history(f), pending = f.execute({ timeoutMs: 4000 })
      await task.entered.promise
      f.book.getActiveSheet().getRange('AB1').setValue('inner change')
      const current = json(f.book.save()), revision = f.studio.getWorkbookRevision(f.unitId), currentCount = history(f)
      task.release.resolve()
      await assert.rejects(pending, error => error.code === 'COMPUTE_STALE_RESULT' || /历史|内容/.test(error.message))
      assert.equal(history(f), currentCount); assert.equal(currentCount, count + 1)
      assert.equal(f.studio.getWorkbookRevision(f.unitId), revision); assert.deepEqual(json(f.book.save()), current)
    } finally { task.release.resolve(); f.dispose() }
  })

  test(kind + ' can address an inactive workbook and commits one history entry after preparation', async () => {
    const f = setup(kind), task = gate(f.studio)
    try {
      const before = json(f.book.save()), count = history(f)
      f.studio.activateDocument(f.studio.activeDocumentId)
      const pending = f.execute({ timeoutMs: 4000 })
      await task.entered.promise; assert.equal(history(f), count)
      task.release.resolve(); await pending
      const after = json(f.book.save()); assert.notDeepEqual(after, before); assert.equal(history(f), count + 1)
      assert.equal(f.studio.editor.state.activeKind, 'document')
      // Univer v1.6.0 FWorkbook.undo/redo explicitly focusUnit(this.id).
      f.book.undo(); assert.deepEqual(json(f.book.save()), before)
      f.book.redo(); assert.deepEqual(json(f.book.save()), after)
      assert.equal(f.studio.editor.state.activeKind, 'workbook'); assert.equal(f.studio.activeWorkbookId, f.unitId)
    } finally { task.release.resolve(); f.dispose() }
  })
}

test('Slicer Facade validates all runtime context fields before firing command hooks', async () => {
  const f = setup('slicer'), events = []
  try {
    f.studio.events.addEvent('BeforeCommandExecute', event => events.push(event))
    for (const [context, error] of [[{ expectedHistoryGeneration: 0 }, TypeError], [{ expectedNavigationGeneration: -1 }, TypeError], [{ expectedUserId: '' }, TypeError],
      [{ signal: { aborted: false } }, TypeError], [{ timeoutMs: 0 }, RangeError], [{ host: 'foreign' }, TypeError], [{ unknown: true }, TypeError]]) {
      await assert.rejects(f.execute(context), error)
    }
    assert.equal(events.length, 0)
  } finally { f.dispose() }
})
