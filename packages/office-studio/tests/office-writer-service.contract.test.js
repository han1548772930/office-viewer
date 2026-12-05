import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { CalculationMode } from '../src/api/formula-public-contract.ts'
import { OFFICE_PLATFORM_SERVICES } from '../src/api/office-platform-services.ts'
import { OFFICE_EXPORT_COMMANDS } from '../src/api/office-export-commands.ts'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'

// Implementation drafts: adapter boundaries, real command ownership and
// cancellation. Native Writer/PDF and Office reopen acceptance remain deferred.
function deferred() { let resolve; const promise = new Promise(done => { resolve = done }); return { promise, resolve } }
function runtime(t, writerFactory) {
  const studio = new OfficeStudio({ writerFactory, initialFormulaComputing: CalculationMode.NO_CALCULATION })
  t.onTestFinished(() => studio.dispose())
  return studio
}
function output(model, options, byte = 65) {
  return { bytes: new Uint8Array([byte]), warnings: [],
    context: createWasmTaskControl('export', crypto.randomUUID(), model.id, options.modelRevision, options.budget),
    metrics: { elapsedMs: 0,
      boundary: { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0, rustBufferClones: 0, controlDtoConversions: 0, jsonConversions: 0 },
      transport: { inputTransfers: 0, inputBytes: 0, outputTransfers: 0, outputBytes: 0, structuredResultMessages: 0 },
    },
  }
}
function exportCommand(studio) {
  return studio.executeCommand(OFFICE_EXPORT_COMMANDS.model, { model: studio.getWorkbookModel(studio.activeWorkbookId), options: { format: 'csv' } })
}

test('instance output commands use the selected adapter, restore the lower layer and preserve no-content-history semantics', async t => {
  let disposed = 0
  const factory = byte => () => ({ async exportModel(_kind, model, options) { return output(model, options, byte) }, dispose() { disposed++ } })
  const studio = runtime(t, factory(65)), unitId = studio.activeWorkbookId
  const before = studio.getWorkbookRevision(unitId)
  const plugin = await studio.registerPlugin({ id: 'writer', install(context) { context.provide(OFFICE_PLATFORM_SERVICES.writer, factory(66)) } })
  assert.equal((await exportCommand(studio)).bytes[0], 66)
  plugin.dispose()
  assert.equal((await exportCommand(studio)).bytes[0], 65)
  assert.equal(disposed, 2)
  assert.equal(studio.getWorkbookRevision(unitId), before)
})

test('service unload rejects a backend that ignores abort and never publishes its late bytes', async t => {
  const ready = deferred(), result = deferred(); let disposed = 0
  const studio = runtime(t), registration = studio.provideService(OFFICE_PLATFORM_SERVICES.writer, () => ({
    exportModel(_kind, model, options) { ready.resolve({ model, options }); return result.promise }, dispose() { disposed++ },
  }))
  const pending = exportCommand(studio), rejected = assert.rejects(pending, error => error.code === 'EXPORT_STALE_RESULT')
  const input = await ready.promise; registration.dispose(); await rejected
  assert.equal(input.options.signal.aborted, true); assert.equal(disposed, 1)
  result.resolve(output(input.model, input.options)); await Promise.resolve()
})

test('two instances and embedded workbench contexts inherit services while retaining independent cancellation', async t => {
  const jobs = [], ready = deferred()
  const factory = () => ({ exportModel(_kind, model, options) {
    const result = deferred(); jobs.push({ model, options, result }); if (jobs.length === 3) ready.resolve(); return result.promise
  }, dispose() {} })
  const first = runtime(t, factory), second = runtime(t, factory), child = first.createWorkbenchContext(first.activeWorkbookId)
  t.onTestFinished(() => child.dispose())
  const a = exportCommand(first), b = exportCommand(second), c = exportCommand(child)
  const rejected = assert.rejects(c, error => ['CANCELLED', 'EXPORT_CANCELLED', 'DISPOSED'].includes(error.code))
  await ready.promise; child.dispose(); await rejected
  assert.equal(jobs[2].options.signal.aborted, true)
  assert.equal(jobs[0].options.signal.aborted, false); assert.equal(jobs[1].options.signal.aborted, false)
  for (const job of jobs) job.result.resolve(output(job.model, job.options))
  assert.equal((await a).context.unitId, first.activeWorkbookId)
  assert.equal((await b).context.unitId, second.activeWorkbookId)
})

test('invalid output ownership, identity, metrics and budgets cannot be published', async t => {
  for (const change of [value => { value.context.unitId = 'different' }, value => { value.context.baseRevision++ },
    value => { value.context.budget.maxWorkingBytes++ }, value => { value.metrics.elapsedMs = NaN },
    value => { value.bytes = new Uint8Array([1, 2]).subarray(1) }, value => { value.bytes = new Uint8Array(0) },
    value => { value.warnings = [{ code: 3, message: 'invalid' }] }]) {
    const studio = runtime(t, () => ({ async exportModel(_kind, model, options) {
      const value = output(model, options); change(value); return value
    }, dispose() {} }))
    await assert.rejects(exportCommand(studio), error => error.code === 'WASM_PROTOCOL_MISMATCH')
  }
})

test('factory reentrancy and invalid factories release only resources they own', async t => {
  let disposed = 0, malformedDisposed = 0
  const started = deferred(), result = deferred()
  const backend = { exportModel(_kind, model, options) { started.resolve({ model, options }); return result.promise }, dispose() { disposed++ } }
  const studio = runtime(t, () => backend), first = studio.createWriterClient(), second = studio.createWriterClient()
  t.onTestFinished(() => { first.dispose(); second.dispose() })
  const model = studio.getWorkbookModel(studio.activeWorkbookId), pending = first.exportModel('workbook', model, { format: 'csv' })
  const input = await started.promise
  await assert.rejects(second.exportModel('workbook', model, { format: 'csv' }), error => error.code === 'WASM_PROTOCOL_MISMATCH')
  assert.equal(disposed, 0)
  result.resolve(output(input.model, input.options)); await pending; assert.equal(disposed, 1)
  studio.provideService(OFFICE_PLATFORM_SERVICES.writer, () => ({ dispose() { malformedDisposed++ } }))
  const broken = studio.createWriterClient(); t.onTestFinished(() => broken.dispose())
  await assert.rejects(broken.exportModel('workbook', model), error => error.code === 'WASM_PROTOCOL_MISMATCH')
  assert.equal(malformedDisposed, 1)
})

test('a service replacement during backend disposal invalidates an otherwise successful result', async t => {
  let studio
  studio = runtime(t, () => ({ async exportModel(_kind, model, options) { return output(model, options) }, dispose() {
    studio.provideService(OFFICE_PLATFORM_SERVICES.writer, () => ({ exportModel() { throw new Error('unused') }, dispose() {} }))
  } }))
  await assert.rejects(exportCommand(studio), error => ['DISPOSED', 'EXPORT_STALE_RESULT'].includes(error.code))
})
