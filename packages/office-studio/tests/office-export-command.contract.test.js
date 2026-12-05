import assert from 'node:assert/strict'
import { afterEach, beforeEach, test, vi } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { OFFICE_EXPORT_COMMANDS, captureOfficeExportCommandTarget } from '../src/api/office-export-commands.ts'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'

// Command-owner drafts; writer/browser/Office acceptance is tested separately.
const writer = vi.hoisted(() => ({ execute: vi.fn() }))
vi.mock('../src/services/exportService.ts', async original => ({ ...await original(),
  createOfficeWriterClient: () => ({ exportModel: (...args) => writer.execute(...args), dispose() {} }) }))
const studios = []
function fixture() {
  const studio = new OfficeStudio(); studios.push(studio)
  return { studio, input: { model: studio.getWorkbookModel(studio.activeWorkbookId) } }
}
function output(model, options) {
  const context = createWasmTaskControl('export', 'export-command', model.id, options.modelRevision, options.budget)
  assert.equal(options.isCurrent(context), true)
  return { bytes: new Uint8Array([1]), warnings: [], context, metrics: { elapsedMs: 0,
    boundary: { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0, rustBufferClones: 0, controlDtoConversions: 0, jsonConversions: 0 },
    transport: { inputTransfers: 0, inputBytes: 0, outputTransfers: 0, outputBytes: 0, structuredResultMessages: 0 },
  } }
}
function deferredWriter() {
  let started, complete
  const beginning = new Promise(resolve => { started = resolve }), ending = new Promise(resolve => { complete = resolve })
  writer.execute.mockImplementation(async (kind, model, options) => { started({ kind, model, options }); await ending; return output(model, options) })
  return { beginning, complete }
}
beforeEach(() => { writer.execute.mockReset(); writer.execute.mockImplementation(async (_kind, model, options) => output(model, options)) })
afterEach(() => { for (const studio of studios.splice(0)) studio.dispose(); vi.restoreAllMocks() })

test('cancelling or rejecting a before hook releases the captured snapshot for a later request', async () => {
  for (const throws of [false, true]) {
    const { studio, input } = fixture()
    const hook = studio.events.addEvent('BeforeCommandExecute', event => {
      if (throws) throw new Error('hook failed')
      event.cancel = true
    })
    if (throws) await assert.rejects(() => studio.executeCommand(OFFICE_EXPORT_COMMANDS.model, input), /hook failed/)
    else assert.equal(await studio.executeCommand(OFFICE_EXPORT_COMMANDS.model, input), false)
    hook.dispose()
    assert.equal((await studio.executeCommand(OFFICE_EXPORT_COMMANDS.model, input)).bytes[0], 1)
  }
  assert.equal(writer.execute.mock.calls.length, 2)
})

test('hooks cannot replace the source, alter author data or callbacks, or impersonate another user', async () => {
  for (const mutate of [input => { input.model = cloneModel(input.model) }, input => { input.model.name = 'changed' },
    input => { input.options.format = 'pdf' }, input => { input.options.signal = new AbortController().signal },
    input => { input.options.onProgress = () => {} }]) {
    const { studio, input } = fixture(); input.options = { format: 'xlsx' }
    studio.events.addEvent('BeforeCommandExecute', () => mutate(input))
    await assert.rejects(() => studio.executeCommand(OFFICE_EXPORT_COMMANDS.model, input), error => error.code === 'EXPORT_STALE_RESULT')
  }
  const { studio, input } = fixture(); input.options = { userId: 'another-user' }
  await assert.rejects(() => studio.executeCommand(OFFICE_EXPORT_COMMANDS.model, input), error => error.code === 'EXPORT_INVALID_INPUT')
  assert.equal(writer.execute.mock.calls.length, 0)
})

test('one argument object has one capture owner and release permits its next use', () => {
  const { studio, input } = fixture(), first = captureOfficeExportCommandTarget(studio, OFFICE_EXPORT_COMMANDS.model, input)
  assert.throws(() => captureOfficeExportCommandTarget(studio, OFFICE_EXPORT_COMMANDS.model, input), /未结束/)
  first.release()
  const second = captureOfficeExportCommandTarget(studio, OFFICE_EXPORT_COMMANDS.model, input)
  first.release(); second.assertCurrent(); second.release()
})

test('successful exports use detached frozen author data and observer DTOs omit runtime fields', async () => {
  const { studio, input } = fixture(), before = cloneModel(input.model), controller = new AbortController(), events = []
  input.options = { signal: controller.signal, chartThemes: studio.chartThemes, onProgress() {}, isCurrent: () => true }
  studio.events.addEvent('CommandExecuted', event => events.push(event))
  const job = deferredWriter(), request = studio.executeCommand(OFFICE_EXPORT_COMMANDS.pdf, input)
  const captured = await job.beginning
  assert.notEqual(captured.model, input.model); assert.deepEqual(captured.model, before)
  assert.equal(captured.options.format, 'pdf'); assert.equal(captured.options.userId, studio.currentUserId)
  assert.equal(captured.options.locale, studio.regionalSettings.region.value)
  input.model.name = 'independent mutation after capture'
  assert.deepEqual(captured.model, before); job.complete(); await request
  assert.equal(events.length, 1)
  for (const field of ['signal', 'chartThemes', 'onProgress', 'isCurrent']) assert.equal(Object.hasOwn(events[0].params.options, field), false)
  assert.equal(studio.editor.history.units[input.model.id]?.undo.length ?? 0, 0)
})

test('live content edits, same-id reopening, identity, registry and watermark changes invalidate in-flight publication', async () => {
  for (const change of ['edit', 'reopen', 'user', 'theme', 'watermark', 'abort']) {
    const { studio, input } = fixture(), controller = new AbortController(); input.options = { signal: controller.signal }
    const job = deferredWriter(), request = studio.executeCommand(OFFICE_EXPORT_COMMANDS.model, input)
    const captured = await job.beginning
    if (change === 'edit') studio.executeCommandSync('sheet.command.set-range-values', { unitId: input.model.id,
      sheetId: input.model.activeSheetId, range: { startRow: 0, startColumn: 0, endRow: 0, endColumn: 0 }, values: [['new content']] })
    if (change === 'reopen') { const snapshot = cloneModel(input.model); studio.disposeUnit(snapshot.id); studio.createWorkbook(snapshot) }
    if (change === 'user') vi.spyOn(studio, 'currentUserId', 'get').mockReturnValue('changed-user')
    if (change === 'theme') studio.chartThemes.registerTheme('changed', { version: 1, themeName: 'changed', theme: { color: ['#ff0000'], axes: [] } })
    if (change === 'watermark') studio.setInstanceSheetWatermark(null)
    if (change === 'abort') controller.abort()
    assert.throws(() => captured.options.isCurrent(createWasmTaskControl('export', 'probe', captured.model.id, 0)),
      error => change === 'abort' ? ['CANCELLED', 'EXPORT_CANCELLED'].includes(error.code) : error.code === 'EXPORT_STALE_RESULT')
    job.complete()
    await assert.rejects(() => request, error => error.code === (change === 'abort' ? 'EXPORT_CANCELLED' : 'EXPORT_STALE_RESULT'))
  }
})

test('service read and output authorization remain active after snapshot capture', async () => {
  for (const action of ['read', 'output']) {
    const { studio, input } = fixture(); let allowed = true
    const guard = () => { if (!allowed) throw new Error('authorization revoked') }
    if (action === 'read') studio.registerContentReadGuard(input.model.id, guard)
    else studio.registerOutputPermissionGuard(input.model.id, guard)
    const job = deferredWriter(), request = studio.executeCommand(OFFICE_EXPORT_COMMANDS.model, input)
    await job.beginning; allowed = false; job.complete()
    await assert.rejects(() => request, error => error.code === 'EXPORT_STALE_RESULT' || /authorization revoked/.test(error.message))
  }
})
