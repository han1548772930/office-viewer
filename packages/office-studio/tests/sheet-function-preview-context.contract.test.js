import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { nodeComputeWorkerOptions } from './fixtures/node-compute-worker.js'

// Drafts for unified validation. Integration cases use the actual Studio,
// public source grants, production Worker and Rust/WASM, with no author commit.
let server, office, references, contexts, preview, formulaOptions
beforeAll(async () => {
  formulaOptions = await nodeComputeWorkerOptions()
  server = await createServer({ server: { middlewareMode: true, watch: null, hmr: false }, appType: 'custom', logLevel: 'error' })
  office = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
  references = await server.ssrLoadModule('/packages/office-studio/src/api/sheet-formula-external-references.ts')
  contexts = await server.ssrLoadModule('/packages/office-studio/src/api/sheet-function-preview-context.ts')
  preview = await server.ssrLoadModule('/packages/office-studio/src/features/sheet-workbench/sheet-function-preview.ts')
})
afterAll(async () => { await server?.close() })
const copy = value => JSON.parse(JSON.stringify(value)), noop = () => {}
const range = { startRow: 0, endRow: 1, startCol: 0, endCol: 0 }
const operand = "'[Preview source.xlsx]Data'!$A$1:$A$2"
const formula = '=SUM(' + operand + ')'
const draft = { name: 'SUM', arguments: [{ id: 'range', text: operand }], functionFormula: formula, formula }
function fixture(t, independent = false, protectedTarget = false) {
  const target = office.createBlankWorkbook(); target.id = 'preview-context-target'; target.calculationMode = 'manual'
  if (protectedTarget) target.sheets[0].nativeProtection = { version: 1, flags: { sheet: true } }
  const studio = new office.OfficeStudio({ workbook: target, formulaRecalculationOptions: formulaOptions })
  const sourceStudio = independent ? new office.OfficeStudio({ formulaRecalculationOptions: formulaOptions }) : studio
  const source = office.createBlankWorkbook(); source.id = 'preview-context-source'; source.name = 'Preview source.xlsx'; source.calculationMode = 'manual'
  source.sheets[0].name = 'Data'; source.sheets[0].cells['0:0'] = office.createCell(0, 0, 41); source.sheets[0].cells['1:0'] = office.createCell(1, 0, 1)
  const opened = sourceStudio.createWorkbook(source, false)
  const grant = independent ? office.shareSheetFormulaReferenceSource(sourceStudio, source.id, studio, target.id) : undefined
  const available = references.sheetExternalFormulaSources(studio, target.id).find(item => item.studio === sourceStudio && item.unitId === source.id)
  t.onTestFinished(() => { grant?.dispose(); if (sourceStudio !== studio) sourceStudio.dispose(); studio.dispose() })
  return { studio, sourceStudio, sourceId: source.id, sourceKey: available.id, sourceSheetId: opened.activeSheetId,
    targetId: target.id, targetSheetId: studio.getWorkbookModel(target.id).activeSheetId, grant }
}
function target(runtime, changes = {}) {
  const { studio, targetId, targetSheetId } = runtime
  return { unitId: targetId, sheetId: targetSheetId, row: 4, column: 5, model: studio.getWorkbookModel(targetId),
    modelRevision: studio.getWorkbookRevision(targetId), userId: studio.currentUserId,
    historyOwner: studio.editor.history.units[targetId], historyGeneration: studio.editor.history.captureSavepoint(targetId).generation, ...changes }
}
function history(runtime) {
  const unit = runtime.studio.editor.history.units[runtime.targetId]
  return { undo: unit.undo.length, redo: unit.redo.length, revision: runtime.studio.getWorkbookRevision(runtime.targetId),
    dirty: runtime.studio.editor.history.isDirty(runtime.targetId) }
}
async function captured(runtime) {
  return references.captureSheetExternalFormulaRange(runtime.studio, runtime.targetId, runtime.sourceKey, runtime.sourceSheetId, range)
}
function computeService(t, runtime) {
  const service = new preview.SheetFunctionPreviewService(runtime.studio.createComputeClient(formulaOptions))
  t.onTestFinished(() => service.dispose())
  return service
}

for (const independent of [false, true]) test(`a ${independent} independent external preview keeps its catalog private and author/history unchanged`, async t => {
  const runtime = fixture(t, independent), receipt = await captured(runtime), source = contexts.captureSheetFunctionPreviewContext(runtime.studio, target(runtime), [receipt], noop)
  t.onTestFinished(() => source.dispose())
  const before = copy(runtime.studio.getWorkbookModel(runtime.targetId)), sourceBefore = copy(runtime.sourceStudio.getWorkbookModel(runtime.sourceId)), depth = history(runtime)
  const prepared = await source.prepareExpressions([formula], noop)
  assert.deepEqual(prepared.formulas, ["=SUM('[1]Data'!$A$1:$A$2)"])
  assert.deepEqual(prepared.workbook.externalLinks.links[0].sheets[0].cells.map(cell => cell.value), ['41', '1'])
  assert.equal(runtime.studio.getWorkbookModel(runtime.targetId).externalLinks, undefined)
  const result = await computeService(t, runtime).calculate(draft, source)
  assert.equal(result.functionResult.value, 42); assert.equal(result.formulaResult.value, 42)
  assert.deepEqual(result.arguments.range.value, { kind: 'array', rows: 2, columns: 1, values: [41, 1] })
  assert.deepEqual(copy(runtime.studio.getWorkbookModel(runtime.targetId)), before)
  assert.deepEqual(copy(runtime.sourceStudio.getWorkbookModel(runtime.sourceId)), sourceBefore)
  assert.deepEqual(history(runtime), depth)
})

test('custom lambda reads use guarded external cache IDs and do not require a fabricated Studio worksheet', async t => {
  const runtime = fixture(t, true), receipt = await captured(runtime)
  const registration = runtime.studio.registerFormulaFunction('APPLY_PREVIEW', (lambda, value) => lambda.executeCustom(value).getValue())
  t.onTestFinished(() => registration.dispose())
  const expression = "=APPLY_PREVIEW(LAMBDA(v,'[Preview source.xlsx]Data'!$A$1+v),1)"
  const request = { name: 'APPLY_PREVIEW', arguments: [
    { id: 'lambda', text: "LAMBDA(v,'[Preview source.xlsx]Data'!$A$1+v)" }, { id: 'value', text: '1' },
  ], functionFormula: expression, formula: expression }
  const before = copy(runtime.studio.getWorkbookModel(runtime.targetId)), depth = history(runtime)
  const source = contexts.captureSheetFunctionPreviewContext(runtime.studio, target(runtime), [receipt], noop)
  t.onTestFinished(() => source.dispose())
  const result = await computeService(t, runtime).calculate(request, source)
  assert.equal(result.functionResult.value, 42); assert.equal(result.arguments.lambda.kind, 'function')
  assert.equal(result.arguments.value.value, 1)
  assert.deepEqual(copy(runtime.studio.getWorkbookModel(runtime.targetId)), before); assert.deepEqual(history(runtime), depth)
})

test('source revocation invalidates one read lease and its observers are released on disposal', async t => {
  const runtime = fixture(t, true), receipt = await captured(runtime), source = contexts.captureSheetFunctionPreviewContext(runtime.studio, target(runtime), [receipt], noop)
  await source.prepareExpressions([formula], noop)
  let invalidations = 0
  const observer = source.onInvalidated(() => invalidations++)
  runtime.grant.dispose()
  assert.equal(invalidations, 1); assert.throws(source.assertCurrent, error => error.code === 'COMPUTE_STALE_RESULT')
  observer.dispose(); source.dispose()
  runtime.sourceStudio.notifyContentReadPermissionChanged(runtime.sourceId)
  assert.equal(invalidations, 1); assert.equal(runtime.studio.getWorkbookModel(runtime.targetId).externalLinks, undefined)
})

test('source read denial clears a captured result lease even when the cache had already been prepared', async t => {
  const runtime = fixture(t, true), receipt = await captured(runtime), source = contexts.captureSheetFunctionPreviewContext(runtime.studio, target(runtime), [receipt], noop)
  t.onTestFinished(() => source.dispose())
  await source.prepareExpressions([formula], noop)
  let invalidations = 0
  source.onInvalidated(() => invalidations++)
  const guard = runtime.sourceStudio.registerContentReadGuard(runtime.sourceId, () => { throw new Error('External preview denied') })
  t.onTestFinished(() => guard.dispose())
  runtime.sourceStudio.notifyContentReadPermissionChanged(runtime.sourceId)
  assert.equal(invalidations, 1); assert.throws(source.assertCurrent, error => error.code === 'COMPUTE_STALE_RESULT')
  assert.equal(runtime.studio.getWorkbookModel(runtime.targetId).externalLinks, undefined)
})

test('closing and reopening the same target ID cannot reuse an old preview owner or history', async t => {
  const runtime = fixture(t), old = target(runtime), source = contexts.captureSheetFunctionPreviewContext(runtime.studio, old, [], noop)
  t.onTestFinished(() => source.dispose())
  const before = copy(old.model)
  runtime.studio.disposeUnit(runtime.targetId); runtime.studio.createWorkbook(before, true)
  assert.notEqual(runtime.studio.editor.history.units[runtime.targetId], old.historyOwner)
  assert.throws(source.assertCurrent, error => error.code === 'COMPUTE_STALE_RESULT')
  assert.deepEqual(copy(runtime.studio.getWorkbookModel(runtime.targetId)), before)
  assert.equal(history(runtime).undo, 0)
})

test('a history replacement and a reentrant target ACL both reject the captured model before any preview publication', async t => {
  const runtime = fixture(t), old = target(runtime)
  const source = contexts.captureSheetFunctionPreviewContext(runtime.studio, old, [], noop)
  runtime.studio.editor.history.clear(runtime.targetId)
  assert.throws(source.assertCurrent, error => error.code === 'COMPUTE_STALE_RESULT')
  source.dispose()
  const before = copy(runtime.studio.getWorkbookModel(runtime.targetId)), depth = history(runtime)
  const capturedTarget = target(runtime)
  const guard = runtime.studio.registerContentReadGuard(runtime.targetId, () => {
    guard.dispose(); runtime.studio.disposeUnit(runtime.targetId); runtime.studio.createWorkbook(before, true)
  })
  t.onTestFinished(() => guard.dispose())
  assert.throws(() => contexts.captureSheetFunctionPreviewContext(runtime.studio, capturedTarget, [], noop), error => error.code === 'COMPUTE_STALE_RESULT')
  assert.deepEqual(copy(runtime.studio.getWorkbookModel(runtime.targetId)), before)
  assert.equal(history(runtime).undo, depth.undo)
})

test('native locked cells and invalid coordinates cannot become preview targets', t => {
  const runtime = fixture(t, false, true)
  assert.throws(() => contexts.captureSheetFunctionPreviewContext(runtime.studio, target(runtime), [], noop), /不可编辑/)
  for (const changes of [{ row: -1 }, { column: 16_384 }, { row: 1.5 }, { modelRevision: -1 }]) {
    assert.throws(() => contexts.captureSheetFunctionPreviewContext(runtime.studio, target(runtime, changes), [], noop), error => error.code === 'COMPUTE_INVALID_INPUT')
  }
})

test('a transport replacement during private preparation invalidates the old context and leaves the author untouched', async t => {
  const runtime = fixture(t), before = copy(runtime.studio.getWorkbookModel(runtime.targetId)), depth = history(runtime)
  const source = contexts.captureSheetFunctionPreviewContext(runtime.studio, target(runtime), [], noop), service = computeService(t, runtime)
  t.onTestFinished(() => source.dispose())
  const original = source.prepareExpressions
  let registration
  source.prepareExpressions = async (...args) => {
    registration = runtime.studio.provideService(office.OFFICE_PLATFORM_SERVICES.computeWorker, () => { throw new Error('Old context must not dispatch') })
    return original(...args)
  }
  t.onTestFinished(() => registration?.dispose())
  await assert.rejects(service.calculate({ name: 'IF', arguments: [], functionFormula: '=IF(TRUE,7,8)' }, source),
    error => error.code === 'COMPUTE_STALE_RESULT' || error.code === 'COMPUTE_CANCELLED')
  assert.deepEqual(copy(runtime.studio.getWorkbookModel(runtime.targetId)), before); assert.deepEqual(history(runtime), depth)
})
