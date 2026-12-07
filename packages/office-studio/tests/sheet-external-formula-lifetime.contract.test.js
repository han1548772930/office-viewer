import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { nodeComputeWorkerOptions } from './fixtures/node-compute-worker.js'

// Drafts for the unified validation phase: one source cache belongs to the
// destination's captured revision and lifetime, including an independent Studio.
let server, office, references, formulaRecalculationOptions
beforeAll(async () => {
  formulaRecalculationOptions = await nodeComputeWorkerOptions()
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  office = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
  references = await server.ssrLoadModule('/packages/office-studio/src/api/sheet-formula-external-references.ts')
})
afterAll(async () => { await server?.close() })
const copy = value => JSON.parse(JSON.stringify(value))
const range = { startRow: 0, endRow: 0, startCol: 0, endCol: 0 }

function fixture(t, separate = false, options = {}) {
  const target = office.createBlankWorkbook(); target.id = 'formula-lifetime-target'; target.calculationMode = 'manual'
  const studio = new office.OfficeStudio({ workbook: target, formulaRecalculationOptions, ...options })
  const sourceStudio = separate ? new office.OfficeStudio({ formulaRecalculationOptions, ...options }) : studio
  const source = office.createBlankWorkbook(); source.id = 'formula-lifetime-source'; source.name = 'Lifetime source.xlsx'; source.calculationMode = 'manual'
  source.sheets[0].name = 'Source'; source.sheets[0].cells['0:0'] = office.createCell(0, 0, 42)
  const opened = sourceStudio.createWorkbook(source, false)
  const grant = separate ? office.shareSheetFormulaReferenceSource(sourceStudio, opened.id, studio, target.id) : undefined
  t.onTestFinished(() => { grant?.dispose(); if (sourceStudio !== studio) sourceStudio.dispose(); studio.dispose() })
  const available = references.sheetExternalFormulaSources(studio, target.id).find(item => item.studio === sourceStudio && item.unitId === source.id)
  return { studio, sourceStudio, targetId: target.id, sourceId: available.id, sourceSheetId: opened.activeSheetId,
    targetSheetId: studio.getWorkbookModel(target.id).activeSheetId }
}

function input(runtime, receipt) {
  return references.bindSheetExternalFormulaPicks({ unitId: runtime.targetId, sheetId: runtime.targetSheetId, row: 0, column: 0,
    input: "='[Lifetime source.xlsx]Source'!$A$1" }, [receipt])
}
function history(runtime) {
  const unit = runtime.studio.editor.history.units[runtime.targetId]
  return { undo: unit.undo.length, redo: unit.redo.length, revision: runtime.studio.getWorkbookRevision(runtime.targetId) }
}

for (const separate of [false, true]) test(`closing and reopening a ${separate} independent target cannot reuse an external source receipt`, async t => {
  const runtime = fixture(t, separate), { studio, targetId, sourceId, sourceSheetId } = runtime
  const receipt = await references.captureSheetExternalFormulaRange(studio, targetId, sourceId, sourceSheetId, range)
  const snapshot = copy(studio.getWorkbookModel(targetId))
  studio.disposeUnit(targetId); studio.createWorkbook(snapshot, true)
  const before = history(runtime)
  assert.throws(() => studio.executeCommandSync(office.COMMIT_SHEET_CELL_INPUT_COMMAND, input(runtime, receipt)), /目标工作簿|共享引用|授权已撤回/)
  assert.deepEqual(copy(studio.getWorkbookModel(targetId)), snapshot)
  assert.deepEqual(history(runtime), before)
})

test('an async capture drops both its cache and command receipt when the target changes during preparation', async t => {
  const runtime = fixture(t), { studio, targetId, sourceId, sourceSheetId } = runtime
  const snapshot = copy(studio.getWorkbookModel(targetId))
  let replaced = false
  await assert.rejects(references.captureSheetExternalFormulaRange(studio, targetId, sourceId, sourceSheetId, range, () => {
    if (replaced) return
    replaced = true; studio.disposeUnit(targetId); studio.createWorkbook(snapshot, true)
  }), /目标工作簿/)
  assert.equal(replaced, true)
  assert.deepEqual(copy(studio.getWorkbookModel(targetId)), snapshot)
  assert.equal(history(runtime).undo, 0)
})

test('changing the target after capture keeps the later edit and rejects the stale formula draft', async t => {
  const runtime = fixture(t), { studio, targetId, sourceId, sourceSheetId } = runtime
  const receipt = await references.captureSheetExternalFormulaRange(studio, targetId, sourceId, sourceSheetId, range)
  office.FOffice.newAPI(studio).getActiveWorkbook().getActiveSheet().getRange('B1').setValue('later edit')
  const before = copy(studio.getWorkbookModel(targetId)), depth = history(runtime)
  assert.throws(() => studio.executeCommandSync(office.COMMIT_SHEET_CELL_INPUT_COMMAND, input(runtime, receipt)), /目标工作簿/)
  assert.deepEqual(copy(studio.getWorkbookModel(targetId)), before)
  assert.deepEqual(history(runtime), depth)
})

test('a target read guard that replaces its workbook cannot publish the source cache into the replacement', async t => {
  const runtime = fixture(t), { studio, targetId, sourceId, sourceSheetId } = runtime
  const receipt = await references.captureSheetExternalFormulaRange(studio, targetId, sourceId, sourceSheetId, range)
  const snapshot = copy(studio.getWorkbookModel(targetId))
  const guard = studio.registerContentReadGuard(targetId, () => {
    guard.dispose(); studio.disposeUnit(targetId); studio.createWorkbook(snapshot, true)
  })
  t.onTestFinished(() => guard.dispose())
  assert.throws(() => studio.executeCommandSync(office.COMMIT_SHEET_CELL_INPUT_COMMAND, input(runtime, receipt)), /目标工作簿|输入目标/)
  assert.deepEqual(copy(studio.getWorkbookModel(targetId)), snapshot)
  assert.equal(history(runtime).undo, 0)
})

test('a verified identity change retires shared source authority and leaves both workbooks untouched', async t => {
  const runtime = fixture(t, true, { currentUserId: 'local', bindServerIdentityOnFirstLogin: true })
  const { studio, sourceStudio, targetId, sourceId, sourceSheetId } = runtime
  const receipt = await references.captureSheetExternalFormulaRange(studio, targetId, sourceId, sourceSheetId, range)
  const before = copy(studio.getWorkbookModel(targetId)), source = copy(sourceStudio.getWorkbookModel('formula-lifetime-source'))
  assert.equal(studio.bindAuthenticatedServerIdentity('verified'), true)
  assert.equal(references.sheetExternalFormulaSources(studio, targetId).some(item => item.studio === sourceStudio), false)
  assert.throws(() => studio.executeCommandSync(office.COMMIT_SHEET_CELL_INPUT_COMMAND, input(runtime, receipt)), /目标工作簿|共享引用|授权已撤回/)
  assert.deepEqual(copy(studio.getWorkbookModel(targetId)), before)
  assert.deepEqual(copy(sourceStudio.getWorkbookModel('formula-lifetime-source')), source)
  assert.equal(history(runtime).undo, 0)
  assert.equal(sourceStudio.bindAuthenticatedServerIdentity('verified'), true)
  const renewed = office.shareSheetFormulaReferenceSource(sourceStudio, 'formula-lifetime-source', studio, targetId)
  assert.equal(references.sheetExternalFormulaSources(studio, targetId).some(item => item.studio === sourceStudio), true)
  renewed.dispose()
  assert.equal(references.sheetExternalFormulaSources(studio, targetId).some(item => item.studio === sourceStudio), false)
})
