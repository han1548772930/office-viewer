import assert from 'node:assert/strict'
import { resolve } from 'node:path'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { reactive } from 'vue'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'

let server, api, sources, publication, keys
beforeAll(async () => {
  server = await createServer({ configFile: resolve(process.cwd(), 'vite.config.ts'), root: process.cwd(),
    server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  ;[api, sources, publication, keys] = await Promise.all([
    server.ssrLoadModule('/packages/office-studio/src/index.ts'),
    server.ssrLoadModule('/packages/office-studio/src/services/workbook-workbench-view-source.ts'),
    server.ssrLoadModule('/packages/office-studio/src/services/workbook-view-publication.ts'),
    server.ssrLoadModule('/examples/workbench/src/workspace-unit-key.ts'),
  ])
})
afterAll(async () => { await server?.close() })
const copy = value => JSON.parse(JSON.stringify(value))
function setup() {
  const workbook = createBlankWorkbook(); workbook.id = 'workbench-source'; workbook.calculationMode = 'manual'
  workbook.sheets[0].rowCount = 20; workbook.sheets[0].columnCount = 10
  workbook.sheets[0].cells['0:0'] = createCell(0, 0, 'Author input')
  const other = copy(workbook.sheets[0]); other.id = 'other-sheet'; other.name = 'Other'; workbook.sheets.push(other)
  const studio = new api.OfficeStudio({ workbook, region: 'zh-CN', initialFormulaComputing: api.CalculationMode.NO_CALCULATION })
  return { studio, unitId: workbook.id, source: sources.createWorkbookWorkbenchViewSource() }
}

test('a private workbench source consumes prepared data without sharing it with another UI or its author', async () => {
  const { studio, unitId, source } = setup()
  try {
    const model = studio.getWorkbookModel(unitId), before = copy(model)
    await publication.prepareWorkbookViewPublication(model, { unitId, modelRevision: studio.getWorkbookRevision(unitId), region: 'zh-CN' })
    const view = source.read(model, studio)
    assert.equal(source.read(reactive(model), studio), view)
    const other = sources.createWorkbookWorkbenchViewSource().read(model, studio)
    assert.notEqual(view, other); assert.notEqual(view.sheets[0].cells, other.sheets[0].cells)
    view.sheets[0].cells.A1.background = '#123456'
    assert.deepEqual(copy(model), before); assert.notEqual(other.sheets[0].cells.A1.background, '#123456')
  } finally { studio.dispose() }
})

test('selection and active-sheet replacements retain a displayed content revision, while stale authors cannot claim it', () => {
  const { studio, unitId, source } = setup()
  try {
    const original = studio.getWorkbookModel(unitId), view = source.read(original, studio), displayed = copy(view)
    source.copyContext(displayed, view)
    const revision = studio.getWorkbookRevision(unitId), history = studio.editor.history.units[unitId]
    studio.setSelections(unitId, 'other-sheet', [{ startRow: 6, endRow: 7, startColumn: 3, endColumn: 4 }], { primary: { row: 7, column: 4 } })
    const next = studio.getWorkbookModel(unitId)
    assert.equal(studio.getWorkbookRevision(unitId), revision); assert.equal(studio.editor.history.units[unitId], history)
    assert.equal(source.isDisplayed(reactive(displayed), next, studio), true)
    assert.equal(source.context(copy(next), studio), undefined); assert.equal(source.isDisplayed(displayed, original, studio), false)
    assert.equal(displayed.activeSheetId, original.activeSheetId)
    assert.equal(studio.getSelectionState(unitId, 'other-sheet').primary.column, 4)
  } finally { studio.dispose() }
})

test('an asynchronous content publication, undo and redo each require the actual replacement author', async () => {
  const { studio, unitId, source } = setup()
  try {
    const before = copy(studio.getWorkbookModel(unitId)), first = source.read(studio.getWorkbookModel(unitId), studio)
    assert.equal(await studio.commitWorkbookAsync(unitId, 'Prepared view input', draft => {
      draft.sheets[0].cells['0:0'].value = 'Prepared input'
    }, { recalculate: false, prepareAsyncView: true }), true)
    const model = studio.getWorkbookModel(unitId), after = copy(model), prepared = source.read(model, studio)
    assert.equal(prepared.sheets[0].cells.A1.value, 'Prepared input'); assert.equal(source.isDisplayed(first, model, studio), false)
    const local = copy(prepared); source.copyContext(local, prepared)
    assert.equal(source.isDisplayed(local, model, studio), true); assert.equal(studio.editor.history.units[unitId].undo.length, 1)
    studio.editor.history.undo(unitId)
    assert.equal(source.isDisplayed(local, studio.getWorkbookModel(unitId), studio), false)
    assert.deepEqual(copy(studio.getWorkbookModel(unitId)), before)
    studio.editor.history.redo(unitId)
    assert.deepEqual(copy(studio.getWorkbookModel(unitId)), after)
    assert.equal(source.read(studio.getWorkbookModel(unitId), studio).sheets[0].cells.A1.value, 'Prepared input')
  } finally { studio.dispose() }
})

test('history-owner and region changes revoke displayed state even when the ID and content revision are unchanged', () => {
  const { studio, unitId, source } = setup()
  try {
    const model = studio.getWorkbookModel(unitId), first = source.read(model, studio), revision = studio.getWorkbookRevision(unitId)
    studio.editor.history.clear(unitId)
    assert.equal(studio.getWorkbookRevision(unitId), revision); assert.equal(source.isDisplayed(first, model, studio), false)
    const next = source.read(model, studio)
    assert.equal(source.retainsSession(first, next), false)
    studio.regionalSettings.setRegion('en-US')
    assert.equal(source.isDisplayed(next, model, studio), false)
    studio.dispose()
    assert.equal(source.context(model, studio), undefined)
  } finally { if (!studio.isDisposed) studio.dispose() }
})

test('workspace keys use raw history owners rather than changing snapshots, generations or proxy wrappers', () => {
  const key = keys.createWorkspaceUnitKey(), owner = { generation: 1 }, proxy = reactive(owner)
  const first = key('workbook', 'same-id', owner)
  owner.generation++
  assert.equal(key('workbook', 'same-id', proxy), first)
  assert.notEqual(key('workbook', 'same-id', {}), first)
  assert.notEqual(key('document', 'same-id', owner), first)
})

test('legacy detached view inputs retain independent projections without gaining a Studio author lease', () => {
  const { studio, unitId, source } = setup()
  try {
    const model = copy(studio.getWorkbookModel(unitId)), first = source.read(model), next = source.read(model)
    assert.notEqual(first, next); assert.equal(source.isDisplayed(first, model, studio), false)
    assert.equal(source.retainsSession(first, next), true)
    first.sheets[0].cells.A1.value = 'Detached edit'; assert.equal(model.sheets[0].cells['0:0'].value, 'Author input')
  } finally { studio.dispose() }
})
