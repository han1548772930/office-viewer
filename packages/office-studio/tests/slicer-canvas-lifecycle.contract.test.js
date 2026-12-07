import assert from 'node:assert/strict'
import { afterAll, beforeAll, test, vi } from 'vitest'
import { createServer } from 'vite'
import { effectScope, shallowRef } from 'vue'
import { nodeComputeWorkerOptions } from './fixtures/node-compute-worker.js'
import { slicerDrawingWorkbook } from './fixtures/slicer-drawing-model-fixture.js'

let server, sdk, canvas, panel, computeOptions
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  ;[sdk, canvas, panel] = await Promise.all([
    '/packages/office-studio/src/index.ts',
    '/packages/office-studio/src/features/slicer/use-slicer-canvas-data.ts',
    '/packages/office-studio/src/features/pivot/services/pivot-table-panel-host.ts',
  ].map(path => server.ssrLoadModule(path)))
  computeOptions = await nodeComputeWorkerOptions()
})
afterAll(async () => { await server?.close() })

function setup(t, workbook) {
  workbook.calculationMode = 'manual'
  const compute = new sdk.OfficeComputeClient(computeOptions)
  const studio = new sdk.OfficeStudio({ workbook, currentUserId: 'owner', computeClient: compute,
    formulaRecalculationOptions: computeOptions })
  const view = shallowRef(sdk.toExcelWorkbookView(studio.getWorkbookModel(workbook.id)))
  const sheetId = shallowRef(view.value.activeSheetId)
  const scope = effectScope()
  const context = { studio: () => studio, unitId: () => workbook.id, sheetId: () => sheetId.value,
    sheet: () => view.value.sheets.find(sheet => sheet.id === sheetId.value), view: () => view.value, active: () => true }
  const data = scope.run(() => canvas.useSlicerCanvasData(context))
  const book = sdk.FOffice.newAPI(studio).getWorkbook(workbook.id)
  t.onTestFinished(() => { scope.stop(); studio.dispose(); compute.dispose() })
  return { studio, view, sheetId, data, book, context }
}

test('empty Canvas hosts tolerate both model-first and view-first worksheet navigation', t => {
  const workbook = sdk.createBlankWorkbook()
  workbook.id = 'empty-canvas-lifecycle'
  const firstId = workbook.sheets[0].id
  const h = setup(t, workbook)
  assert.doesNotThrow(() => h.book.insertSheet('Second'))
  const next = sdk.toExcelWorkbookView(h.studio.getWorkbookModel(workbook.id))
  assert.notEqual(next.activeSheetId, firstId)
  assert.deepEqual(h.data.controls.value, [])
  assert.doesNotThrow(() => { h.view.value = next; h.sheetId.value = next.activeSheetId })
  assert.doesNotThrow(() => { h.sheetId.value = firstId })
  assert.doesNotThrow(() => h.book.getSheetBySheetId(firstId).activate())
  assert.doesNotThrow(() => { h.view.value = sdk.toExcelWorkbookView(h.studio.getWorkbookModel(workbook.id)) })
  assert.deepEqual(h.data.controls.value, [])
})

test('an empty standalone Canvas does not project cell data during selection or workbook changes', t => {
  const view = shallowRef(sdk.toExcelWorkbookView(sdk.createBlankWorkbook()))
  const sheetId = view.value.activeSheetId, navigation = shallowRef('A1'), scope = effectScope()
  let cellReads = 0
  Object.defineProperty(view.value.sheets[0], 'cells', { enumerable: true, get() { cellReads++; return {} } })
  const standalone = { read: () => ({ view: view.value, unitId: 'empty-standalone', sheetId, userId: 'owner', region: 'zh-CN',
    revision: 1, navigationKey: navigation.value, active: true }) }
  const data = scope.run(() => canvas.useSlicerCanvasData({ studio: () => undefined, standalone: () => standalone,
    unitId: () => 'empty-standalone', sheetId: () => sheetId, sheet: () => view.value.sheets[0], view: () => view.value, active: () => true }))
  t.onTestFinished(() => scope.stop())
  assert.deepEqual(data.controls.value, [])
  assert.equal(cellReads, 0)
  navigation.value = 'B2:B100002'
  view.value = { ...view.value }
  assert.deepEqual(data.controls.value, [])
  assert.equal(cellReads, 0)
})

test('live slicer and timeline windows release a transitioning host and reload after navigation settles', async t => {
  const workbook = slicerDrawingWorkbook({ id: 'live-canvas-lifecycle', affine: false })
  const h = setup(t, workbook), hostId = h.sheetId.value
  const oldOwner = panel.capturePivotTablePanelOwner({ studio: () => h.studio, workbookId: () => workbook.id,
    sheetId: () => h.sheetId.value, active: () => true, standalone: () => undefined })
  const labels = () => h.data.controls.value.find(control => control.model.id === 's')?.memberWindow?.items.map(item => item.label)
  await vi.waitFor(() => assert.deepEqual(labels(), ['North', 'South']), { timeout: 8000 })
  await vi.waitFor(() => assert.equal(h.data.controls.value.find(control => control.model.id === 't').timeline.interactive, true), { timeout: 8000 })
  assert.doesNotThrow(() => h.book.getSheetBySheetId('dates').activate())
  assert.deepEqual(h.data.controls.value, [])
  assert.throws(() => oldOwner.context(), error => error.code === 'COMPUTE_STALE_RESULT')
  assert.doesNotThrow(() => { h.view.value = sdk.toExcelWorkbookView(h.studio.getWorkbookModel(workbook.id)); h.sheetId.value = 'dates' })
  assert.deepEqual(h.data.controls.value, [])
  assert.doesNotThrow(() => { h.sheetId.value = hostId })
  assert.deepEqual(h.data.controls.value, [])
  assert.doesNotThrow(() => h.book.getSheetBySheetId(hostId).activate())
  assert.doesNotThrow(() => { h.view.value = sdk.toExcelWorkbookView(h.studio.getWorkbookModel(workbook.id)) })
  await vi.waitFor(() => assert.deepEqual(labels(), ['North', 'South']), { timeout: 8000 })
  assert.deepEqual(h.data.controls.value.map(control => control.model.id), ['s', 't'])
})
