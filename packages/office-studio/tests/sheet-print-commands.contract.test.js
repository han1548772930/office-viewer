import assert from 'node:assert/strict'
import { beforeAll, afterAll, afterEach, test } from 'vitest'
import { createServer } from 'vite'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { createSheetPrintSettings } from '../src/features/sheet-print/sheet-print-model.ts'
import { SHEET_PRINT_COMMANDS as commands } from '../src/features/sheet-print/sheet-print-commands.ts'
let server, OfficeStudio, FWorkbook, editors
const studios = new Set()
beforeAll(async () => {
  server = await createServer({ cacheDir: 'node_modules/.vite/sheet-print-commands', optimizeDeps: { noDiscovery: true }, server: { middlewareMode: true, hmr: false, ws: false }, appType: 'custom', logLevel: 'error' })
  ;({ OfficeStudio } = await server.ssrLoadModule('/packages/office-studio/src/api/office-studio.ts'))
  ;({ FWorkbook } = await server.ssrLoadModule('/packages/office-studio/src/api/facade.ts'))
  editors = await server.ssrLoadModule('/packages/office-studio/src/api/sheet-print-editors.ts')
})
afterEach(() => { for (const studio of studios) studio.dispose(); studios.clear() })
afterAll(async () => server?.close())
function open() { const book = createBlankWorkbook(); book.id = 'print-command'; book.activeSheetId = book.sheets[0].id = 's'; book.calculationMode = 'manual'; book.sheets[0].cells['0:0'] = createCell(0, 0, 'Unchanged'); const studio = new OfficeStudio({ workbook: book }); studios.add(studio); return studio }
const history = api => api.editor.history.units[api.activeWorkbookId]?.undo.length ?? 0
test('explicit author settings make one isolated history entry and survive undo/redo', () => {
  const api = open(), id = api.activeWorkbookId, source = JSON.stringify(api.getWorkbookModel(id).sheets), next = createSheetPrintSettings(); next.layout.direction = 'Landscape'
  const before = history(api); assert.equal(api.executeCommandSync(commands.set, { unitId: id, settings: next }), true); assert.equal(history(api), before + 1)
  assert.equal(JSON.stringify(api.getWorkbookModel(id).sheets), source); api.undo('workbook', id); assert.equal(api.getWorkbookModel(id).printSettings, undefined)
  api.redo('workbook', id); assert.equal(api.getWorkbookModel(id).printSettings.layout.direction, 'Landscape')
})
test('author no-op, stale revisions and malformed DTOs cannot create content history', () => {
  const api = open(), id = api.activeWorkbookId, next = createSheetPrintSettings(); api.executeCommandSync(commands.set, { unitId: id, settings: next }); const before = history(api)
  assert.equal(api.executeCommandSync(commands.set, { unitId: id, settings: next }), false)
  assert.throws(() => api.executeCommandSync(commands.set, { unitId: id, settings: next, expectedRevision: api.getWorkbookRevision(id) + 1 }))
  assert.throws(() => api.executeCommandSync(commands.set, { unitId: id, settings: next, layoutConfig: {} })); assert.equal(history(api), before)
})
test('fixed configuration facades use instance operations and leave snapshots/history unchanged', () => {
  const api = open(), id = api.activeWorkbookId, book = new FWorkbook(api, id), before = JSON.stringify(api.getWorkbookModel(id)), undo = history(api)
  assert.equal(book.updatePrintConfig({ direction: 'Landscape' }), book); assert.equal(book.updatePrintRenderConfig({ gridlines: false }), book)
  assert.equal(JSON.stringify(api.getWorkbookModel(id)), before); assert.equal(history(api), undo); assert.equal(editors.getSheetPrintRuntimeSettings(api, id).render.gridlines, false)
})
test('print and screenshot operations share one mounted editor and separate output permissions', async () => {
  const api = open(), id = api.activeWorkbookId, calls = []; editors.bindSheetPrintEditor(api, id, { execute: (action, input) => { calls.push([action, input.unitId]); return true }, saveScreenshotToClipboard: async () => true })
  api.executeCommandSync(commands.print, { unitId: id }); assert.deepEqual(calls, [['print', id]])
  api.setWorkbookOutputPermissions(id, { print: false, export: true }); assert.throws(() => api.executeCommandSync(commands.print, { unitId: id }))
  assert.equal(await editors.requestSheetPrintClipboardScreenshot(api, id), true)
})
test('explicit author deletion emits the settings event while runtime operations do not impersonate author changes', () => {
  const api = open(), id = api.activeWorkbookId, events = []; api.events.addEvent('SheetPrintSettingsChanged', event => events.push(event))
  api.executeCommandSync(commands.updateLayout, { unitId: id, layoutConfig: { scale: 'FitPage' } }); assert.equal(events.length, 0)
  api.executeCommandSync(commands.set, { unitId: id, settings: createSheetPrintSettings() }); api.executeCommandSync(commands.set, { unitId: id, settings: null })
  assert.equal(events.length, 2); assert.equal(events[1].settings, null)
})
