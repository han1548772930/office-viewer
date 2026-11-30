import { assertModelSnapshot } from './fixtures/assert-model-snapshot.mjs'
// Deferred public/runtime/author/history boundaries. The fake host below proves
// routing only; actual Canvas, browser printing and Office remain separate.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createSheetPrintSettings, normalizeSheetPrintLayout } from '../src/features/sheet-print/sheet-print-model.ts'
import { SHEET_PRINT_COMMANDS } from '../src/features/sheet-print/sheet-print-commands.ts'
import { bindSheetPrintEditor, getSheetPrintRuntimeSettings } from '../src/api/sheet-print-editors.ts'
import { sheetPrintPublicLayoutConfig } from '../src/api/sheet-print-public.ts'
import { toExcelWorkbookView, applyExcelWorkbookView } from '../src/services/excelViewAdapter.ts'

function host(t, readonly = false) {
  const model = createBlankWorkbook(); model.id = 'print-shared'
  if (readonly) model.sheets[0].worksheetProtection = { id: 'readonly', permissionId: 'readonly', unitType: 'worksheet', ownerUserId: 'owner', allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView' }
  const studio = new OfficeStudio({ workbook: model, currentUserId: 'reader' }), api = FOffice.newAPI(studio)
  t.onTestFinished(() => studio.dispose())
  return { studio, api, book: api.getActiveWorkbook(), id: model.id, sheetId: model.sheets[0].id }
}

test('public JS Infinity and Column coordinates roundtrip through finite canonical print settings', () => {
  const canonical = normalizeSheetPrintLayout({ maxRowsEachPage: Infinity, maxColumnsEachPage: Infinity,
    subUnitIds: [{ id: 'sheet', range: { startRow: 0, endRow: 9, startColumn: 2, endColumn: 5 } }] })
  assert.equal(canonical.maxRowsEachPage, null); assert.equal(canonical.maxColumnsEachPage, null)
  const payload = sheetPrintPublicLayoutConfig(canonical)
  assert.equal(payload.maxRowsEachPage, Infinity); assert.equal(payload.maxColumnsEachPage, Infinity)
  assert.deepEqual(payload.subUnitIds[0].range, { startRow: 0, endRow: 9, startColumn: 2, endColumn: 5 })
  assert.deepEqual(normalizeSheetPrintLayout(payload), canonical)
})

test('the fixed config facade uses shared instance state even for readonly books and creates no content history', t => {
  const state = host(t, true), before = cloneModel(state.studio.getWorkbookModel(state.id)), history = cloneModel(state.studio.editor.history.units[state.id])
  assert.throws(() => state.studio.assertCanEditWorksheet(state.id, state.sheetId), /编辑权限/)
  assert.equal(state.book.updatePrintConfig({ paperSize: 'A3', maxRowsEachPage: Infinity }), state.book)
  assert.equal(state.book.updatePrintRenderConfig({ gridlines: false }), state.book)
  const peer = state.api.createWorkbook({ id: 'print-peer', name: 'Peer' })
  assert.equal(getSheetPrintRuntimeSettings(state.studio, state.id).layout.paperSize, 'A3')
  assert.equal(getSheetPrintRuntimeSettings(state.studio, peer.getId()).layout.paperSize, 'A3')
  assert.equal(getSheetPrintRuntimeSettings(state.studio, peer.getId()).render.gridlines, false)
  assertModelSnapshot(state.studio.getWorkbookModel(state.id), before); assertModelSnapshot(state.studio.editor.history.units[state.id], history)
})

test('explicit author settings use one history while later runtime overrides do not change author undo or save content', t => {
  const state = host(t), initial = state.studio.editor.history.units[state.id].undo.length, settings = createSheetPrintSettings()
  settings.layout.paperSize = 'A5'
  state.studio.executeCommandSync(SHEET_PRINT_COMMANDS.set, { unitId: state.id, settings })
  state.book.updatePrintConfig({ paperSize: 'Letter' })
  assert.equal(state.studio.editor.history.units[state.id].undo.length, initial + 1)
  assert.equal(state.book.save().printSettings.layout.paperSize, 'A5')
  assert.equal(getSheetPrintRuntimeSettings(state.studio, state.id).layout.paperSize, 'Letter')
  state.book.undo(); assert.equal(state.studio.getWorkbookModel(state.id).printSettings, undefined)
  assert.equal(getSheetPrintRuntimeSettings(state.studio, state.id).layout.paperSize, 'Letter')
})

test('author print settings preserve omission and explicit view clearing without mutating incoming models', () => {
  const model = createBlankWorkbook(); model.printSettings = createSheetPrintSettings(); model.printSettings.layout.paperSize = 'A3'
  const before = cloneModel(model), view = toExcelWorkbookView(model); delete view.printSettings
  assert.deepEqual(applyExcelWorkbookView(model, view).printSettings, model.printSettings)
  view.printSettings = null; assert.equal(applyExcelWorkbookView(model, view).printSettings, undefined)
  assert.deepEqual(model, before)
})

test('headless dialog opening reports no bound owner and dispatches only to the correct mounted owner', async t => {
  const state = host(t); assert.equal(await state.book.openPrintDialog(), false)
  const requests = [], binding = bindSheetPrintEditor(state.studio, state.id, { execute(action, input) { requests.push([action, input.unitId]); return action === 'open' } })
  t.onTestFinished(() => binding.dispose())
  assert.equal(await state.book.openPrintDialog(), true); state.book.closePrintDialog()
  assert.deepEqual(requests, [['open', state.id], ['cancel', state.id]])
})

test('a denied print capability prevents dialog dispatch while cancel remains available to release an old task', async t => {
  const state = host(t), actions = [], binding = bindSheetPrintEditor(state.studio, state.id, { execute(action) { actions.push(action); return true } })
  t.onTestFinished(() => binding.dispose()); state.studio.setWorkbookOutputPermissions(state.id, { print: false })
  await assert.rejects(state.book.openPrintDialog(), /打印权限/); assert.deepEqual(actions, [])
  state.book.closePrintDialog(); assert.deepEqual(actions, ['cancel'])
})

test('range screenshot facade translates coordinates, rejects accessor options, and preserves legitimate headless false', t => {
  const state = host(t), range = state.book.getActiveSheet().getRange('C2:D5')
  assert.equal(range.getScreenshot(), false)
  const requests = [], binding = bindSheetPrintEditor(state.studio, state.id, { execute() { return false }, getScreenshot(options) { requests.push(options); return false } })
  t.onTestFinished(() => binding.dispose())
  assert.equal(range.getScreenshot({ includeHeaders: true }), false)
  assert.deepEqual(requests[0], { sheetId: state.sheetId, range: { startRow: 1, endRow: 4, startCol: 2, endCol: 3 }, includeHeaders: true })
  let reads = 0; const invalid = Object.defineProperty({}, 'includeHeaders', { enumerable: true, get() { reads++; return true } })
  assert.throws(() => range.getScreenshot(invalid), /截图选项/); assert.equal(reads, 0)
})
