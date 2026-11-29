import assert from 'node:assert/strict'
import { test } from 'vitest'
import { bindSheetPrintEditor, clearSheetPrintEditors, getSheetPrintRuntimeGeneration, getSheetPrintRuntimeSettings, updateSheetPrintRuntimeSettings, requestSheetPrintAction, requestSheetPrintScreenshot, requestSheetPrintClipboardScreenshot } from '../src/api/sheet-print-editors.ts'
import { createSheetPrintSettings } from '../src/features/sheet-print/sheet-print-model.ts'
const fakeApi = () => {
  const models = new Map([['a', { printSettings: createSheetPrintSettings() }], ['b', { printSettings: createSheetPrintSettings() }]])
  return { isDisposed: false, getWorkbookModel: id => models.get(id), models }
}
const input = id => ({ unitId: id })
test('temporary facade preferences are shared by api instance without author edits', () => {
  const api = fakeApi(), before = JSON.stringify([...api.models]), other = fakeApi()
  updateSheetPrintRuntimeSettings(api, 'a', { unitId: 'a', layoutConfig: { direction: 'Landscape', maxRowsEachPage: Infinity } })
  assert.equal(getSheetPrintRuntimeSettings(api, 'b').layout.direction, 'Landscape'); assert.equal(getSheetPrintRuntimeSettings(other, 'a').layout.direction, 'Portrait')
  assert.equal(JSON.stringify([...api.models]), before); assert.equal(getSheetPrintRuntimeGeneration(api), 1)
})
test('runtime getters detach nested config and preserve unrelated per-book native settings', () => {
  const api = fakeApi(); api.models.get('b').printSettings.sheets = { native: { repeatRows: { start: 0, end: 2 } } }
  updateSheetPrintRuntimeSettings(api, 'a', { unitId: 'a', renderConfig: { gridlines: false } })
  const first = getSheetPrintRuntimeSettings(api, 'b'); first.layout.freeze.length = 0
  assert.deepEqual(getSheetPrintRuntimeSettings(api, 'b').layout.freeze, ['Row', 'Column']); assert.equal(first.sheets.native.repeatRows.end, 2)
})
test('dialog preview changes feed shared preferences while new local print areas remain detached', () => {
  const api = fakeApi(), next = getSheetPrintRuntimeSettings(api, 'a'); next.layout.scale = 'FitPage'; next.sheets = { a: { printAreas: [{ startRow: 0, endRow: 3, startCol: 0, endCol: 2 }] } }
  const result = updateSheetPrintRuntimeSettings(api, 'a', { unitId: 'a', settings: next })
  assert.equal(getSheetPrintRuntimeSettings(api, 'b').layout.scale, 'FitPage'); assert.equal(getSheetPrintRuntimeSettings(api, 'b').sheets, undefined); assert.equal(result.sheets.a.printAreas.length, 1)
})
test('replacing the owner disposes its previous async task before the replacement receives work', () => {
  const api = fakeApi(), log = [], old = bindSheetPrintEditor(api, 'a', { execute: () => { log.push('old'); return true }, dispose: () => log.push('disposed') })
  const next = bindSheetPrintEditor(api, 'a', { execute: () => { log.push('new'); return true } })
  old.dispose(); assert.equal(requestSheetPrintAction(api, 'a', 'print', input('a')), true); assert.deepEqual(log, ['disposed', 'new']); next.dispose()
})
test('a reentrant replacement cannot be overwritten by the outgoing bind call', () => {
  const api = fakeApi(); let disposed = 0
  bindSheetPrintEditor(api, 'a', { execute: () => true, dispose: () => bindSheetPrintEditor(api, 'a', { execute: () => false }) })
  assert.throws(() => bindSheetPrintEditor(api, 'a', { execute: () => true, dispose: () => disposed++ }), /绑定期间/)
  assert.equal(disposed, 1); assert.equal(requestSheetPrintAction(api, 'a', 'print', input('a')), false)
})
test('clear removes all owners before disposing and aggregates failures after every release', () => {
  const api = fakeApi(), log = []
  for (const id of ['a', 'b']) bindSheetPrintEditor(api, id, { execute: () => true, dispose: () => { log.push([id, requestSheetPrintAction(api, id, 'print', input(id))]); throw new Error(id) } })
  assert.throws(() => clearSheetPrintEditors(api), AggregateError); assert.deepEqual(log, [['a', false], ['b', false]])
})
test('closing one book retains instance preferences for the remaining book', () => {
  const api = fakeApi(); updateSheetPrintRuntimeSettings(api, 'a', { unitId: 'a', layoutConfig: { scale: 'FitWidth' } }); clearSheetPrintEditors(api, 'a')
  assert.equal(getSheetPrintRuntimeSettings(api, 'b').layout.scale, 'FitWidth'); clearSheetPrintEditors(api); assert.equal(getSheetPrintRuntimeSettings(api, 'b').layout.scale, 'Origin')
})
test('unmounted and disposed screenshot facades return false, while mounted hosts return actual bytes', async () => {
  const api = fakeApi(), options = { sheetId: 's', range: { startRow: 0, endRow: 1, startCol: 0, endCol: 1 } }
  assert.equal(requestSheetPrintScreenshot(api, 'a', options), false); assert.equal(await requestSheetPrintClipboardScreenshot(api, 'a'), false)
  bindSheetPrintEditor(api, 'a', { execute: () => true, getScreenshot: value => value.range.endRow === 1 ? 'data:image/png;base64,actual' : false, saveScreenshotToClipboard: async () => true })
  assert.equal(requestSheetPrintScreenshot(api, 'a', options), 'data:image/png;base64,actual'); assert.equal(await requestSheetPrintClipboardScreenshot(api, 'a'), true)
  api.isDisposed = true; assert.equal(requestSheetPrintScreenshot(api, 'a', options), false)
})
