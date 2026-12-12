import assert from 'node:assert/strict'
import { afterEach, test, vi } from 'vitest'
import { effectScope, ref } from 'vue'
import { EventHub } from '../src/api/events.ts'
vi.mock('../src/api/facade.ts', () => ({ FWorkbook: class { constructor(api, id) { this.api = api; this.id = id } getSheetBySheetId(id) { return this.api.getWorkbookModel(this.id)?.sheets.some(sheet => sheet.id === id) ? { getSheetId: () => id } : null } } }))
vi.mock('../src/features/sheet-print/sheet-print-preparation.ts', () => ({ prepareSheetPrint: vi.fn() }))
vi.mock('../src/features/sheet-print/sheet-print-output.ts', () => ({ outputSheetPrint: vi.fn() }))
vi.mock('../src/features/sheet-print/sheet-print-screenshot.ts', () => ({ writeSheetScreenshotClipboard: vi.fn() }))
import { prepareSheetPrint } from '../src/features/sheet-print/sheet-print-preparation.ts'
import { outputSheetPrint } from '../src/features/sheet-print/sheet-print-output.ts'
import { useSheetPrint } from '../src/components/spreadsheet/use-sheet-print.ts'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { SHEET_PRINT_COMMANDS as commands } from '../src/features/sheet-print/sheet-print-commands.ts'
import { requestSheetPrintAction, updateSheetPrintRuntimeSettings } from '../src/api/sheet-print-editors.ts'
const scopes = new Set(), range = { startRow: 0, endRow: 2, startCol: 0, endCol: 2 }
const flush = async () => { for (let count = 0; count < 12; count++) await Promise.resolve() }
afterEach(() => { for (const scope of scopes) scope.stop(); scopes.clear(); vi.clearAllMocks(); vi.useRealTimers() })
function host() {
  const book = createBlankWorkbook(); book.id = 'controller'; book.activeSheetId = book.sheets[0].id = 's'; book.sheets[0].cells['0:0'] = createCell(0, 0, 'Print')
  const eventHub = new EventHub()
  const view = ref(toExcelWorkbookView(book)), active = ref(true), user = ref('reader'), outputGeneration = ref(0), revision = ref(0), notices = [], events = [], listeners = new Map(), results = [],
    history = { generation: 1, revision: 0 },
    api = { isDisposed: false, activeWorkbookId: book.id, instanceSheetWatermarkGeneration: 0,
      get currentUserId() { return user.value }, regionalSettings: { region: ref('zh-CN') },
      getWorkbookIds: () => [book.id], getWorkbookProtectionPermissionGeneration: () => 0,
      getFormulaCustomFunctionGeneration: () => 0, assertContentReadAllowed: vi.fn(),
      getWorkbookModel: () => book, getWorkbookRevision: () => revision.value, getWorkbookOutputPermissionGeneration: () => outputGeneration.value,
      getWorkbookOutputPermissions: () => ({ print: true, export: false }), assertCanViewWorksheet: vi.fn(), assertCanEditWorksheet: () => { throw new Error('read-only') },
      assertCanPrintWorkbook: vi.fn(), applyInstanceSheetWatermark: value => value, sheetSelections: { get: () => ({ ranges: [range] }) },
      editor: { state: { activeKind: 'workbook' }, history: { units: { [book.id]: history }, captureSavepoint: () => ({ ...history }) } },
      chartThemes: { revision: ref(0) },
      getFormulaCustomFunctions: () => ({ onInvalidated: listener => eventHub.addEvent('FormulaFunctionsInvalidated', listener) }),
      events: { addEvent: (name, listener) => eventHub.addEvent(name, listener),
        emit: (name, payload) => { events.push(name); listeners.get(name)?.(payload); eventHub.emit(name, payload) } },
      publishObserverEvent: (name, payload, current) => { if (!current || current()) api.events.emit(name, payload()) },
      executeCommand: async (id, input) => requestSheetPrintAction(api, book.id, Object.keys(commands).find(action => commands[action] === id), input),
      executeCommandSync: (id, input) => { const action = Object.keys(commands).find(action => commands[action] === id); if (action === 'preview') updateSheetPrintRuntimeSettings(api, book.id, input); return requestSheetPrintAction(api, book.id, action, input) } }
  prepareSheetPrint.mockImplementation(async (workbook, settings, options) => {
    options.assertPrintTargets([{ sheetId: 's', range }]); const result = { workbook, plan: { pages: [{ id: String(results.length), sheetId: 's', number: 1 }], targets: [{ sheetId: 's', range }], settings }, dispose: vi.fn() }; results.push(result); return result
  })
  outputSheetPrint.mockResolvedValue(true)
  const scope = effectScope(); scopes.add(scope)
  const context = { studio: () => api, workbook: () => view.value, sheetId: () => view.value.activeSheetId, userId: () => user.value, user: () => ({ uid: user.value }),
    active: () => active.value, locale: () => 'zh-CN', ranges: () => [range], finishEdit: () => true, canCopy: () => true, captureScreenshot: () => 'data:image/png;base64,actual',
    applyView: value => { view.value = value }, changed: vi.fn(), focus: vi.fn(), notify: message => notices.push(message) }, ui = scope.run(() => useSheetPrint(context))
  return { api, ui, book, view, user, active, outputGeneration, revision, notices, events, listeners, results, context }
}
test('a read-only print user opens a real job without author edits or edit permission', async () => {
  const h = host(), before = JSON.stringify(h.book); await h.ui.run(commands.open)
  assert.equal(h.ui.open.value, true); assert.ok(h.ui.prepared.value); assert.equal(JSON.stringify(h.book), before)
  assert.deepEqual(h.api.assertCanPrintWorkbook.mock.calls[0], [h.book.id, [{ sheetId: 's', range }]])
  assert.deepEqual(h.events.slice(0, 2), ['BeforeSheetPrintOpen', 'SheetPrintOpen'])
})
test('BeforeOpen cancellation performs no preparation and publishes no opened event', async () => {
  const h = host(); h.listeners.set('BeforeSheetPrintOpen', event => { event.cancel = true }); await h.ui.run(commands.open)
  assert.equal(h.ui.open.value, false); assert.equal(prepareSheetPrint.mock.calls.length, 0); assert.equal(h.events.includes('SheetPrintOpen'), false)
})
test('BeforeConfirm cancellation leaves the preview available and cannot call browser print', async () => {
  const h = host(); await h.ui.run(commands.open); h.listeners.set('BeforeSheetPrintConfirm', event => { event.cancel = true })
  assert.equal(await h.ui.confirm(), false); assert.equal(outputSheetPrint.mock.calls.length, 0); assert.equal(h.ui.open.value, true)
})
test('configuration changes dispose old resources and only publish the latest debounced job', async () => {
  vi.useFakeTimers(); const h = host(); await h.ui.run(commands.open); const old = h.results[0], next = structuredClone(h.ui.settings.value); next.layout.scale = 'FitPage'
  h.ui.update(next); assert.equal(old.dispose.mock.calls.length, 1); assert.equal(h.ui.prepared.value, undefined)
  const final = structuredClone(next); final.layout.direction = 'Landscape'; h.ui.update(final)
  await vi.advanceTimersByTimeAsync(180); assert.equal(h.ui.prepared.value.plan.settings.layout.direction, 'Landscape'); assert.equal(prepareSheetPrint.mock.calls.length, 2)
})

test('saved page settings keep their new preview across the queued content notification and a later edit closes it', async () => {
  const h = host(); await h.ui.run(commands.open)
  const run = h.api.executeCommandSync
  h.api.executeCommandSync = (id, input) => {
    if (id !== commands.set) return run(id, input)
    assert.equal(input.expectedRevision, h.revision.value)
    h.book.printSettings = structuredClone(input.settings)
    h.revision.value++
    return true
  }
  h.ui.settings.value = { ...h.ui.settings.value, layout: { ...h.ui.settings.value.layout, scale: 'FitPage' } }
  assert.equal(await h.ui.saveSettings(), true)
  const prepared = h.ui.prepared.value
  assert.ok(prepared); assert.equal(h.ui.open.value, true)
  assert.equal(prepared.plan.settings.layout.scale, 'FitPage')
  assert.equal(h.context.changed.mock.calls.length, 1)
  h.api.events.emit('ContentChanged', { kind: 'workbook', workbookId: h.book.id })
  assert.equal(h.ui.open.value, true); assert.equal(h.ui.prepared.value, prepared)
  assert.equal(prepared.dispose.mock.calls.length, 0)
  h.revision.value++
  assert.equal(h.ui.open.value, false); assert.equal(h.ui.prepared.value, undefined)
  assert.equal(prepared.dispose.mock.calls.length, 1)
})
test('output failures settle false with observable error and leave no unhandled print promise', async () => {
  const h = host(); outputSheetPrint.mockRejectedValue(new Error('ENCODING_FAILED')); await h.ui.run(commands.open)
  assert.equal(await h.ui.confirm(), false); assert.match(h.ui.error.value, /ENCODING_FAILED/); assert.equal(h.ui.printing.value, false)
  assert.equal(requestSheetPrintAction(h.api, h.book.id, 'print', { unitId: h.book.id }), true); await flush(); assert.ok(h.notices.some(message => message.includes('ENCODING_FAILED')))
})
test('permission generation changes abort media preparation and discard late results', async () => {
  const h = host(); let signal
  prepareSheetPrint.mockImplementation((_book, _settings, options) => { signal = options.signal; return new Promise((_resolve, reject) => options.signal.addEventListener('abort', () => reject(new DOMException('cancelled', 'AbortError')))) })
  const work = h.ui.run(commands.open); await flush(); assert.equal(h.ui.busy.value, true); h.outputGeneration.value++
  await work; assert.equal(signal.aborted, true); assert.equal(h.ui.prepared.value, undefined); assert.equal(h.ui.open.value, false)
})
test('headless print captures settings and invokes output without opening a preview dialog', async () => {
  const h = host(); assert.equal(requestSheetPrintAction(h.api, h.book.id, 'print', { unitId: h.book.id }), true); await flush()
  assert.equal(h.ui.open.value, false); assert.equal(outputSheetPrint.mock.calls.length, 1); assert.equal(h.events.includes('BeforeSheetPrintOpen'), false)
  assert.ok(h.events.includes('SheetPrintConfirmed'))
})
test('canceled events expose public Infinity independently of the persisted null representation', async () => {
  const h = host(); await h.ui.run(commands.open); let before, after
  h.listeners.set('BeforeSheetPrintCanceled', event => { before = event; event.layoutConfig.maxRowsEachPage = 3 })
  h.listeners.set('SheetPrintCanceled', event => { after = event }); h.ui.cancel()
  assert.equal(before.layoutConfig.maxColumnsEachPage, Infinity); assert.equal(after.layoutConfig.maxRowsEachPage, Infinity); assert.equal(h.ui.settings.value.layout.maxRowsEachPage, null)
})

test('print commands and page settings cannot consume an older layout while the dialog has an unapplied range', async () => {
  const h = host(), input = { unitId: h.book.id }
  await h.ui.run(commands.open)
  const session = h.ui.dialogSession.value
  h.ui.setRangePending('dialog', true)
  for (const action of ['print', 'open', 'openGrid', 'confirm']) assert.equal(await requestSheetPrintAction(h.api, h.book.id, action, input), false)
  assert.equal(await h.ui.saveSettings(), false)
  assert.equal(h.events.includes('BeforeSheetPrintConfirm'), false)
  assert.equal(outputSheetPrint.mock.calls.length, 0)
  assert.equal(h.ui.cancel(), true)
  h.ui.setRangePending('dialog', true)
  await h.ui.run(commands.open)
  assert.notEqual(h.ui.dialogSession.value, session)
  assert.equal(await h.ui.confirm(), true)
})
test('a range edit inside BeforeConfirm invalidates output before the browser takes ownership', async () => {
  const h = host(); await h.ui.run(commands.open)
  h.listeners.set('BeforeSheetPrintConfirm', () => h.ui.setRangePending('dialog', true))
  assert.equal(await h.ui.confirm(), false)
  assert.equal(h.ui.open.value, true)
  assert.equal(outputSheetPrint.mock.calls.length, 0)
})
test('layout draft belongs to the grid session and cannot survive a user change', async () => {
  const h = host(); await h.ui.run(commands.openGrid)
  h.ui.setRangePending('grid', true)
  await h.ui.run(commands.open)
  assert.equal(h.ui.open.value, false)
  assert.equal(await h.ui.confirm(), false)
  h.user.value = 'next-reader'
  assert.equal(h.ui.gridOpen.value, false)
  assert.equal(h.ui.rangesPending.value, false)
  await h.ui.run(commands.openGrid)
  h.ui.setRangePending('grid', true)
  await h.ui.run(commands.closeGrid)
  assert.equal(h.ui.rangesPending.value, false)
})
