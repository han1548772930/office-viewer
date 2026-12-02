import assert from 'node:assert/strict'
import { beforeAll, afterAll, test } from 'vitest'
import { createServer } from 'vite'
import { installSheetRangeSubmit, deferred } from './fixtures/sheet-range-compute.js'

// Drafts only. Unified validation must additionally run real Worker/WASM and browser families.
let server, sdk, dependencies, OfficeComputeClient
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  const modules = await Promise.all(['index', 'compute/client', 'compute/sheet-range.worker', 'compute/sheet-range-tasks',
    'compute/sheet-range-protocol', 'platform/wasm/task-protocol', 'compute/errors', 'compute/tasks'].map(path => server.ssrLoadModule(`/packages/office-studio/src/${path}.ts`)))
  sdk = modules[0]; OfficeComputeClient = modules[1].OfficeComputeClient
  dependencies = { ...modules[2], ...modules[3], ...modules[4], ...modules[5], ...modules[6], ...modules[7] }
})
afterAll(async () => { await server?.close() })
const copy = value => JSON.parse(JSON.stringify(value)), range = (r, c, er = r, ec = c) => ({ startRow: r, startCol: c, endRow: er, endCol: ec })
function runtime(t, options = {}) {
  const workbook = sdk.createBlankWorkbook(); workbook.id = 'range-api-book'; workbook.calculationMode = 'manual'
  const sheet = workbook.sheets[0]; sheet.id = 'data'; sheet.name = 'Data'; workbook.activeSheetId = sheet.id; sheet.rowCount = 200_000; sheet.columnCount = 16
  sheet.cells['0:0'] = sdk.createCell(0, 0, 1); sheet.cells['1:0'] = sdk.createCell(1, 0, 2)
  workbook.sheets.push({ ...copy(sheet), id: 'other', name: 'Other', cells: {} })
  options.prepare?.(workbook, sheet)
  const compute = new OfficeComputeClient({ memoryBudgetBytes: 512 * 1024 * 1024 }), bridge = installSheetRangeSubmit(compute, dependencies, options)
  const studio = new sdk.OfficeStudio({ workbook, computeClient: compute, sheetTextMeasure: text => [...text].length * 8 })
  t.onTestFinished(() => { studio.dispose(); compute.dispose() })
  const api = sdk.FOffice.newAPI(studio), book = api.getActiveWorkbook(), data = book.getSheetBySheetId('data')
  data.getRange('A1:A2').activate()
  return { studio, api, book, data, compute, ...bridge, model: () => studio.getWorkbookModel(book.getId()),
    history: () => studio.editor.history.units[book.getId()], cells: () => copy(studio.getWorkbookModel(book.getId()).sheets.find(sheet => sheet.id === 'data').cells) }
}
function armPainter(h, source = range(0, 0), continuous = false) {
  return h.studio.executeCommandSync(continuous ? 'sheet.operation.continuous-format-painter' : 'sheet.operation.format-painter',
    { unitId: h.book.getId(), sheetId: 'data', ranges: [source] })
}
const paintRequest = h => ({ unitId: h.book.getId(), sheetId: 'data', ranges: [range(5, 1, 9)], sessionId: h.studio.sheetFormatPainter.state.sessionId })

test('async painter publishes one transaction with public reopening, undo and redo', async t => {
  const h = runtime(t, { prepare(_book, sheet) { sheet.cells['0:0'].style.fill = '#ff0000'; sheet.cells['5:1'] = sdk.createCell(5, 1, 'keep') } }), before = h.cells()
  assert.equal(armPainter(h), true)
  assert.equal(await h.studio.executeCommand('sheet.command.apply-format-painter-async', paintRequest(h)), true)
  assert.equal(h.cells()['5:1'].value, 'keep'); assert.equal(h.cells()['9:1'].style.fill, '#ff0000'); assert.equal(h.history().undo.length, 1)
  assert.equal(h.studio.sheetFormatPainter.state.mode, 'off'); const final = h.cells()
  h.book.undo(); assert.deepEqual(h.cells(), before); h.book.redo(); assert.deepEqual(h.cells(), final)
  const reopened = h.api.createWorkbook({ ...h.book.savePublicSnapshot(), id: 'reopened-painter' })
  assert.equal(h.studio.getWorkbookModel(reopened.getId()).sheets.find(sheet => sheet.id === 'data').cells['9:1'].style.fill, '#ff0000')
  assert.equal(h.requests[0].task.params.request.operation, 'formatPainter'); assert.ok(h.requests[0].task.formatPainterSource)
})

test('registered async painter IDs reject synchronous dispatch and large requests use the Worker', async t => {
  const h = runtime(t, { prepare(_book, sheet) { sheet.cells['0:0'].style.fill = '#ff0000' } })
  armPainter(h)
  assert.throws(() => h.studio.executeCommandSync('sheet.command.apply-format-painter-async', paintRequest(h)), /异步执行/)
  assert.equal(await h.studio.executeCommand('sheet.command.apply-format-painter-async', { ...paintRequest(h), ranges: [range(5, 1, 100_005)] }), true)
  assert.equal(h.cells()['100005:1'].style.fill, '#ff0000'); assert.equal(h.history().undo.length, 1)
})

test('continuous async painter retains its immutable sample across later source edits', async t => {
  const h = runtime(t, { prepare(_book, sheet) { sheet.cells['0:0'].style.fill = '#ff0000' } })
  armPainter(h, range(0, 0), true)
  h.studio.commitWorkbook(h.book.getId(), 'later source style', model => { model.sheets.find(sheet => sheet.id === 'data').cells['0:0'].style.fill = '#00ff00' }, { recalculate: false })
  const depth = h.history().undo.length, token = h.studio.sheetFormatPainter.state.sessionId
  assert.equal(await h.studio.executeCommand('sheet.command.apply-format-painter-async', paintRequest(h)), true)
  assert.equal(h.cells()['5:1'].style.fill, '#ff0000'); assert.equal(h.cells()['0:0'].style.fill, '#00ff00')
  assert.equal(h.studio.sheetFormatPainter.state.mode, 'continuous'); assert.equal(h.studio.sheetFormatPainter.state.sessionId, token)
  assert.equal(h.history().undo.length, depth + 1)
})

test('async merge confirmation stores only cloneable input and produces one confirmed history entry', async t => {
  const h = runtime(t, { prepare(_book, sheet) {
    sheet.mergedRanges = [range(0, 0, 1)]; sheet.cells['0:0'].style.fill = '#ff0000'
    sheet.cells['5:1'] = sdk.createCell(5, 1, 'keep'); sheet.cells['6:1'] = sdk.createCell(6, 1, 'drop')
  } }), controller = new AbortController(), before = h.cells(), events = []
  h.studio.events.addEvent('SheetFormatPainterConfirmationRequested', event => events.push(event))
  armPainter(h)
  assert.equal(await h.studio.executeCommand('sheet.command.apply-format-painter-async', { ...paintRequest(h), ranges: [range(5, 1)], signal: controller.signal, onProgress() {} }), false)
  assert.deepEqual(h.cells(), before); assert.equal(h.history().undo.length, 0); assert.equal(events.length, 1)
  const request = h.studio.sheetFormatPainter.getConfirmation()
  assert.equal(request.asynchronous, true); assert.equal(request.input.signal, undefined); assert.equal(request.input.onProgress, undefined)
  assert.equal(await h.studio.executeCommand('sheet.command.confirm-format-painter-async', { requestId: request.requestId, onProgress() {} }), true)
  assert.equal(h.cells()['5:1'].value, 'keep'); assert.equal(h.cells()['6:1'].value, null); assert.equal(h.history().undo.length, 1)
  h.book.undo(); assert.deepEqual(h.cells(), before)
})

for (const scenario of ['revision', 'history', 'user', 'region', 'navigation', 'session']) test(`async painter rejects stale ${scenario} before content publication`, async t => {
  const ready = deferred(), gate = deferred(), h = runtime(t, { prepare(_book, sheet) { sheet.cells['0:0'].style.fill = '#ff0000' }, beforeCalculate() { ready.resolve(); return gate.promise } })
  armPainter(h); const pending = h.studio.executeCommand('sheet.command.apply-format-painter-async', { ...paintRequest(h), host: { unitId: h.book.getId(), sheetId: 'data' } })
  await ready.promise
  if (scenario === 'revision') h.data.getRange('D8').setValue('later')
  if (scenario === 'history') h.studio.editor.history.clear(h.book.getId())
  if (scenario === 'user') Object.defineProperty(h.studio, 'currentUserId', { configurable: true, get: () => 'changed-user' })
  if (scenario === 'region') h.studio.regionalSettings.region.value = h.studio.regionalSettings.region.value === 'zh-CN' ? 'en-US' : 'zh-CN'
  if (scenario === 'navigation') { h.book.getSheetBySheetId('other').activate(); h.data.activate() }
  if (scenario === 'session') h.studio.sheetFormatPainter.cancel()
  const before = h.cells(), depth = h.history().undo.length
  gate.resolve(); await assert.rejects(() => pending, error => ['COMPUTE_STALE_RESULT', 'COMPUTE_CANCELLED'].includes(error.code))
  assert.deepEqual(h.cells(), before); assert.equal(h.history().undo.length, depth)
})

test('async painter cancellation during late formula preparation preserves all author cells and history', async t => {
  const ready = deferred(), gate = deferred(), h = runtime(t, { prepare(_book, sheet) {
    sheet.mergedRanges = [range(0, 0, 1)]; sheet.cells['0:0'].style.fill = '#ff0000'
    sheet.cells['6:1'] = sdk.createCell(6, 1, 'relocated donor')
  } }), controller = new AbortController()
  h.model().calculationMode = 'automatic'
  h.studio.prepareWorkbookCandidate = async (candidate, options) => { ready.resolve(); await gate.promise; options.assertCurrent(); return { workbook: candidate, assertCurrent: options.assertCurrent } }
  armPainter(h); const before = h.cells(), pending = h.studio.executeCommand('sheet.command.apply-format-painter-async', { ...paintRequest(h), ranges: [range(5, 1)], signal: controller.signal })
  await ready.promise; controller.abort(); gate.resolve()
  await assert.rejects(() => pending, error => error.code === 'COMPUTE_CANCELLED')
  assert.deepEqual(h.cells(), before); assert.equal(h.history().undo.length, 0)
})

test('unchanged async painter consumes ONCE without a revision or empty history entry', async t => {
  const h = runtime(t), before = h.cells(), revision = h.studio.getWorkbookRevision(h.book.getId())
  armPainter(h)
  assert.equal(await h.studio.executeCommand('sheet.command.apply-format-painter-async', paintRequest(h)), true)
  assert.deepEqual(h.cells(), before); assert.equal(h.history().undo.length, 0); assert.equal(h.studio.getWorkbookRevision(h.book.getId()), revision)
  assert.equal(h.studio.sheetFormatPainter.state.mode, 'off')
})
const fillRequest = () => ({ unitId: 'range-api-book', sheetId: 'data', sourceRange: range(0, 0, 1), targetRange: range(0, 0, 5), applyType: 'SERIES' })

test('async fill and refill amend one content-history entry and preserve undo, redo and reopened authored data', async t => {
  const h = runtime(t), before = h.cells()
  assert.equal(await h.studio.executeCommand('sheet.command.auto-fill-async', fillRequest()), true)
  assert.deepEqual([2, 3, 4, 5].map(row => h.cells()[`${row}:0`].value), [3, 4, 5, 6]); assert.equal(h.history().undo.length, 1)
  const session = h.studio.sheetFill.getSession(h.book.getId())
  assert.equal(await h.studio.executeCommand('sheet.command.refill-async', { unitId: h.book.getId(), sheetId: 'data', sessionId: session.id, applyType: 'COPY' }), true)
  assert.equal(h.history().undo.length, 1); const final = h.cells()
  h.book.undo(); assert.deepEqual(h.cells(), before); h.book.redo(); assert.deepEqual(h.cells(), final)
  const reopened = h.api.createWorkbook({ ...h.book.save(), id: 'range-api-reopened' })
  assert.deepEqual(reopened.getActiveSheet().getRange('A1:A6').getValues(), [[1], [2], [1], [2], [1], [2]])
  assert.equal(h.studio.sheetFill.getSession(reopened.getId()), undefined)
})

test('Facade automatically uses async fill above the synchronous limit', async t => {
  const h = runtime(t)
  assert.equal(await h.data.getRange('A1:A2').autoFill(h.data.getRange('A1:A100001'), 'SERIES'), true)
  assert.equal(h.requests[0].task.params.request.operation, 'fill'); assert.equal(h.data.getRange('A100001').getValue(), 100_001)
  assert.equal(h.history().undo.length, 1)
})

test('async copy/paste and optional paste share a transaction and restore original destination formatting', async t => {
  const h = runtime(t, { prepare(_book, sheet) { sheet.cells['0:0'].style.fill = '#ff0000'; sheet.cells['2:1'] = sdk.createCell(2, 1, 'old'); sheet.cells['2:1'].style.fill = '#00ff00' } })
  const copied = await h.data.getRange('A1').copyAsync()
  assert.equal(copied.accepted, true)
  const pasted = await h.data.getRange('B3').pasteAsync({ clipboardId: copied.clipboard.id })
  assert.equal(pasted.changed, true); assert.equal(h.data.getRange('B3').getValue(), 1); assert.equal(h.cells()['2:1'].style.fill, '#ff0000')
  const result = await h.studio.executeCommand('sheet.command.optional-paste-async', { unitId: h.book.getId(), sheetId: 'data', mode: 'values' })
  assert.equal(result.accepted, true); assert.equal(h.cells()['2:1'].style.fill, '#00ff00'); assert.equal(h.history().undo.length, 1)
  h.book.undo(); assert.equal(h.data.getRange('B3').getValue(), 'old'); h.book.redo(); assert.equal(h.data.getRange('B3').getValue(), 1)
})

test('async plain TSV paste returns a real clipboard source and one complete history entry', async t => {
  const h = runtime(t)
  const result = await h.data.getRange('C4').pasteAsync({ text: '"first\nline"\t2\r\nlast\t3' })
  assert.equal(result.accepted, true); assert.equal(h.data.getRange('C4').getValue(), 'first\nline')
  assert.equal(h.data.getRange('D5').getValue(), 3); assert.equal(h.history().undo.length, 1)
  assert.equal(h.studio.sheetClipboard.recentPaste.clipboard.externalFormat, 'text')
  h.book.undo(); assert.equal(h.data.getRange('C4').getValue(), null)
})

for (const scenario of ['revision', 'history', 'user', 'region', 'navigation']) test(`async fill rejects stale ${scenario} without adding its candidate to history`, async t => {
  const gate = deferred(), ready = deferred(), h = runtime(t, { beforeCalculate() { ready.resolve(); return gate.promise } })
  const pending = h.studio.executeCommand('sheet.command.auto-fill-async', { ...fillRequest(), host: { unitId: h.book.getId(), sheetId: 'data' } })
  await ready.promise
  if (scenario === 'revision') h.data.getRange('D8').setValue('later')
  if (scenario === 'history') h.studio.editor.history.clear(h.book.getId())
  if (scenario === 'user') Object.defineProperty(h.studio, 'currentUserId', { configurable: true, get: () => 'changed-user' })
  if (scenario === 'region') h.studio.regionalSettings.region.value = h.studio.regionalSettings.region.value === 'zh-CN' ? 'en-US' : 'zh-CN'
  if (scenario === 'navigation') { h.book.getSheetBySheetId('other').activate(); h.data.activate() }
  const before = h.cells(), depth = h.history().undo.length
  gate.resolve(); await assert.rejects(() => pending, error => error.code === 'COMPUTE_STALE_RESULT')
  assert.deepEqual(h.cells(), before); assert.equal(h.history().undo.length, depth)
})

test('abort before Worker publication keeps content, transient fill receipt and history unchanged', async t => {
  const gate = deferred(), ready = deferred(), h = runtime(t, { beforeCalculate() { ready.resolve(); return gate.promise } }), controller = new AbortController(), before = h.cells()
  const pending = h.studio.executeCommand('sheet.command.auto-fill-async', { ...fillRequest(), signal: controller.signal })
  await ready.promise; controller.abort(); gate.resolve()
  await assert.rejects(() => pending, error => error.code === 'COMPUTE_CANCELLED')
  assert.deepEqual(h.cells(), before); assert.equal(h.history().undo.length, 0); assert.equal(h.studio.sheetFill.getSession(h.book.getId()), undefined)
})

test('clipboard generation changes during async copy prevent an older clipboard from replacing the new one', async t => {
  const gate = deferred(), ready = deferred(), h = runtime(t, { beforeCalculate() { ready.resolve(); return gate.promise } })
  const pending = h.data.getRange('A1').copyAsync(); await ready.promise
  const replacement = h.studio.executeCommandSync('sheet.command.copy', { unitId: h.book.getId(), sheetId: 'data', range: range(1, 0) }); const id = replacement.clipboard.id
  gate.resolve(); await assert.rejects(() => pending, error => error.code === 'COMPUTE_STALE_RESULT')
  assert.equal(h.studio.sheetClipboard.clipboard.id, id); assert.equal(h.history().undo.length, 0)
})

test('async border cancellation and a changed pen leave content and the selected pen untouched', async t => {
  const gate = deferred(), ready = deferred(), h = runtime(t, { beforeCalculate() { ready.resolve(); return gate.promise } }), before = h.cells()
  const pending = h.studio.executeCommand('sheet.command.set-border-basic-async', { unitId: h.book.getId(), sheetId: 'data', ranges: [range(0, 0, 3)], value: { type: 'all', color: '#ff0000', style: 'double' } })
  await ready.promise
  h.studio.executeCommandSync('sheet.command.set-border-color', { unitId: h.book.getId(), sheetId: 'data', value: '#00ff00' })
  gate.resolve(); await assert.rejects(() => pending, error => error.code === 'COMPUTE_STALE_RESULT')
  assert.deepEqual(h.cells(), before); assert.equal(h.history().undo.length, 0); assert.equal(h.studio.getSheetBorderFormatState(h.book.getId(), 'data').color, '#00ff00')
})

test('async no-op fill selects its target without producing a content revision or undo entry', async t => {
  const h = runtime(t, { prepare(_book, sheet) { for (let row = 0; row < 6; row++) sheet.cells[`${row}:0`] = sdk.createCell(row, 0, 1) } }), revision = h.studio.getWorkbookRevision(h.book.getId())
  assert.equal(await h.studio.executeCommand('sheet.command.auto-fill-async', { ...fillRequest(), sourceRange: range(0, 0), applyType: 'COPY' }), true)
  assert.equal(h.studio.getWorkbookRevision(h.book.getId()), revision); assert.equal(h.history().undo.length, 0); assert.equal(h.studio.getSelection().endRow, 5)
})

const formats = [
  { name: 'font', command: 'sheet.command.set-font-size', value: 21, execute: target => target.setFontSizeAsync(21), verify: cell => assert.equal(cell.style.font.size, 21) },
  { name: 'fontScript', operation: 'font', command: 'sheet.command.set-font-script', value: 'superscript', execute: target => target.setFontScriptAsync('superscript'), verify: cell => assert.equal(cell.style.font.script, 'superscript') },
  { name: 'layout', command: 'sheet.command.set-wrap', value: true, execute: target => target.setWrapAsync(true), verify: cell => { assert.equal(cell.style.wrapStrategy, 'wrap'); assert.equal(cell.style.shrinkToFit, false) } },
  { name: 'numberFormat', command: 'sheet.command.set-number-format', pattern: '0.00', execute: target => target.setNumberFormatAsync('0.00'), verify: cell => assert.equal(cell.style.numberFormat, '0.00') },
  { name: 'textToNumber', command: 'sheet.command.text-to-number', execute: target => target.convertToNumberAsync(), verify: cell => assert.equal(cell.value, 0) },
]
for (const format of formats) test(`async ${format.name} publishes one content transaction and preserves undo, redo and public reopening`, async t => {
  const h = runtime(t, { prepare(_book, sheet) { if (format.name === 'textToNumber') sheet.cells['0:0'] = sdk.createCell(0, 0, '0') } }), before = h.cells()
  const target = h.data.getRange('A1:A2'); assert.equal(await format.execute(target), target)
  format.verify(h.cells()['0:0']); assert.equal(h.history().undo.length, 1)
  const final = h.cells(); h.book.undo(); assert.deepEqual(h.cells(), before); h.book.redo(); assert.deepEqual(h.cells(), final)
  const reopened = h.api.createWorkbook({ ...h.book.savePublicSnapshot(), id: `reopened-${format.name}` })
  const cell = h.studio.getWorkbookModel(reopened.getId()).sheets.find(sheet => sheet.id === 'data').cells['0:0']
  format.verify(cell); assert.equal(h.studio.editor.history.units[reopened.getId()].undo.length, 0)
  assert.equal(h.requests[0].task.params.request.operation, format.operation ?? format.name)
})

for (const format of formats) test(`async ${format.name} cancellation cannot publish detached values or history`, async t => {
  const gate = deferred(), ready = deferred(), controller = new AbortController(), h = runtime(t, {
    beforeCalculate() { ready.resolve(); return gate.promise }, prepare(_book, sheet) { if (format.name === 'textToNumber') sheet.cells['0:0'] = sdk.createCell(0, 0, '0') },
  }), before = h.cells()
  const pending = h.studio.executeCommand(`${format.command}-async`, { unitId: h.book.getId(), sheetId: 'data', ranges: [range(0, 0, 1)],
    ...(format.value === undefined ? {} : { value: format.value }), ...(format.pattern ? { pattern: format.pattern } : {}), signal: controller.signal })
  await ready.promise; controller.abort(); gate.resolve()
  await assert.rejects(() => pending, error => error.code === 'COMPUTE_CANCELLED')
  assert.deepEqual(h.cells(), before); assert.equal(h.history().undo.length, 0)
})

for (const format of formats) test(`async ${format.name} is rejected by synchronous command execution`, t => {
  const h = runtime(t), before = h.cells()
  assert.throws(() => h.studio.executeCommandSync(`${format.command}-async`, { unitId: h.book.getId(), sheetId: 'data', ranges: [range(0, 0)],
    ...(format.value === undefined ? {} : { value: format.value }), ...(format.pattern ? { pattern: format.pattern } : {}) }))
  assert.deepEqual(h.cells(), before); assert.equal(h.history().undo.length, 0); assert.equal(h.requests.length, 0)
})

test('unchanged async format and conversion commands do not create revisions or empty history entries', async t => {
  const h = runtime(t), revision = h.studio.getWorkbookRevision(h.book.getId()), target = h.data.getRange('A1:A2')
  await target.setFontSizeAsync(h.cells()['0:0'].style.font.size)
  await target.setWrapAsync(false); await target.setNumberFormatAsync('General'); await target.convertToNumberAsync()
  assert.equal(h.studio.getWorkbookRevision(h.book.getId()), revision); assert.equal(h.history().undo.length, 0)
})

for (const operation of ['fill', 'textToNumber']) test(`late formula preparation of ${operation} rejects navigation away and back`, async t => {
  const gate = deferred(), ready = deferred(), h = runtime(t, { prepare(_book, sheet) { if (operation === 'textToNumber') sheet.cells['0:0'] = sdk.createCell(0, 0, '0') } })
  h.model().calculationMode = 'automatic'
  h.studio.prepareWorkbookCandidate = async (candidate, options) => {
    ready.resolve(); await gate.promise; options.assertCurrent()
    return { workbook: candidate, assertCurrent: options.assertCurrent }
  }
  const host = { unitId: h.book.getId(), sheetId: 'data' }, pending = operation === 'fill'
    ? h.studio.executeCommand('sheet.command.auto-fill-async', { ...fillRequest(), host })
    : h.studio.executeCommand('sheet.command.text-to-number-async', { unitId: h.book.getId(), sheetId: 'data', ranges: [range(0, 0)], host })
  await ready.promise; h.book.getSheetBySheetId('other').activate(); h.data.activate()
  const before = h.cells(), depth = h.history().undo.length
  gate.resolve(); await assert.rejects(() => pending, error => error.code === 'COMPUTE_STALE_RESULT')
  assert.deepEqual(h.cells(), before); assert.equal(h.history().undo.length, depth)
})

test('a permission revoked after format preparation rejects the entire candidate before publication', async t => {
  const gate = deferred(), ready = deferred(), h = runtime(t, { beforeCalculate() { ready.resolve(); return gate.promise } })
  const pending = h.data.getRange('A1:A2').setFontSizeAsync(21); await ready.promise
  h.model().sheets.find(sheet => sheet.id === 'data').rangeProtectionRules = [{ id: 'revoked', permissionId: 'revoked', ownerUserId: 'other',
    allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView', description: '', ranges: [range(1, 0)] }]
  const before = copy(h.model()); gate.resolve(); await assert.rejects(() => pending)
  assert.deepEqual(copy(h.model()), before); assert.equal(h.history().undo.length, 0)
})
