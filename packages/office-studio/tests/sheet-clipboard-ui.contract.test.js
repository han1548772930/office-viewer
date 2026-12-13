import assert from 'node:assert/strict'
import { afterAll, beforeAll, test, vi } from 'vitest'
import { Window } from 'happy-dom'
import { nextTick, shallowRef } from 'vue'
import * as sdk from '../src/index.ts'
import { sheetPictureLinkAt, setSheetCellHyperlink, removeSheetCellHyperlink } from '../src/features/sheet-workbench/sheet-hyperlink.ts'
import { sheetCellImageToPublicBody } from '../src/features/sheet-images/sheet-image-public.ts'
import * as clipboardUi from '../src/components/spreadsheet/use-sheet-clipboard.ts'
import * as clipboardContent from '../src/features/sheet-workbench/sheet-clipboard-content.ts'
import * as clipboardModel from '../src/features/sheet-workbench/sheet-clipboard.ts'
import * as richFonts from '../src/features/sheet-workbench/sheet-cell-rich-text-style.ts'
import * as clipboardCells from '../src/features/sheet-workbench/sheet-clipboard-cell.ts'
import * as imageSource from '../src/features/sheet-images/sheet-image-source.ts'
import { sheetImagePng, sheetImageAt } from './fixtures/sheet-image-fixture.js'
import { sheetClipboardObjectAxes } from '../src/features/sheet-workbench/sheet-clipboard-object-geometry.ts'
import { nodeComputeWorkerOptions } from './fixtures/node-compute-worker.js'

let formulaRecalculationOptions
let clipboardWindow
beforeAll(async () => {
  clipboardWindow = new Window()
  vi.stubGlobal('DOMParser', clipboardWindow.DOMParser)
  vi.stubGlobal('Node', clipboardWindow.Node)
  formulaRecalculationOptions = await nodeComputeWorkerOptions()
})
afterAll(async () => { vi.unstubAllGlobals(); await clipboardWindow?.happyDOM.close() })
const copy = value => JSON.parse(JSON.stringify(value))
const snapshotEqual = (actual, expected) => assert.deepEqual(actual === undefined ? actual : copy(actual), expected === undefined ? expected : copy(expected))
const range = (row, col, endRow = row, endCol = col) => ({ startRow: row, startCol: col, endRow, endCol })
const apiRange = value => ({ startRow: value.startRow, endRow: value.endRow, startColumn: value.startCol, endColumn: value.endCol })
const domainRange = value => ({ startRow: value.startRow, endRow: value.endRow, startCol: value.startColumn, endCol: value.endColumn })
function deferred() { let resolve, reject; const promise = new Promise((yes, no) => { resolve = yes; reject = no }); return { promise, resolve, reject } }
function model() {
  const book = sdk.createBlankWorkbook(); book.id = 'clipboard-ui-book'; book.calculationMode = 'manual'
  book.sheets = ['Source', 'Report'].map((name, index) => ({ ...sdk.createBlankSheet(name), id: 'clipboard-ui-sheet-' + index,
    rowCount: 40, columnCount: 12, defaultRowHeight: 26, defaultColumnWidth: 96 }))
  book.activeSheetId = book.sheets[0].id
  const sheet = book.sheets[0], rich = sdk.createCell(0, 0, 'rich')
  rich.richText = [{ text: 'ri', font: { bold: true }, vendor: { retain: 1 } }, { text: 'ch', font: { italic: true } }]
  rich.hyperlink = 'https://example.test'; rich.metadata = { vendor: { retain: true } }; rich.style.fill = '#ffeeaa'
  sheet.cells['0:0'] = rich
  sheet.cells['0:1'] = { ...sdk.createCell(0, 1, 5), formula: '=A2+$A$2', dataType: 'formula', cachedDataType: 'number', display: '5' }
  sheet.cells['1:0'] = sdk.createCell(1, 0, 5); sheet.columnWidths = { 0: 123, 1: 156 }
  for (const cell of Object.values(sheet.cells)) { cell.dataType ??= typeof cell.value === 'number' ? 'number' : 'text'; cell.cachedDataType ??= null }
  return book
}
const formattedRuns = [
  { id: 'target-first', text: 'target ', hyperlink: 'https://target.test/run', font: { language: 'ja-JP' }, vendor: { keep: 1 } },
  { id: 'target-second', text: 'runs', vendor: { keep: 2 } },
]
function formatsModel() {
  const book = model(), source = sdk.createCell(0, 0, 'source'), target = sdk.createCell(4, 4, 'target runs')
  source.style.font = { family: 'Courier New', size: 16, bold: true, italic: false, underline: true, strike: false, color: '#123456' }
  source.richText = [{ id: 'source-run', text: 'source', font: { family: 'Arial', size: 40 }, vendor: { source: true } }]
  source.authoredStyle = copy(source.style)
  target.style = copy(source.style); target.authoredStyle = copy(target.style)
  target.richText = [
    { id: 'target-first', text: 'target ', hyperlink: 'https://target.test/run', vendor: { keep: 1 },
      font: { family: 'Arial', size: 32, bold: false, italic: true, underline: false, strike: true, color: '#ff0000', language: 'ja-JP' } },
    { id: 'target-second', text: 'runs', fontFamily: 'Arial', fontSize: 28, bold: false, italic: true,
      underline: false, strike: true, color: '#ff0000', vendor: { keep: 2 } },
  ]
  target.hyperlink = 'https://target.test/cell'; target.metadata = { vendor: { retain: true } }
  book.sheets[0].cells['0:0'] = source; book.sheets[0].cells['4:4'] = target
  return book
}
function host(t, options = {}) {
  const computeClient = options.standalone ? undefined : new sdk.OfficeComputeClient(formulaRecalculationOptions)
  const original = options.model ?? model(), studio = options.standalone ? undefined
    : new sdk.OfficeStudio({ workbook: original, sheetTextMeasure: text => [...text].length * 8, computeClient, formulaRecalculationOptions })
  if (studio) t.onTestFinished(() => { studio.dispose(); computeClient.dispose() })
  const owner = shallowRef(studio), view = shallowRef(sdk.toExcelWorkbookView(studio ? studio.getWorkbookModel(original.id) : original))
  if (options.standalone) delete view.value.id
  const sheetId = shallowRef(view.value.activeSheetId), selected = shallowRef(range(0, 0, 0, 1)), active = shallowRef(true), editing = shallowRef(false)
  const currentUserId = shallowRef(options.userId ?? 'local-user')
  const hidePasteOptions = shallowRef(options.hidePasteOptions ?? false), permission = shallowRef(options.permission)
  const exclusiveRange = shallowRef(false), shapeTextEditing = shallowRef(false)
  const cellClipboardEnabled = shallowRef(options.cellClipboardEnabled ?? true), selectedImageIds = shallowRef(options.selectedImageIds ?? [])
  const calls = { applied: [], changed: [], selected: [], focused: [], notices: [], written: [], reads: 0, commands: [] }
  studio?.events.addEvent('BeforeCommandExecute', event => calls.commands.push({ id: event.id, params: copy(event.params ?? {}) }))
  const context = {
    studio: () => owner.value, workbook: () => view.value, sheetId: () => sheetId.value, range: () => selected.value,
    userId: () => currentUserId.value, region: () => 'en-US', active: () => active.value, editing: () => editing.value,
    hidePasteOptions: () => hidePasteOptions.value, exclusiveRange: () => exclusiveRange.value, shapeTextEditing: () => shapeTextEditing.value,
    cellClipboardEnabled: () => cellClipboardEnabled.value, selectedImageIds: () => selectedImageIds.value,
    selectImageIds: ids => { selectedImageIds.value = [...ids] }, pasteDrawingContent: options.pasteDrawingContent,
    get permission() { return permission.value },
    finishEdit: () => !editing.value,
    prepareView: next => options.prepareView ? options.prepareView(next) : next,
    applyView: next => {
      view.value = next; sheetId.value = next.activeSheetId; calls.applied.push(copy(next))
      const state = owner.value?.getSelectionState(next.id, sheetId.value), actual = state?.ranges[state.activeRangeIndex] ?? state?.ranges.at(-1)
      if (actual) selected.value = domainRange(actual)
      options.onApply?.(context)
    },
    selection: ranges => { calls.selected.push(copy(ranges)); selected.value = copy(ranges.at(-1)); },
    changed: value => { if (value.current()) { calls.changed.push(copy(view.value)); options.onChanged?.(context) } },
    focus: () => calls.focused.push(copy(selected.value)), notify: value => calls.notices.push(copy(value)),
    systemClipboard: {
      canRead: () => options.readerAvailable ?? true,
      read: async () => { calls.reads++; return options.read ? options.read() : calls.written.at(-1)
        ? { text: calls.written.at(-1).plain, html: calls.written.at(-1).html } : undefined },
      write: async value => { calls.written.push(copy(value)); return options.write ? options.write(value) : true },
    },
  }
  const select = (value, id = sheetId.value) => {
    if (owner.value) {
      const book = sdk.FOffice.newAPI(owner.value).getWorkbook(view.value.id)
      book.getSheetBySheetId(id).activate(); owner.value.setSelections(view.value.id, id, [apiRange(value)])
    }
    view.value.activeSheetId = id; sheetId.value = id; selected.value = copy(value)
  }
  select(selected.value)
  const ui = clipboardUi.useSheetClipboard(context)
  const current = () => owner.value ? owner.value.getWorkbookModel(view.value.id) : sdk.applyExcelWorkbookView(original, view.value, 'en-US')
  const cell = (row, col, index = 0) => current().sheets[index].cells[row + ':' + col]
  const history = () => {
    const unit = owner.value?.editor.history.units[view.value.id]
    return { undo: unit?.undo.length ?? 0, redo: unit?.redo.length ?? 0 }
  }
  return { ui, context, calls, owner, view, sheetId, selected, active, editing, currentUserId, hidePasteOptions, permission,
    exclusiveRange, shapeTextEditing, cellClipboardEnabled, selectedImageIds, original, select, current, cell, history }
}
function clipboardEvent(content = {}) {
  const data = new Map(Object.entries(content))
  return { defaultPrevented: false, stopped: false, target: undefined,
    preventDefault() { this.defaultPrevented = true }, stopPropagation() { this.stopped = true },
    clipboardData: { files: [], getData: key => data.get(key) ?? '', setData: (key, value) => data.set(key, value) }, data }
}
function keyEvent(key, extra = {}) { return { key, ctrlKey: true, metaKey: false, shiftKey: false, altKey: false, isComposing: false,
  keyCode: 0, defaultPrevented: false, preventDefault() { this.defaultPrevented = true }, ...extra } }

test('drawing-only clipboard hosts reject text, rich HTML, cell caches, optional paste and blank-grid copy/cut without a model write', async t => {
  for (const standalone of [false, true]) {
    const h = host(t, { standalone }), copied = await h.ui.runClipboardCommand('sheet.command.copy')
    h.cellClipboardEnabled.value = false; h.select(range(5, 4))
    const before = copy(h.current()), history = h.history(), writes = h.calls.written.length
    for (const params of [{ text: 'bad\tgrid\n1\t2' }, { html: '<table><tr><td>bad</td></tr></table>', text: 'bad' },
      { html: '<img src="https://example.test/untrusted.png">', text: '' }, { clipboardId: copied.clipboard.id }]) {
      const result = await h.ui.runClipboardCommand('sheet.command.paste', params)
      assert.equal(result.accepted, false); assert.equal(result.changed, false)
    }
    for (const command of ['sheet.command.copy', 'sheet.command.copy-formulas', 'sheet.command.cut']) assert.equal((await h.ui.runClipboardCommand(command)).accepted, false)
    assert.equal((await h.ui.runClipboardCommand('sheet.command.optional-paste', { mode: 'values' })).accepted, false)
    const copyEvent = clipboardEvent(); h.ui.handleCopy(copyEvent, true)
    assert.equal(copyEvent.defaultPrevented, true); assert.equal(copyEvent.data.size, 0)
    const pasteEvent = clipboardEvent({ 'text/plain': 'bad native paste', 'text/html': '<p>bad</p>' })
    h.ui.handlePaste(pasteEvent); await nextTick(); await Promise.resolve()
    assert.equal(pasteEvent.defaultPrevented, true)
    snapshotEqual(h.current(), before); assert.deepEqual(h.history(), history); assert.equal(h.calls.written.length, writes)
    assert.equal(h.ui.copyRange.value, undefined); assert.equal(h.ui.pasteOptions.value, undefined)
    assert.equal(h.ui.capabilities.value.copy.disabled, true); assert.equal(h.ui.capabilities.value.paste.values.disabled, true)
  }
})

test('drawing clipboard dispatch waits for the real host result and never interprets the object token as cell text', async t => {
  for (const accepted of [false, true]) {
    const task = deferred(), seen = []
    const h = host(t, { cellClipboardEnabled: false, pasteDrawingContent: async content => { seen.push(copy(content)); return task.promise } })
    const before = copy(h.current()), history = h.history(), content = { text: 'chart\n[office-chart:copy-token]', html: '<div data-office-chart-clipboard="copy-token">chart</div>' }
    let settled = false
    const pending = h.ui.runClipboardCommand('sheet.command.paste', content).then(result => { settled = true; return result })
    await Promise.resolve(); assert.equal(settled, false); snapshotEqual(h.current(), before)
    task.resolve(accepted); const result = await pending
    assert.equal(result.accepted, accepted); assert.equal(result.changed, accepted); assert.deepEqual(seen, [content])
    snapshotEqual(h.current(), before); assert.deepEqual(h.history(), history)
  }
})

test('drawing-only targets retain genuine focused-image clipboard paste and its one object history without writing hidden cells', async t => {
  for (const standalone of [false, true]) {
    const original = model(), source = original.sheets[0]
    source.images = [sheetImageAt('source-image', sheetClipboardObjectAxes(original, source))]
    const h = host(t, { standalone, model: original, selectedImageIds: ['source-image'] })
    const copied = await h.ui.runClipboardCommand('sheet.command.copy')
    assert.equal(copied.accepted, true); assert.equal(copied.imageClipboard.entries.length, 1)
    h.select(range(3, 2), original.sheets[1].id); h.selectedImageIds.value = []; h.cellClipboardEnabled.value = false
    const cells = h.current().sheets.map(sheet => copy(sheet.cells)), history = h.history()
    const result = await h.ui.runClipboardCommand('sheet.command.paste', { clipboardId: copied.imageClipboard.id })
    assert.equal(result.accepted, true); assert.equal(result.changed, true)
    assert.equal(h.current().sheets[1].images.length, 1)
    assert.deepEqual(h.current().sheets.map(sheet => copy(sheet.cells)), cells)
    assert.equal(h.history().undo, history.undo + (standalone ? 0 : 1))
  }
})

for (const standalone of [false, true]) test(`portable image HTML survives source disposal and still enforces target permissions (${standalone ? 'standalone' : 'Studio'})`, async t => {
  const original = model(), source = original.sheets[0]
  source.images = [sheetImageAt('portable-image', sheetClipboardObjectAxes(original, source))]
  const author = host(t, { model: original, selectedImageIds: ['portable-image'] })
  const copied = await author.ui.runClipboardCommand('sheet.command.copy')
  assert.equal(copied.accepted, true)
  author.owner.value.dispose()
  const seen = [], content = { text: copied.plain, html: copied.html }
  const target = host(t, { standalone, read: async () => content, permission: request => { seen.push(request); return true } })
  target.select(range(5, 4))
  const cells = target.current().sheets.map(sheet => copy(sheet.cells))
  const result = await target.ui.runClipboardCommand('sheet.command.paste')
  assert.equal(result.accepted, true); assert.equal(result.changed, true)
  assert.equal(target.current().sheets[0].images.length, 1)
  assert.deepEqual(target.current().sheets[0].images[0].resource, original.sheets[0].images[0].resource)
  assert.deepEqual(target.current().sheets.map(sheet => copy(sheet.cells)), cells)
  assert.ok(seen.some(request => request.phase === 'target' && request.point === 'edit'))
  assert.equal(target.history().undo, standalone ? 0 : 1)
  const beforeDenied = copy(target.current()), depth = target.history()
  target.permission.value = request => request.phase === 'target' && request.point === 'edit'
    ? { allowed: false, reason: 'Image target denied' } : true
  await target.ui.runClipboardCommand('sheet.command.paste')
  snapshotEqual(target.current(), beforeDenied); assert.deepEqual(target.history(), depth)
  assert.match(target.calls.notices.at(-1).message, /Image target denied/)
})

test('fixed range generateHTML projects rich content without changing clipboard, selection, history or firing copy events', t => {
  const h = host(t), studio = h.owner.value, api = sdk.FOffice.newAPI(studio)
  const range = api.getActiveWorkbook().getActiveSheet().getRange('A1:B2')
  const existing = studio.executeCommandSync('sheet.command.copy', { range: { startRow: 3, endRow: 3, startCol: 3, endCol: 3 } })
  const generation = studio.sheetClipboard.clipboardGeneration, selection = copy(studio.getSelections()), history = h.history()
  let before = 0, after = 0
  studio.events.addEvent(api.Event.BeforeClipboardChange, () => before++)
  studio.events.addEvent(api.Event.ClipboardChanged, () => after++)
  const html = range.generateHTML(), parsed = clipboardContent.parseSheetClipboardHtml(html)
  assert.equal(parsed.cells['0:0'].value, 'rich')
  assert.equal(richFonts.sheetCellRichTextFontValue(parsed.cells['0:0'].richText[0], 'bold'), true)
  assert.equal(parsed.cells['0:1'].formula, '=A2+$A$2')
  assert.equal(studio.sheetClipboard.getClipboard().id, existing.clipboard.id)
  assert.equal(studio.sheetClipboard.clipboardGeneration, generation)
  assert.deepEqual(copy(studio.getSelections()), selection)
  assert.deepEqual(h.history(), history)
  assert.deepEqual([before, after], [0, 0])
})

test('Excel HTML preserves raw decimal values, format escapes, forced text and in-cell breaks through paste and copy', async t => {
  const h = host(t), studio = h.owner.value, api = sdk.FOffice.newAPI(studio)
  const html = String.raw`<html lang="en-US"><head><style>
    .xl68 { mso-number-format:"0\.00"; }
    .xl69 { mso-number-format:"\0022USD\0022\ 0\.00"; }
  </style></head><body><table><tr>
    <td class="xl68" x:num="282.07999999999998"><span>282.08</span></td>
    <td class="xl69" x:num>12.50</td>
    <td x:str>00123<br style="mso-data-placement:same-cell">00124</td>
  </tr></table></body></html>`
  const imported = clipboardContent.parseSheetClipboardHtml(html)
  const raw = Number('282.07999999999998')
  assert.equal(imported.cells['0:0'].value, raw)
  assert.equal(imported.cells['0:0'].style.numberFormat, '0.00')
  assert.equal(imported.cells['0:0'].richText, undefined)
  assert.equal(imported.cells['0:1'].value, 12.5)
  assert.equal(imported.cells['0:1'].style.numberFormat, '"USD" 0.00')
  assert.equal(imported.cells['0:2'].value, '00123\n00124')
  const bare = clipboardContent.parseSheetClipboardHtml('<table lang="de-DE"><tr><td x:num>1.234,50</td></tr></table>')
  assert.equal(bare.cells['0:0'].value, 1234.5)
  h.select(range(5, 4))
  const history = h.history()
  assert.equal(await api.pasteIntoSheet(html, ''), true)
  assert.equal(h.cell(5, 4).value, raw)
  assert.equal(h.cell(5, 4).style.numberFormat, '0.00')
  assert.equal(h.cell(5, 6).value, '00123\n00124')
  assert.equal(h.history().undo, history.undo + 1)
  const exported = api.getActiveWorkbook().getActiveSheet().getRange('E6:G6').generateHTML()
  assert.ok(exported.includes('x:num="' + raw + '"'))
  assert.match(exported, /<br style="mso-data-placement:same-cell">/)
  studio.undo('workbook', h.view.value.id)
  assert.equal(h.cell(5, 4)?.value ?? null, null)
})

test('fixed root pasteIntoSheet shares rich planning, before/after events and one undo entry', async t => {
  const h = host(t), studio = h.owner.value, api = sdk.FOffice.newAPI(studio), events = []
  h.select(range(5, 4))
  studio.events.addEvent(api.Event.BeforeClipboardPaste, event => {
    events.push(['before', event.workbook.getId(), event.worksheet.getSheetId(), event.text, event.html])
  })
  studio.events.addEvent(api.Event.ClipboardPasted, event => events.push(['after', event.workbook.getId(), event.worksheet.getSheetId()]))
  const html = '<table><tr><td style="font-weight:bold">from HTML</td><td>12</td></tr></table>'
  const history = h.history()
  assert.equal(await api.pasteIntoSheet(html, 'ignored text'), true)
  assert.equal(h.cell(5, 4).value, 'from HTML')
  assert.equal(h.cell(5, 5).value, 12)
  assert.equal(h.cell(5, 4).style.font.bold, true)
  assert.equal(h.history().undo, history.undo + 1)
  assert.deepEqual(events.map(event => event[0]), ['before', 'after'])
  assert.deepEqual(events[0].slice(1), [h.view.value.id, h.sheetId.value, 'ignored text', html])
  studio.undo('workbook', h.view.value.id)
  assert.equal(h.cell(5, 4)?.value ?? null, null)
})

test('cancellable clipboard events preserve cache and document and settled observers cannot undo a successful operation', async t => {
  const h = host(t), studio = h.owner.value, api = sdk.FOffice.newAPI(studio)
  h.select(range(0, 0))
  const before = copy(studio.getWorkbookModel(h.view.value.id)), history = h.history(), generation = studio.sheetClipboard.clipboardGeneration
  const copyCancel = studio.events.addEvent(api.Event.BeforeClipboardChange, event => { event.cancel = true })
  assert.equal(studio.executeCommandSync('sheet.command.copy', {}).accepted, false)
  assert.equal(studio.sheetClipboard.clipboardGeneration, generation)
  copyCancel.dispose()
  let delivered = 0
  studio.events.addEvent(api.Event.ClipboardChanged, () => { throw new Error('observer failure') })
  studio.events.addEvent(api.Event.ClipboardChanged, event => {
    assert.equal(event.fromRange.getA1Notation(), 'A1')
    assert.equal(event.fromSheet.getSheetId(), h.sheetId.value)
    delivered++
  })
  assert.equal(studio.executeCommandSync('sheet.command.copy', {}).accepted, true)
  assert.equal(delivered, 1)
  const pasteCancel = studio.events.addEvent(api.Event.BeforeClipboardPaste, event => { event.cancel = true })
  assert.equal(await api.pasteIntoSheet(undefined, 'replacement'), false)
  pasteCancel.dispose()
  assert.deepEqual(copy(studio.getWorkbookModel(h.view.value.id)), before)
  assert.deepEqual(h.history(), history)
  assert.equal(await api.pasteIntoSheet(undefined, 'replacement'), true)
  assert.equal(h.cell(0, 0).value, 'replacement')
})

test('generateHTML async cancellation and copy-event reentrancy reject stale publication', async t => {
  const h = host(t), studio = h.owner.value, api = sdk.FOffice.newAPI(studio)
  const source = api.getActiveWorkbook().getActiveSheet().getRange('A1')
  const controller = new AbortController(); controller.abort()
  await assert.rejects(source.generateHTMLAsync({ signal: controller.signal }), error => error.code === 'COMPUTE_CANCELLED')
  const generation = studio.sheetClipboard.clipboardGeneration
  studio.events.addEvent(api.Event.BeforeClipboardChange, () => source.setValue('changed in before-copy'))
  assert.throws(() => studio.executeCommandSync('sheet.command.copy', {}), error => error.code === 'COMPUTE_STALE_RESULT')
  assert.equal(studio.sheetClipboard.clipboardGeneration, generation)
  assert.equal(h.cell(0, 0).value, 'changed in before-copy')
})

test('pasteIntoSheet keeps fixed HTML/file precedence and a cancelled image paste never starts decoding', async t => {
  const h = host(t), studio = h.owner.value, api = sdk.FOffice.newAPI(studio)
  h.select(range(5, 4))
  const file = new File([Uint8Array.from(atob(sheetImagePng.split(',')[1]), character => character.charCodeAt(0))], 'clipboard.png', { type: 'image/png' })
  assert.equal(await api.pasteIntoSheet('<table><tr><td>HTML wins</td></tr></table>', 'text', [file]), true)
  assert.equal(h.cell(5, 4).value, 'HTML wins')
  assert.equal(h.current().sheets[0].images?.length ?? 0, 0)
  let before = 0, after = 0
  studio.events.addEvent(api.Event.BeforeClipboardPaste, event => { before++; event.cancel = true })
  studio.events.addEvent(api.Event.ClipboardPasted, () => after++)
  const snapshot = copy(h.current()), history = h.history()
  assert.equal(await api.pasteIntoSheet('<img src="https://example.test/ignored-preview.png">', undefined, [file]), false)
  assert.equal(before, 1); assert.equal(after, 0)
  assert.deepEqual(copy(h.current()), snapshot)
  assert.deepEqual(h.history(), history)
})

test('Ribbon and native file paste honour cancellable events before reading files', async t => {
  for (const native of [false, true]) {
    const file = new File(['unused'], 'clipboard.png', { type: 'image/png' })
    const content = { text: 'image fallback', html: '<img src="https://example.test/image.png">', files: [file] }
    const h = host(t, { read: async () => content }), studio = h.owner.value, before = [], after = []
    let decoded = 0
    h.context.pasteImageFiles = async () => { decoded++; return true }
    studio.events.addEvent('BeforeClipboardPaste', event => { before.push([event.text, event.html]); event.cancel = true })
    studio.events.addEvent('ClipboardPasted', event => after.push(event))
    const snapshot = copy(h.current()), history = h.history()
    if (native) {
      const event = clipboardEvent({ 'text/plain': content.text, 'text/html': content.html })
      event.clipboardData.files = content.files; h.ui.handlePaste(event); await nextTick()
    } else assert.equal((await h.ui.runClipboardCommand('sheet.command.paste')).accepted, false)
    assert.deepEqual(before, [[content.text, content.html]])
    assert.equal(decoded, 0); assert.equal(after.length, 0)
    snapshotEqual(h.current(), snapshot); assert.deepEqual(h.history(), history)
  }
})

test('file paste rejects a before-event source edit, host navigation or user replacement', async t => {
  for (const change of ['content', 'navigation', 'user']) {
    const file = new File(['unused'], 'clipboard.png', { type: 'image/png' })
    const h = host(t, { read: async () => ({ files: [file] }) }), studio = h.owner.value
    let decoded = 0, after = 0
    h.context.pasteImageFiles = async () => { decoded++; return true }
    studio.events.addEvent('BeforeClipboardPaste', () => {
      if (change === 'content') sdk.FOffice.newAPI(studio).getActiveWorkbook().getActiveSheet().getRange('A1').setValue('observer edit')
      else if (change === 'navigation') h.select(range(0, 0), h.current().sheets[1].id)
      else h.currentUserId.value = 'replacement-user'
    })
    studio.events.addEvent('ClipboardPasted', () => after++)
    assert.equal(await h.ui.runClipboardCommand('sheet.command.paste'), undefined)
    assert.equal(decoded, 0); assert.equal(after, 0)
    assert.equal(h.calls.notices.filter(notice => notice.type === 'error').length, change === 'content' ? 1 : 0)
    assert.equal(h.history().undo, change === 'content' ? 1 : 0)
    if (change === 'content') assert.equal(h.cell(0, 0).value, 'observer edit')
    else if (change === 'navigation') assert.equal(h.sheetId.value, h.current().sheets[1].id)
    else assert.equal(h.currentUserId.value, 'replacement-user')
  }
})

test('file paste notifies once for the committed target and preserves image undo, redo and save', async t => {
  const file = new File(['prepared by host'], 'clipboard.png', { type: 'image/png' })
  const h = host(t, { read: async () => ({ files: [file], text: 'image' }) }), studio = h.owner.value, seen = []
  h.select(range(5, 4))
  h.context.pasteImageFiles = async (files, input) => {
    assert.equal(files[0], file); assert.equal(input.signal.aborted, false)
    return studio.executeCommandSync('sheet.command.insert-sheet-image-drawings', { ...input,
      row: input.range.startRow, column: input.range.startCol,
      resources: [imageSource.sheetImageResourceFromDataUrl(sheetImagePng, 'clipboard.png', 'clipboard-file-image')] })
  }
  const targetId = h.sheetId.value
  studio.events.addEvent('BeforeClipboardPaste', event => seen.push(['before', event.worksheet.getSheetId()]))
  studio.events.addEvent('ClipboardPasted', () => { h.select(range(1, 1), h.current().sheets[1].id); throw new Error('observer failure') })
  studio.events.addEvent('ClipboardPasted', event => seen.push(['after', event.worksheet.getSheetId()]))
  assert.equal((await h.ui.runClipboardCommand('sheet.command.paste')).accepted, true)
  assert.deepEqual(seen, [['before', targetId], ['after', targetId]])
  assert.equal(h.current().sheets[0].images.length, 1); assert.equal(h.history().undo, 1)
  const image = copy(h.current().sheets[0].images[0])
  assert.equal(image.anchor.row, 5); assert.equal(image.anchor.column, 4)
  studio.undo('workbook', h.current().id); assert.equal(h.current().sheets[0].images?.length ?? 0, 0)
  studio.redo('workbook', h.current().id); snapshotEqual(h.current().sheets[0].images[0], image)
  const api = sdk.FOffice.newAPI(studio), book = api.getActiveWorkbook()
  const reopened = api.createWorkbook({ ...book.save(), id: 'clipboard-file-reopened' })
  snapshotEqual(studio.getWorkbookModel(reopened.getId()).sheets[0].images[0], image)
})

test('system clipboard HTML tables win over unrelated image files in both hosts', async t => {
  for (const standalone of [false, true]) {
    const file = new File(['unused'], 'clipboard.png', { type: 'image/png' })
    const h = host(t, { standalone, read: async () => ({ files: [file], text: 'text', html: '<table><tr><td>HTML table</td></tr></table>' }) })
    let decoded = 0
    h.context.pasteImageFiles = async () => { decoded++; return true }
    h.select(range(5, 4))
    assert.equal((await h.ui.runClipboardCommand('sheet.command.paste')).accepted, true)
    assert.equal(h.cell(5, 4).value, 'HTML table'); assert.equal(decoded, 0)
  }
})

test('external forced strings keep their literal text and cannot become numbers or formula-only inputs', () => {
  const target = formatsModel().sheets[0].cells['4:4'], before = copy(target)
  for (const externalFormat of ['text', 'html']) for (const type of ['force_string', 'force-string', 'forcestring']) {
    for (const literal of ['00123', '=1+1']) {
      const source = { ...sdk.createCell(0, 0, literal), dataType: type }, original = copy(source)
      for (const mode of ['all', 'values']) {
        const pasted = clipboardCells.createSheetClipboardPastedCell(source, target, { row: 4, col: 4 }, mode,
          { rowDelta: 4, columnDelta: 4, externalFormat, date1904: false, region: 'en-US' })
        assert.equal(pasted.value, literal); assert.equal(pasted.formula, null); assert.equal(pasted.dataType, type)
        if (mode === 'values') assert.deepEqual(pasted.style.font, target.style.font)
      }
      const formulas = clipboardCells.createSheetClipboardPastedCell(source, target, { row: 4, col: 4 }, 'formulas',
        { rowDelta: 4, columnDelta: 4, externalFormat, date1904: false, region: 'en-US' })
      assert.deepEqual(formulas, before); assert.deepEqual(source, original)
    }
  }
  const plain = clipboardCells.createSheetClipboardPastedCell({ ...sdk.createCell(0, 0, '00123'), dataType: 'text' }, target,
    { row: 4, col: 4 }, 'values', { rowDelta: 4, columnDelta: 4, externalFormat: 'text', date1904: false, region: 'en-US' })
  assert.equal(plain.value, 123); assert.equal(plain.dataType, 'number'); assert.deepEqual(target, before)
})

test('values paste retains source rich-run fonts except over a formula while target formatting links recent history and reopen survive', async t => {
  for (const standalone of [false, true]) for (const formulaTarget of [false, true]) {
    const original = formatsModel(), source = original.sheets[0].cells['0:0']
    source.hyperlink = 'https://source.test/cell'
    source.richText = [
      { id: 'source-first', text: 'so', font: { family: 'Arial', size: 24, bold: false }, hyperlink: 'https://source.test/run', vendor: { retain: 1 } },
      { id: 'source-second', text: 'urce', fontFamily: 'Times New Roman', fontSize: 18, italic: true, vendor: { retain: 2 } },
    ]
    if (formulaTarget) Object.assign(original.sheets[0].cells['4:4'], { value: 91, formula: '=90+1', dataType: 'formula', cachedDataType: 'number', display: '91' })
    const h = host(t, { standalone, model: original, permission: request => request.point !== 'setCellStyle' })
    const before = copy(h.cell(4, 4)), values = []
    h.owner.value?.events.addEvent('SheetValueChanged', event => values.push(copy(event)))
    h.select(range(0, 0)); const copied = await h.ui.runClipboardCommand('sheet.command.copy'); h.select(range(4, 4))
    assert.equal(h.ui.capabilities.value.paste.values.disabled, false)
    const result = await h.ui.runClipboardCommand('sheet.command.paste-value', { clipboardId: copied.clipboard.id })
    assert.equal(result.accepted, true); assert.equal(result.changed, true)
    const pasted = copy(h.cell(4, 4)), expectedRuns = formulaTarget ? undefined : source.richText
    assert.equal(pasted.value, 'source'); assert.equal(pasted.formula, null); assert.equal(pasted.cachedDataType, null)
    assert.deepEqual(pasted.richText, expectedRuns)
    assert.deepEqual(pasted.style, before.style); assert.equal(pasted.hyperlink, before.hyperlink); assert.deepEqual(pasted.metadata, before.metadata)
    const view = h.view.value.sheets[0].cells.E5
    assert.deepEqual(view.richText, expectedRuns)
    assert.deepEqual(richFonts.sheetCellFontValues(view, 'family'), formulaTarget ? ['Courier New'] : ['Arial', 'Times New Roman'])
    assert.deepEqual(richFonts.sheetCellFontValues(view, 'size'), formulaTarget ? [16] : [24, 18]); assert.equal(h.calls.changed.length, 1)
    assert.equal(h.history().undo, standalone ? 0 : 1); assert.equal(h.ui.pasteOptions.value.mode, 'values')
    if (!standalone) assert.deepEqual(values.map(event => event.ranges.map(domainRange)), [[range(4, 4)]])
    const repeatBefore = copy(h.current())
    const repeated = await h.ui.runClipboardCommand('sheet.command.optional-paste', { type: 'SPECIAL_PASTE_VALUE' })
    snapshotEqual(h.current(), repeatBefore)
    snapshotEqual(h.cell(4, 4), pasted)
    assert.equal(repeated.accepted, true); assert.equal(repeated.changed, false); assert.equal(h.calls.changed.length, 1)
    snapshotEqual(h.cell(0, 0).richText, source.richText); snapshotEqual(h.cell(4, 4), pasted)
    if (standalone) continue
    const api = sdk.FOffice.newAPI(h.owner.value), book = api.getActiveWorkbook()
    book.undo(); snapshotEqual(h.cell(4, 4), before); book.redo(); snapshotEqual(h.cell(4, 4), pasted)
    const reopened = api.createWorkbook({ ...book.save(), id: 'clipboard-rich-values-reopened' })
    assert.deepEqual(h.owner.value.getWorkbookModel(reopened.getId()).sheets[0].cells['4:4'].richText, expectedRuns)
  }
})

test('values paste copies a cell image and its public body while a following plain value clears the old image content', () => {
  const source = sdk.createCell(0, 0, null), target = formatsModel().sheets[0].cells['4:4']
  source.image = { id: 'source-cell-image', title: 'Source', altText: 'Source image', vendor: { retain: true },
    resource: imageSource.sheetImageResourceFromDataUrl(sheetImagePng, 'source.png', 'source-cell-resource') }
  source.metadata = { publicBody: sdk.sheetCellImageToPublicBody(source), sheetImagePublicDrawingId: source.image.id }
  const before = copy(source), options = { rowDelta: 4, columnDelta: 4, date1904: false, region: 'en-US' }
  const pasted = clipboardCells.createSheetClipboardPastedCell(source, target, { row: 4, col: 4 }, 'values', options)
  assert.notEqual(pasted.image.id, source.image.id); assert.deepEqual(pasted.image.resource, source.image.resource)
  assert.deepEqual(pasted.image.vendor, source.image.vendor); assert.deepEqual(pasted.style.font, target.style.font)
  assert.notEqual(pasted.metadata.publicBody.id, source.metadata.publicBody.id)
  assert.equal(pasted.metadata.sheetImagePublicDrawingId, pasted.image.id)
  assert.deepEqual(pasted.metadata.publicBody.drawingsOrder, [pasted.image.id])
  assert.equal(pasted.metadata.publicBody.drawings[pasted.image.id].unitId, pasted.metadata.publicBody.id)
  assert.equal(pasted.metadata.publicBody.drawings[pasted.image.id].source, source.image.resource.source)
  assert.equal(pasted.metadata.publicBody.body.customBlocks[0].blockId, pasted.image.id)
  const publicBody = sdk.sheetCellImageToPublicBody(pasted)
  assert.deepEqual(publicBody.drawingsOrder, [pasted.image.id]); assert.equal(publicBody.body.customBlocks[0].blockId, pasted.image.id)
  assert.equal(Object.hasOwn(publicBody.drawings, source.image.id), false)
  assert.deepEqual(sdk.toExcelCellView(pasted).image.resource, source.image.resource); assert.deepEqual(source, before)
  const plain = clipboardCells.createSheetClipboardPastedCell(sdk.createCell(0, 0, 'plain'), pasted, { row: 4, col: 4 }, 'values', options)
  assert.equal(plain.value, 'plain'); assert.equal(plain.image, undefined); assert.equal(plain.richText, undefined)
  assert.equal(plain.metadata.publicBody, undefined); assert.equal(plain.metadata.sheetImagePublicDrawingId, undefined)
  assert.equal(plain.hyperlink, target.hyperlink); assert.deepEqual(plain.style.font, target.style.font)
  const formulaTarget = { ...copy(target), value: 91, formula: '=90+1', dataType: 'formula', cachedDataType: 'number', display: '91' }
  const flattened = clipboardCells.createSheetClipboardPastedCell(source, formulaTarget, { row: 4, col: 4 }, 'values', options)
  assert.equal(flattened.formula, null); assert.equal(flattened.image, undefined); assert.equal(flattened.metadata.publicBody, undefined)
  assert.equal(flattened.hyperlink, target.hyperlink); assert.deepEqual(flattened.style, target.style)
})

test('value permission and stop validation reject values paste before content, events, history or recent state change', async t => {
  for (const standalone of [false, true]) for (const blocked of ['permission', 'validation']) {
    const original = formatsModel()
    if (blocked === 'validation') original.sheets[0].dataValidations = [{ id: 'reject-values', type: 'custom', formula1: '=FALSE()',
      allowBlank: false, showErrorMessage: true, errorStyle: 'stop', error: 'Value edits are blocked', ranges: [range(4, 4)] }]
    const h = host(t, { standalone, model: original,
      permission: blocked === 'permission' ? request => request.point !== 'setCellValue' : undefined }), values = []
    h.owner.value?.events.addEvent('SheetValueChanged', event => values.push(copy(event)))
    h.select(range(0, 0)); const copied = await h.ui.runClipboardCommand('sheet.command.copy'); h.select(range(4, 4))
    const before = copy(h.current()), depth = h.history()
    const result = await h.ui.runClipboardCommand('sheet.command.paste-values', { clipboardId: copied.clipboard.id })
    assert.equal(result?.accepted ?? false, false); snapshotEqual(h.current(), before); assert.deepEqual(h.history(), depth)
    assert.equal(h.calls.changed.length, 0); assert.deepEqual(values, []); assert.equal(h.ui.pasteOptions.value, undefined)
    assert.ok(h.calls.notices.length > 0)
  }
})

test('formats planner replaces target run fonts and retains text, links, identities and extensions in model and view', () => {
  const original = formatsModel(), before = copy(original), sheet = original.sheets[0]
  const captured = clipboardModel.captureSheetClipboard(original, { unitId: original.id, sheetId: sheet.id, range: range(0, 0) }, { userId: 'local-user' })
  const plan = clipboardModel.createSheetClipboardPastePlan(original,
    { unitId: original.id, sheetId: sheet.id, range: range(4, 4) }, captured, 'formats', { userId: 'local-user', region: 'en-US' })
  assert.equal(plan.result.accepted, true); assert.equal(plan.result.changed, true)
  assert.deepEqual(plan.changedRanges[sheet.id], [range(4, 4)])
  const candidate = copy(original); clipboardModel.applySheetClipboardPastePlan(candidate, plan)
  const pasted = candidate.sheets[0].cells['4:4'], target = before.sheets[0].cells['4:4']
  assert.deepEqual(pasted.richText, formattedRuns); assert.equal(pasted.value, target.value)
  assert.equal(pasted.formula, target.formula); assert.equal(pasted.dataType, target.dataType)
  assert.equal(pasted.cachedDataType, target.cachedDataType); assert.equal(pasted.hyperlink, target.hyperlink)
  assert.deepEqual(pasted.metadata, target.metadata); assert.deepEqual(pasted.style.font, sheet.cells['0:0'].style.font)
  const view = sdk.toExcelWorkbookView(candidate).sheets[0].cells.E5
  assert.deepEqual(view.richText, formattedRuns)
  for (const field of Object.keys(pasted.style.font)) {
    assert.deepEqual(richFonts.sheetCellFontValues(view, field), [pasted.style.font[field], pasted.style.font[field]])
  }
  assert.deepEqual(clipboardModel.sheetClipboardChangedValueRanges(sheet, candidate.sheets[0]), [])
  assert.deepEqual(original, before); assert.deepEqual(captured.cells['0:0'].richText, sheet.cells['0:0'].richText)
})

test('run-only formats paste skips stop value validation and keeps one history entry through no-op, undo, redo and reopen', async t => {
  for (const standalone of [false, true]) {
    const original = formatsModel()
    original.sheets[0].dataValidations = [{ id: 'reject-value-edits', type: 'custom', formula1: '=FALSE()', allowBlank: false,
      showErrorMessage: true, errorStyle: 'stop', error: 'Value edits are blocked', ranges: [range(4, 4)] }]
    const h = host(t, { standalone, model: original }), before = copy(h.cell(4, 4)), values = []
    h.owner.value?.events.addEvent('SheetValueChanged', event => values.push(copy(event)))
    h.select(range(0, 0)); const copied = await h.ui.runClipboardCommand('sheet.command.copy')
    h.select(range(4, 4))
    const result = await h.ui.runClipboardCommand('sheet.command.paste-format', { clipboardId: copied.clipboard.id })
    assert.equal(result.accepted, true); assert.equal(result.changed, true); assert.deepEqual(result.issues, [])
    const pasted = copy(h.cell(4, 4))
    assert.deepEqual(pasted.richText, formattedRuns); assert.equal(pasted.value, before.value)
    assert.deepEqual(pasted.style.font, before.style.font); snapshotEqual(h.view.value.sheets[0].cells.E5.richText, formattedRuns)
    assert.deepEqual(values, []); assert.equal(h.calls.changed.length, 1); assert.equal(h.calls.notices.length, 0)
    assert.deepEqual(h.history(), { undo: standalone ? 0 : 1, redo: 0 })
    assert.equal(h.ui.pasteOptions.value.mode, 'formats'); await nextTick()
    assert.deepEqual(h.calls.focused.at(-1), range(4, 4))
    const redundant = await h.ui.runClipboardCommand('sheet.command.optional-paste', { type: 'SPECIAL_PASTE_FORMAT' })
    assert.equal(redundant.accepted, true); assert.equal(redundant.changed, false)
    snapshotEqual(h.cell(4, 4), pasted); assert.equal(h.calls.changed.length, 1); assert.deepEqual(values, [])
    assert.equal(h.history().undo, standalone ? 0 : 1)
    if (standalone) continue
    const api = sdk.FOffice.newAPI(h.owner.value), book = api.getActiveWorkbook()
    book.undo(); snapshotEqual(h.cell(4, 4), before)
    book.redo(); snapshotEqual(h.cell(4, 4), pasted)
    const saved = book.save(), reopened = api.createWorkbook({ ...saved, id: 'clipboard-formats-reopened' })
    assert.deepEqual(h.owner.value.getWorkbookModel(reopened.getId()).sheets[0].cells['4:4'], pasted)
  }
})

test('recent formats replacement restores real values and formulas while excluding cells changed only by formatting from value events', async t => {
  for (const standalone of [false, true]) {
    const original = formatsModel(), sheet = original.sheets[0]
    sheet.cells['4:5'] = { ...sdk.createCell(4, 5, 4), formula: '=2+2', dataType: 'formula', cachedDataType: 'number' }
    sheet.cells['0:2'] = sdk.createCell(0, 2, 8); sheet.cells['0:2'].style.font.bold = true; sheet.cells['0:2'].authoredStyle.font = { bold: true }
    sheet.cells['4:6'] = sdk.createCell(4, 6, 8)
    const h = host(t, { standalone, model: original }), initial = copy(h.current()), values = []
    h.owner.value?.events.addEvent('SheetValueChanged', event => values.push(copy(event)))
    h.select(range(0, 0, 0, 2)); const copied = await h.ui.runClipboardCommand('sheet.command.copy')
    h.select(range(4, 4)); assert.equal((await h.ui.runClipboardCommand('sheet.command.paste', { clipboardId: copied.clipboard.id })).accepted, true)
    assert.equal(h.cell(4, 4).value, 'source'); assert.equal(h.cell(4, 5).formula, '=E6+$A$2')
    assert.equal(h.cell(4, 6).style.font.bold, true)
    if (!standalone) assert.deepEqual(values.at(-1).ranges.map(domainRange), [range(4, 4, 4, 5)])
    values.length = 0
    const result = await h.ui.runClipboardCommand('sheet.command.optional-paste', { type: 'SPECIAL_PASTE_FORMAT' })
    assert.equal(result.accepted, true); assert.equal(result.changed, true)
    assert.equal(h.cell(4, 4).value, 'target runs'); snapshotEqual(h.cell(4, 4).richText, formattedRuns)
    assert.equal(h.cell(4, 5).formula, '=2+2'); assert.equal(h.cell(4, 5).value, 4); assert.equal(h.cell(4, 6).style.font.bold, true)
    assert.equal(h.ui.pasteOptions.value.mode, 'formats'); assert.equal(h.calls.changed.length, 2)
    assert.equal(h.history().undo, standalone ? 0 : 1)
    if (standalone) continue
    assert.equal(values.length, 1); assert.deepEqual(values[0].ranges.map(domainRange), [range(4, 4, 4, 5)])
    const amended = copy(h.current()), book = sdk.FOffice.newAPI(h.owner.value).getActiveWorkbook()
    assert.equal(h.owner.value.sheetClipboard.recentPaste.mode, 'formats')
    book.undo(); snapshotEqual(h.current().sheets[0].cells, initial.sheets[0].cells)
    book.redo(); snapshotEqual(h.current().sheets[0].cells, amended.sheets[0].cells)
  }
})

test('clipboard value ranges ignore modeled run fonts, empty styled cells and geometry but retain sparse content changes', () => {
  const before = formatsModel().sheets[0], after = copy(before)
  before.cells['4:4'].richText = copy(formattedRuns)
  after.cells['4:4'].richText = copy(formattedRuns); after.cells['4:4'].style.fill = '#abcdef'
  after.cells['6:8'] = sdk.createCell(6, 8, null); after.cells['6:8'].style.font.bold = true
  after.columnWidths[4] = 200; after.mergedRanges = [range(8, 8, 8, 9)]
  assert.deepEqual(clipboardModel.sheetClipboardChangedValueRanges(before, after), [])
  after.cells['4:4'].richText[0].hyperlink = 'https://changed.test/run'
  after.cells['4:5'] = sdk.createCell(4, 5, 9); after.cells['6:8'].value = 'sparse'; after.cells['6:8'].dataType = 'text'
  assert.deepEqual(clipboardModel.sheetClipboardChangedValueRanges(before, after), [range(4, 4, 4, 5), range(6, 8)])
  assert.equal(before.cells['4:4'].richText[0].hyperlink, 'https://target.test/run')
})

test('native copy writes plain and HTML flavours while cut retains its source until a paste commits', t => {
  const h = host(t), before = copy(h.current()), event = clipboardEvent()
  h.ui.handleCopy(event)
  assert.equal(event.defaultPrevented, true); assert.equal(event.stopped, true); assert.equal(event.data.get('text/plain'), 'rich\t5')
  assert.ok(clipboardContent.sheetClipboardIdFromHtml(event.data.get('text/html')))
  assert.deepEqual(h.ui.copyRange.value, range(0, 0, 0, 1)); snapshotEqual(h.current(), before); assert.deepEqual(h.history(), { undo: 0, redo: 0 })
  h.ui.handleCopy(clipboardEvent(), true)
  assert.equal(h.owner.value.sheetClipboard.clipboard.copyType, 'cut'); snapshotEqual(h.current(), before)
})

test('copy-formulas uses the same snapshot command and leaves nonformula source cells absent', async t => {
  const h = host(t), result = await h.ui.runClipboardCommand('sheet.command.copy-formula-only')
  assert.equal(result.accepted, true); assert.equal(result.clipboard.formulaOnly, true); assert.equal(result.plain, '\t=A2+$A$2')
  assert.deepEqual(Object.keys(result.clipboard.cells), ['0:1']); assert.equal(h.calls.written.length, 1); assert.equal(h.history().undo, 0)
})

test('a matching native HTML token keeps complete rich runs, hyperlinks, metadata and relative formula references', async t => {
  const h = host(t), event = clipboardEvent(), source = copy(h.cell(0, 0))
  h.ui.handleCopy(event); h.select(range(4, 4)); h.ui.handlePaste(clipboardEvent(Object.fromEntries(event.data)))
  await vi.waitFor(() => assert.ok(h.cell(4, 4)))
  snapshotEqual(h.cell(4, 4).richText, source.richText); assert.equal(h.cell(4, 4).hyperlink, source.hyperlink)
  snapshotEqual(h.cell(4, 4).metadata.vendor, source.metadata.vendor); assert.equal(h.cell(4, 5).formula, '=E6+$A$2')
  assert.equal(h.history().undo, 1); assert.equal(h.calls.changed.length, 1)
})

test('clipboard keydown leaves C X V defaults intact and Shift V routes the following native paste to values', t => {
  const h = host(t), event = clipboardEvent(); h.ui.handleCopy(event)
  for (const key of ['c', 'x', 'v']) { const keyboard = keyEvent(key); assert.equal(h.ui.handleClipboardKeydown(keyboard), true); assert.equal(keyboard.defaultPrevented, false) }
  const keyboard = keyEvent('v', { shiftKey: true }); h.ui.handleClipboardKeydown(keyboard); h.select(range(4, 4))
  h.ui.handlePaste(clipboardEvent(Object.fromEntries(event.data)))
  assert.equal(h.cell(4, 5).formula, null); assert.equal(h.cell(4, 5).value, 5)
  assert.equal(h.cell(4, 4).style.fill, null); snapshotEqual(h.cell(4, 4).richText, h.cell(0, 0).richText)
})

test('explicit text, clipboard IDs and fixed Univer paste hooks bypass browser reads and share mode validation', async t => {
  const h = host(t); await h.ui.runClipboardCommand('sheet.command.copy'); const id = h.owner.value.sheetClipboard.clipboard.id
  h.select(range(4, 4)); let result = await h.ui.runClipboardCommand('sheet.command.paste', { clipboardId: id, value: 'special-paste-value' })
  assert.equal(result.accepted, true); assert.equal(h.cell(4, 5).value, 5); assert.equal(h.cell(4, 5).formula, null); assert.equal(h.calls.reads, 0)
  h.select(range(8, 4)); result = await h.ui.runClipboardCommand('sheet.command.paste', { text: '12.5%\t\'00123' })
  assert.equal(result.accepted, true); assert.equal(h.cell(8, 4).value, .125); assert.equal(h.cell(8, 5).value, '00123'); assert.equal(h.calls.reads, 0)
  const before = copy(h.current())
  assert.equal(await h.ui.runClipboardCommand('sheet.command.paste-values', { mode: 'formulas', text: 'x' }), undefined)
  assert.equal(await h.ui.runClipboardCommand('sheet.command.paste', { text: 7 }), undefined)
  snapshotEqual(h.current(), before); assert.ok(h.calls.notices.some(item => item.type === 'error'))
})

test('fixed Univer paste types survive UI routing and reject conflicting modes in production and standalone hosts', async t => {
  for (const standalone of [false, true]) {
    const original = model(); original.sheets[0].cells['4:4'] = sdk.createCell(4, 4, 'old')
    original.sheets[0].cells['4:4'].style.font.bold = true; original.sheets[0].cells['4:4'].authoredStyle.font = { bold: true }
    const h = host(t, { standalone, model: original }), copied = await h.ui.runClipboardCommand('sheet.command.copy')
    h.select(range(4, 4)); await h.ui.runClipboardCommand('sheet.command.paste')
    const reads = h.calls.reads, result = await h.ui.runClipboardCommand('sheet.command.optional-paste', { type: 'SPECIAL_PASTE_VALUE' })
    assert.equal(result.accepted, true); assert.equal(h.cell(4, 4).style.font.bold, true)
    assert.equal(h.cell(4, 5).value, 5); assert.equal(h.cell(4, 5).formula, null); assert.equal(h.ui.pasteOptions.value.mode, 'values')
    if (!standalone) {
      assert.equal(h.calls.commands.findLast(command => command.id === 'sheet.command.optional-paste').params.type, 'SPECIAL_PASTE_VALUE')
      assert.equal(h.history().undo, 1)
    }
    const before = copy(h.current()), noticeCount = h.calls.notices.length
    for (const params of [{ type: 'SPECIAL_PASTE_FORMULA', mode: 'values' },
      { type: 'SPECIAL_PASTE_FORMULA', value: 'special-paste-value' }, { type: 'unknown-type' }, { type: 7 }]) {
      assert.equal(await h.ui.runClipboardCommand('sheet.command.optional-paste', params), undefined)
    }
    assert.equal(await h.ui.runClipboardCommand('sheet.command.paste-values', { type: 'SPECIAL_PASTE_FORMULA', text: 'x' }), undefined)
    snapshotEqual(h.current(), before); assert.equal(h.calls.notices.length, noticeCount + 5)
    h.select(range(8, 4))
    assert.equal((await h.ui.runClipboardCommand('sheet.command.paste-formula', {
      clipboardId: copied.clipboard.id, type: 'SPECIAL_PASTE_FORMULA', mode: 'formulas', value: 'special-paste-formula',
    })).accepted, true)
    assert.equal(h.cell(8, 5).formula, '=E10+$A$2'); assert.equal(h.calls.reads, reads)
    if (!standalone) assert.equal(h.calls.commands.findLast(command => command.id === 'sheet.command.paste-formula').params.type, 'SPECIAL_PASTE_FORMULA')
  }
})

test('a genuinely empty or media-only reader result never falls back to an older internal clipboard', async t => {
  for (const content of [{ text: '', html: '' }, {}]) {
    const h = host(t, { read: async () => content }); await h.ui.runClipboardCommand('sheet.command.copy'); h.select(range(4, 4))
    const before = copy(h.current()), result = await h.ui.runClipboardCommand('sheet.command.paste')
    assert.equal(result.accepted, false); assert.equal(result.reason, 'empty-clipboard'); snapshotEqual(h.current(), before)
    assert.equal(h.history().undo, 0); assert.equal(h.calls.changed.length, 0)
  }
})

test('an unavailable or refused reader can use the captured internal ID without replacing clipboard semantics', async t => {
  for (const read of [async () => undefined, async () => { throw new Error('reader permission denied') }]) {
    const h = host(t, { read }); await h.ui.runClipboardCommand('sheet.command.copy'); h.select(range(4, 4))
    assert.equal((await h.ui.runClipboardCommand('sheet.command.paste')).accepted, true)
    snapshotEqual(h.cell(4, 4).richText, h.cell(0, 0).richText); assert.equal(h.history().undo, 1)
  }
})

test('a foreign HTML token cannot select an old internal snapshot through a missing cache ID', async t => {
  const h = host(t, { read: async () => ({ text: 'external', html: '<table data-office-clipboard-id="foreign-id"><tr><td>external</td></tr></table>' }) })
  await h.ui.runClipboardCommand('sheet.command.copy'); h.select(range(4, 4))
  assert.equal((await h.ui.runClipboardCommand('sheet.command.paste')).accepted, true)
  assert.equal(h.cell(4, 4).value, 'external'); assert.equal(h.cell(4, 4).richText?.some(run => run.vendor?.retain === 1) ?? false, false)
})

test('an explicit clipboard ID cannot select a conflicting cached snapshot when HTML was also supplied', async t => {
  for (const standalone of [false, true]) {
    const h = host(t, { standalone }), copied = await h.ui.runClipboardCommand('sheet.command.copy')
    h.select(range(4, 4))
    const result = await h.ui.runClipboardCommand('sheet.command.paste', { clipboardId: 'different-id', html: copied.html, text: copied.plain })
    assert.equal(result.accepted, true); assert.equal(h.cell(4, 4).richText?.some(run => run.vendor?.retain === 1) ?? false, false)
    assert.equal(h.calls.reads, 0)
  }
})

test('async paste uses its captured target and preserves a later complete selection and focus', async t => {
  const pending = deferred(), h = host(t, { read: () => pending.promise }); h.select(range(4, 4))
  const result = h.ui.runClipboardCommand('sheet.command.paste'); h.select(range(8, 7)); const after = copy(h.owner.value.getSelectionState())
  pending.resolve({ text: 'fixed target' }); assert.equal((await result).accepted, true); await nextTick()
  assert.equal(h.cell(4, 4).value, 'fixed target'); assert.equal(h.cell(8, 7), undefined)
  assert.deepEqual(h.owner.value.getSelectionState(), after); assert.deepEqual(h.selected.value, range(8, 7)); assert.equal(h.calls.focused.length, 0)
})

test('switching sheets while the reader waits rejects the old paste without any publication', async t => {
  const pending = deferred(), h = host(t, { read: () => pending.promise }), task = h.ui.runClipboardCommand('sheet.command.paste')
  h.select(range(3, 3), h.original.sheets[1].id); pending.resolve({ text: 'late' })
  assert.equal((await task).reason, 'stale-target'); assert.equal(h.calls.applied.length, 0); assert.equal(h.history().undo, 0)
})

test('switching units while the reader waits cannot paste into either the old or new workbook', async t => {
  const pending = deferred(), h = host(t, { read: () => pending.promise }), task = h.ui.runClipboardCommand('sheet.command.paste')
  const replacement = sdk.FOffice.newAPI(h.owner.value).createWorkbook({ ...model(), id: 'clipboard-other-unit' })
  h.view.value = sdk.toExcelWorkbookView(h.owner.value.getWorkbookModel(replacement.getId())); h.sheetId.value = h.view.value.activeSheetId
  pending.resolve({ text: 'late' }); assert.equal((await task).reason, 'stale-target')
  assert.equal(h.calls.changed.length, 0); assert.equal(h.history().undo, 0)
})

test('same-ID model replacement and history reset each invalidate a pending read', async t => {
  for (const reset of [h => h.owner.value.editor.workbook.replace(copy(h.current())), h => h.owner.value.editor.history.clear(h.view.value.id)]) {
    const pending = deferred(), h = host(t, { read: () => pending.promise }), task = h.ui.runClipboardCommand('sheet.command.paste')
    reset(h); pending.resolve({ text: 'late' }); assert.equal((await task).reason, 'stale-target')
    assert.equal(h.calls.changed.length, 0); assert.equal(h.history().undo, 0)
  }
})

test('a new content edit after target capture rejects a late read and preserves that edit', async t => {
  const pending = deferred(), h = host(t, { read: () => pending.promise }), task = h.ui.runClipboardCommand('sheet.command.paste')
  sdk.FOffice.newAPI(h.owner.value).getActiveWorkbook().getActiveSheet().getRange('A4').setValue('new edit')
  const after = copy(h.current()), depth = h.history(); pending.resolve({ text: 'late' })
  assert.equal((await task).reason, 'stale-target'); snapshotEqual(h.current(), after); assert.deepEqual(h.history(), depth)
  assert.equal(h.calls.changed.length, 0)
})

test('studio rebinding, a replaced view and deactivation independently invalidate a captured host', async t => {
  for (const reset of [h => {
    h.owner.value = new sdk.OfficeStudio({ workbook: model() }); t.onTestFinished(() => h.owner.value.dispose())
  }, h => { h.view.value = copy(h.view.value) }, h => { h.view.value.sheets[0] = copy(h.view.value.sheets[0]) },
  h => { h.active.value = false }, h => { h.editing.value = true }]) {
    const pending = deferred(), h = host(t, { read: () => pending.promise }), task = h.ui.runClipboardCommand('sheet.command.paste')
    reset(h); pending.resolve({ text: 'late' }); assert.equal((await task).reason, 'stale-target'); assert.equal(h.calls.applied.length, 0)
  }
})

test('a newer paste request wins when clipboard readers settle out of order', async t => {
  const first = deferred(), second = deferred(), reads = [first, second], h = host(t, { read: () => reads.shift().promise })
  h.select(range(4, 4)); const old = h.ui.runClipboardCommand('sheet.command.paste'); h.select(range(8, 7)); const newer = h.ui.runClipboardCommand('sheet.command.paste')
  second.resolve({ text: 'new request' }); assert.equal((await newer).accepted, true)
  first.resolve({ text: 'old request' }); assert.equal((await old).reason, 'stale-target')
  assert.equal(h.cell(8, 7).value, 'new request'); assert.equal(h.cell(4, 4), undefined); assert.equal(h.history().undo, 1)
})

test('Escape cancels an awaiting paste and removes marks while retaining ordinary copied content', async t => {
  const pending = deferred(), h = host(t, { read: () => pending.promise }); await h.ui.runClipboardCommand('sheet.command.copy')
  const id = h.owner.value.sheetClipboard.clipboard.id; h.select(range(4, 4)); const task = h.ui.runClipboardCommand('sheet.command.paste')
  const escape = keyEvent('Escape', { ctrlKey: false }); assert.equal(h.ui.handleClipboardKeydown(escape), true); assert.equal(escape.defaultPrevented, true)
  assert.equal(h.owner.value.sheetClipboard.copyMark, undefined); assert.equal(h.owner.value.sheetClipboard.clipboard.id, id)
  pending.resolve({ text: 'late' }); assert.equal((await task).reason, 'stale-target'); assert.equal(h.history().undo, 0)
})

test('Escape on a different sheet also cancels a pending cut and keeps the source untouched', async t => {
  const h = host(t), before = copy(h.current()); await h.ui.runClipboardCommand('sheet.command.cut'); h.select(range(3, 3), h.original.sheets[1].id)
  assert.equal(h.ui.copyRange.value, undefined); assert.equal(h.ui.handleClipboardKeydown(keyEvent('Escape', { ctrlKey: false })), true)
  assert.equal(h.owner.value.sheetClipboard.clipboard, undefined); snapshotEqual(h.current().sheets[0], before.sheets[0]); assert.equal(h.history().undo, 0)
})

test('a rejected cancel-copy command reports failure while still invalidating an awaiting paste for both UI entry paths', async t => {
  for (const nativeEscape of [false, true]) {
    const pending = deferred(), h = host(t, { read: () => pending.promise })
    await h.ui.runClipboardCommand('sheet.command.cut'); h.select(range(4, 4)); h.calls.focused.length = 0
    const before = copy(h.current()), paste = h.ui.runClipboardCommand('sheet.command.paste')
    h.owner.value.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'sheet.operation.cancel-copy') event.cancel = true })
    if (nativeEscape) {
      const keyboard = keyEvent('Escape', { ctrlKey: false })
      assert.equal(h.ui.handleClipboardKeydown(keyboard), true); assert.equal(keyboard.defaultPrevented, true)
    } else assert.equal(await h.ui.runClipboardCommand('sheet.operation.cancel-copy'), false)
    assert.ok(h.ui.copyRange.value); assert.equal(h.owner.value.sheetClipboard.clipboard.copyType, 'cut')
    assert.equal(h.calls.notices.length, 1); assert.equal(h.calls.notices[0].type, 'error')
    pending.resolve({ text: 'late' }); assert.equal((await paste).reason, 'stale-target'); await nextTick()
    snapshotEqual(h.current(), before); assert.equal(h.history().undo, 0)
    assert.equal(h.calls.changed.length, 0); assert.equal(h.calls.focused.length, 0)
  }
})

test('a successful cut moves once and leaves one shared content history transaction', async t => {
  const h = host(t), source = copy(h.cell(0, 0)); await h.ui.runClipboardCommand('sheet.command.cut'); h.select(range(4, 4))
  assert.equal((await h.ui.runClipboardCommand('sheet.command.paste')).accepted, true)
  assert.equal(h.cell(0, 0), undefined); snapshotEqual(h.cell(4, 4).richText, source.richText)
  assert.equal(h.owner.value.sheetClipboard.clipboard, undefined); assert.equal(h.owner.value.sheetClipboard.copyMark, undefined); assert.equal(h.history().undo, 1)
  sdk.FOffice.newAPI(h.owner.value).getActiveWorkbook().undo(); snapshotEqual(h.cell(0, 0).richText, source.richText); assert.equal(h.cell(4, 4), undefined)
})

test('a changed cut source is refused atomically and remains available for reselection', async t => {
  const h = host(t); await h.ui.runClipboardCommand('sheet.command.cut')
  sdk.FOffice.newAPI(h.owner.value).getActiveWorkbook().getActiveSheet().getRange('A1').setValue('changed source')
  h.view.value = sdk.toExcelWorkbookView(h.current()); h.select(range(4, 4)); const before = copy(h.current()), depth = h.history()
  const result = await h.ui.runClipboardCommand('sheet.command.paste')
  assert.equal(result.accepted, false); assert.equal(result.reason, 'stale-source'); snapshotEqual(h.current(), before); assert.deepEqual(h.history(), depth)
  assert.equal(h.owner.value.sheetClipboard.clipboard.copyType, 'cut')
})

test('cancellation, protected destinations and stop validation preserve content, cut state and history', async t => {
  for (const [command, setup] of [
    ['sheet.command.paste', h => h.owner.value.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'sheet.command.paste') event.cancel = true })],
    ['sheet.command.paste', h => {
      const sheet = h.current().sheets[0]; sheet.rangeProtectionRules = [{ id: 'locked', permissionId: 'locked-permission', ownerUserId: 'remote',
        allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView', description: '', ranges: [range(4, 4, 4, 5)] }]
    }], ['sheet.command.paste-value', h => {
      h.current().sheets[0].dataValidations = [{ id: 'stop', type: 'whole', operator: 'between', formula1: '1', formula2: '2',
        allowBlank: false, showErrorMessage: true, errorStyle: 'stop', errorTitle: '范围', error: '1 到 2', ranges: [range(4, 4, 4, 5)] }]
    }]]) {
    const h = host(t); await h.ui.runClipboardCommand('sheet.command.cut'); setup(h)
    h.view.value = sdk.toExcelWorkbookView(h.current()); h.select(range(4, 4)); const before = copy(h.current()), depth = h.history()
    const result = await h.ui.runClipboardCommand(command)
    assert.equal(result?.accepted ?? false, false); snapshotEqual(h.current(), before); assert.deepEqual(h.history(), depth)
    assert.equal(h.owner.value.sheetClipboard.clipboard.copyType, 'cut'); assert.equal(h.calls.changed.length, 0); assert.ok(h.calls.notices.length)
  }
})

test('production optional paste amends the original undo entry and keeps its chosen redo result', async t => {
  const h = host(t); await h.ui.runClipboardCommand('sheet.command.copy'); h.select(range(4, 4))
  await h.ui.runClipboardCommand('sheet.command.paste'); assert.equal(h.ui.pasteOptions.value.mode, 'all')
  assert.deepEqual(h.owner.value.sheetClipboard.recentPaste.target.range, range(4, 4))
  assert.deepEqual(h.ui.pasteOptions.value.range, range(4, 4, 4, 5))
  const result = await h.ui.runClipboardCommand('sheet.command.optional-paste', { value: 'special-paste-value' })
  assert.equal(result.accepted, true); assert.equal(h.cell(4, 5).formula, null); assert.equal(h.cell(4, 5).value, 5)
  assert.equal(h.history().undo, 1); assert.equal(h.ui.pasteOptions.value.mode, 'values')
  const book = sdk.FOffice.newAPI(h.owner.value).getActiveWorkbook(); book.undo(); assert.equal(h.cell(4, 4), undefined)
  book.redo(); assert.equal(h.cell(4, 5).value, 5); assert.equal(h.cell(4, 5).formula, null)
})

test('recent options disappear after an intervening edit and cannot amend its history', async t => {
  const h = host(t); await h.ui.runClipboardCommand('sheet.command.copy'); h.select(range(4, 4)); await h.ui.runClipboardCommand('sheet.command.paste')
  sdk.FOffice.newAPI(h.owner.value).getActiveWorkbook().getActiveSheet().getRange('J12').setValue('later edit')
  h.view.value = sdk.toExcelWorkbookView(h.current()); const before = copy(h.current()), depth = h.history()
  assert.equal(h.ui.pasteOptions.value, undefined)
  assert.equal((await h.ui.runClipboardCommand('sheet.command.optional-paste', { mode: 'values' })).accepted, false)
  snapshotEqual(h.current(), before); assert.deepEqual(h.history(), depth)
})

test('optional paste refuses a different explicit clipboard ID in production and standalone modes', async t => {
  for (const standalone of [false, true]) {
    const h = host(t, { standalone }); await h.ui.runClipboardCommand('sheet.command.copy'); h.select(range(4, 4))
    await h.ui.runClipboardCommand('sheet.command.paste'); const before = copy(h.current()), depth = h.history()
    const result = await h.ui.runClipboardCommand('sheet.command.optional-paste', { clipboardId: 'different-id', mode: 'values' })
    assert.equal(result.reason, 'stale-paste'); snapshotEqual(h.current(), before); assert.deepEqual(h.history(), depth)
    assert.equal(h.ui.pasteOptions.value.mode, 'all')
  }
})

test('a post-apply host change prevents old UI notifications, selection writes and focus restoration', async t => {
  const h = host(t, { onApply: context => {
    const other = sdk.FOffice.newAPI(context.studio()).createWorkbook({ ...model(), id: 'post-apply-new-unit' })
    h.view.value = sdk.toExcelWorkbookView(context.studio().getWorkbookModel(other.getId())); h.sheetId.value = h.view.value.activeSheetId
  } })
  await h.ui.runClipboardCommand('sheet.command.copy'); h.select(range(4, 4)); h.calls.focused.length = 0
  const result = await h.ui.runClipboardCommand('sheet.command.paste'); await nextTick()
  assert.equal(result.accepted, true); assert.equal(h.calls.changed.length, 0); assert.equal(h.calls.selected.length, 0); assert.equal(h.calls.focused.length, 0)
})

test('a same-ID view replacement during apply cannot publish that new view as the paste result', async t => {
  const h = host(t, { onApply: () => {
    h.view.value = copy(h.view.value); h.view.value.sheets[0].cells.E5 = { value: 'new UI host' }
  } })
  await h.ui.runClipboardCommand('sheet.command.copy'); h.select(range(4, 4)); h.calls.focused.length = 0
  const result = await h.ui.runClipboardCommand('sheet.command.paste'); await nextTick()
  assert.equal(result.accepted, true); assert.equal(h.cell(4, 4).value, 'rich')
  assert.equal(h.view.value.sheets[0].cells.E5.value, 'new UI host'); assert.equal(h.calls.changed.length, 0); assert.equal(h.calls.focused.length, 0)
})

test('a view change from a change listener keeps the completed transaction and suppresses deferred focus', async t => {
  const h = host(t, { onChanged: () => { h.view.value.sheets[0].cells.J12 = { value: 'new UI input' } } })
  await h.ui.runClipboardCommand('sheet.command.copy'); h.select(range(4, 4)); h.calls.focused.length = 0
  const result = await h.ui.runClipboardCommand('sheet.command.paste'); await nextTick()
  assert.equal(result.accepted, true); assert.equal(h.history().undo, 1); assert.equal(h.calls.changed.length, 1); assert.equal(h.calls.focused.length, 0)
})

test('standalone optional paste restores original styles even when its replacement plan is a no-op on the original', async t => {
  const source = model(), sheet = source.sheets[0]; sheet.cells['0:0'] = sdk.createCell(0, 0, 'same')
  sheet.cells['4:4'] = sdk.createCell(4, 4, 'same'); sheet.cells['4:4'].style.font.bold = true; sheet.cells['4:4'].authoredStyle.font = { bold: true }
  const h = host(t, { standalone: true, model: source }); h.select(range(0, 0)); await h.ui.runClipboardCommand('sheet.command.copy')
  h.select(range(4, 4)); assert.equal((await h.ui.runClipboardCommand('sheet.command.paste')).changed, true); assert.equal(h.cell(4, 4).style.font.bold, false)
  const switched = await h.ui.runClipboardCommand('sheet.command.optional-paste', { mode: 'values' })
  assert.equal(switched.accepted, true); assert.equal(switched.changed, true); assert.equal(h.cell(4, 4).style.font.bold, true)
  assert.equal(h.calls.changed.length, 2); assert.equal(h.ui.pasteOptions.value.mode, 'values'); assert.equal(h.context.studio(), undefined)
})

test('optional paste rechecks restored column width permission in production and standalone hosts', async t => {
  for (const standalone of [false, true]) {
    const source = model()
    source.sheets[0].rangeProtectionRules = [{ id: 'width-protection', permissionId: 'width-permission', ownerUserId: 'local-user',
      allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView', description: '', ranges: [range(10, 4)] }]
    const h = host(t, { standalone, model: source }), copied = await h.ui.runClipboardCommand('sheet.command.copy')
    h.select(range(4, 4)); await h.ui.runClipboardCommand('sheet.command.paste-column-widths', { clipboardId: copied.clipboard.id })
    assert.equal(h.ui.pasteOptions.value.mode, 'columnWidths'); assert.equal(h.calls.changed.length, 1)
    if (standalone) h.currentUserId.value = 'remote-user'
    else h.current().sheets[0].rangeProtectionRules[0].ownerUserId = 'remote-user'
    const before = copy(h.current()), depth = h.history()
    assert.equal(h.ui.pasteOptionsCapabilities.value.paste.values.disabled, true)
    assert.equal(h.ui.capabilities.value.paste.values.disabled, false)
    assert.equal(await h.ui.runClipboardCommand('sheet.command.optional-paste', { type: 'SPECIAL_PASTE_VALUE' }), undefined)
    snapshotEqual(h.current(), before); assert.deepEqual(h.history(), depth); assert.equal(h.ui.pasteOptions.value.mode, 'columnWidths')
    assert.equal(h.calls.changed.length, 1); assert.equal(h.calls.notices.at(-1).type, 'error')
  }
})

test('standalone optional paste keeps the original single-cell target when compact visible rows expand its result', async t => {
  const source = model()
  for (let row = 2; row <= 10; row++) source.sheets[0].cells[row + ':0'] = sdk.createCell(row, 0, 'visible')
  source.sheets[0].cells['5:0'] = sdk.createCell(5, 0, 'hidden by filter')
  source.sheets[0].autoFilter = { range: range(0, 0, 10, 4), columns: { 0: { kind: 'condition', operator: 'doesNotEqual', value: 'hidden by filter' } }, filteredRows: [5] }
  const h = host(t, { standalone: true, model: source }); h.select(range(0, 0, 1, 0))
  await h.ui.runClipboardCommand('sheet.command.copy'); h.select(range(4, 4)); const pasted = await h.ui.runClipboardCommand('sheet.command.paste')
  assert.equal(pasted?.accepted, true, JSON.stringify(h.calls.notices))
  assert.equal(h.cell(4, 4).value, 'rich'); assert.equal(h.cell(5, 4), undefined); assert.equal(h.cell(6, 4).value, 5)
  assert.deepEqual(h.ui.pasteOptions.value.range, range(6, 4))
  const result = await h.ui.runClipboardCommand('sheet.command.optional-paste', { mode: 'values' })
  assert.equal(result.accepted, true); assert.equal(h.cell(4, 4).value, 'rich'); assert.equal(h.cell(6, 4).value, 5)
  assert.equal(h.cell(7, 4), undefined); assert.equal(h.cell(8, 4), undefined)
})

test('standalone native paste cannot take focus after the user selects a new range before Vue flush', async t => {
  const h = host(t, { standalone: true }), event = clipboardEvent(); h.ui.handleCopy(event); h.select(range(4, 4))
  h.ui.handlePaste(clipboardEvent(Object.fromEntries(event.data))); h.select(range(8, 7)); await nextTick()
  await vi.waitFor(() => assert.ok(h.cell(4, 4)))
  assert.equal(h.cell(4, 4).value, 'rich'); assert.deepEqual(h.selected.value, range(8, 7)); assert.equal(h.calls.focused.length, 0)
})

test('standalone preparation failure retains its source and clipboard without publishing a candidate', async t => {
  const h = host(t, { standalone: true, prepareView: () => { throw new Error('candidate rejected') } })
  await h.ui.runClipboardCommand('sheet.command.cut'); h.select(range(4, 4)); const before = copy(h.view.value)
  assert.equal(await h.ui.runClipboardCommand('sheet.command.paste'), undefined); snapshotEqual(h.view.value, before)
  assert.equal(h.calls.changed.length, 0); assert.equal(h.calls.applied.length, 0); assert.ok(h.ui.copyRange.value)
})

test('production and standalone optional paste restore a moved table while a chart data source cut preserves its drawing host', async t => {
  for (const standalone of [false, true]) {
    const source = model(), sheetId = source.sheets[0].id, targetSheetId = source.sheets[1].id, originalRange = range(0, 0, 1, 1)
    source.tables = [{ id: 'table-ui', name: 'SourceTable', sheetId, range: originalRange,
      columns: [{ id: 'column-a', name: 'A' }, { id: 'column-b', name: 'B' }], showHeaderRow: true, showTotalsRow: false, styleName: 'TableStyleMedium2' }]
    source.charts = [{ id: 'chart-ui', sheetId, type: 'bar', source: { range: originalRange, orientation: 'columns' },
      position: { x: 300, y: 200 }, size: { width: 400, height: 250 }, title: 'Reference',
      legend: { visible: true, position: 'bottom' }, categoryField: 0, valueFields: [1],
      xAxis: { scaleType: 'linear' }, yAxis: { scaleType: 'linear' }, revision: 0 }]
    const h = host(t, { standalone, model: source }), initial = copy(h.current()); h.select(originalRange)
    await h.ui.runClipboardCommand('sheet.command.cut'); h.select(range(4, 4), targetSheetId); await h.ui.runClipboardCommand('sheet.command.paste')
    assert.equal(h.current().tables[0].sheetId, targetSheetId); snapshotEqual(h.current().tables[0].range, range(4, 4, 5, 5))
    snapshotEqual(h.current().charts[0].source.range, range(4, 4, 5, 5)); assert.equal(h.current().charts[0].source.sheetId, targetSheetId)
    assert.equal(h.current().charts[0].sheetId, sheetId); snapshotEqual(h.current().charts[0].position, initial.charts[0].position)
    const result = await h.ui.runClipboardCommand('sheet.command.optional-paste', { type: 'SPECIAL_PASTE_VALUE' })
    assert.equal(result.accepted, true); assert.deepEqual(copy(h.current().tables), initial.tables); assert.deepEqual(copy(h.current().charts), initial.charts)
    assert.equal(h.cell(0, 0).value, 'rich'); assert.equal(h.cell(4, 4, 1).value, 'rich')
    if (standalone) assert.equal(h.context.studio(), undefined)
    else assert.equal(h.history().undo, 1)
  }
})

test('standalone in-place changes invalidate an async read through its captured view signature', async t => {
  const pending = deferred(), h = host(t, { standalone: true, read: () => pending.promise }); h.select(range(4, 4))
  const task = h.ui.runClipboardCommand('sheet.command.paste'); h.view.value.sheets[0].cells.J12 = { value: 'new local edit' }
  const before = copy(h.view.value); pending.resolve({ text: 'late' })
  assert.equal((await task).reason, 'stale-target'); snapshotEqual(h.view.value, before); assert.equal(h.calls.changed.length, 0)
})

test('fixed textContent and htmlContent aliases reach production and standalone paste without system reads', async t => {
  for (const standalone of [false, true]) {
    const h = host(t, { standalone }); h.select(range(4, 4))
    let result = await h.ui.runClipboardCommand('sheet.command.paste-by-short-key', { textContent: '7\t8' })
    assert.equal(result.accepted, true); assert.equal(h.cell(4, 4).value, 7); assert.equal(h.cell(4, 5).value, 8)
    h.select(range(8, 4))
    const html = '<table><tr><td style="font-weight:bold;background-color:#ffeeaa">Styled</td></tr></table>'
    result = await h.ui.runClipboardCommand('sheet.command.paste', { htmlContent: html, html, textContent: 'Styled', text: 'Styled' })
    assert.equal(result.accepted, true); assert.equal(h.cell(8, 4).value, 'Styled'); assert.equal(h.cell(8, 4).style.font.bold, true)
    assert.equal(h.cell(8, 4).style.fill, '#ffeeaa'); assert.equal(h.calls.reads, 0)
    if (!standalone) {
      const command = h.calls.commands.findLast(entry => entry.id === 'sheet.command.paste')
      assert.equal(command.params.html, html); assert.equal(command.params.text, 'Styled')
    }
  }
})

test('conflicting or invalid content aliases retain model, selection, clipboard state and history before reading', async t => {
  for (const standalone of [false, true]) {
    const h = host(t, { standalone }); await h.ui.runClipboardCommand('sheet.command.copy')
    h.select(range(4, 4)); await h.ui.runClipboardCommand('sheet.command.paste'); await nextTick()
    const before = copy(h.current()), selection = copy(h.selected.value), depth = h.history(), options = copy(h.ui.pasteOptions.value)
    const reads = h.calls.reads, notices = h.calls.notices.length, published = h.calls.changed.length
    const invalid = [{ text: '', textContent: 'other' }, { text: 'x', textContent: ' x' },
      { html: '<b>x</b>', htmlContent: '<i>x</i>' }, { textContent: 7 }, { htmlContent: null }]
    for (const params of invalid) assert.equal(await h.ui.runClipboardCommand('sheet.command.paste', params), undefined)
    snapshotEqual(h.current(), before); assert.deepEqual(h.selected.value, selection); assert.deepEqual(h.history(), depth)
    assert.deepEqual(h.ui.pasteOptions.value, options); assert.equal(h.calls.changed.length, published)
    assert.equal(h.calls.reads, reads); assert.equal(h.calls.notices.length, notices + invalid.length)
    assert.ok(h.calls.notices.slice(notices).every(notice => notice.type === 'error'))
  }
})

test('explicit empty content aliases never read or paste an older cached copy', async t => {
  for (const standalone of [false, true]) for (const params of [{ textContent: '' }, { htmlContent: '' }, { text: '', textContent: '', htmlContent: '' }]) {
    const h = host(t, { standalone }); await h.ui.runClipboardCommand('sheet.command.copy'); h.select(range(4, 4))
    const before = copy(h.current()), mark = copy(h.ui.copyRange.value)
    const result = await h.ui.runClipboardCommand('sheet.command.paste', params)
    assert.equal(result.accepted, false); assert.equal(result.reason, 'empty-clipboard'); assert.equal(h.calls.reads, 0)
    snapshotEqual(h.current(), before); assert.deepEqual(h.ui.copyRange.value, mark); assert.equal(h.calls.changed.length, 0)
    assert.equal(h.history().undo, 0)
  }
})

test('hidePasteOptions only changes presentation and toggling it retains recent content, selection and history', async t => {
  for (const standalone of [false, true]) {
    const h = host(t, { standalone, hidePasteOptions: true }), copied = await h.ui.runClipboardCommand('sheet.command.copy')
    h.select(range(4, 4)); assert.equal((await h.ui.runClipboardCommand('sheet.command.paste', { clipboardId: copied.clipboard.id })).accepted, true)
    await nextTick()
    const before = copy(h.current()), selected = copy(h.selected.value), depth = h.history(), published = h.calls.changed.length
    assert.equal(h.ui.pasteOptions.value, undefined); assert.ok(h.ui.pasteOptionsCapabilities.value)
    h.hidePasteOptions.value = false
    assert.deepEqual(h.ui.pasteOptions.value, { range: range(4, 4, 4, 5), mode: 'all', clipboardId: copied.clipboard.id })
    h.hidePasteOptions.value = true; assert.equal(h.ui.pasteOptions.value, undefined)
    snapshotEqual(h.current(), before); assert.deepEqual(h.selected.value, selected); assert.deepEqual(h.history(), depth)
    assert.equal(h.calls.changed.length, published); assert.equal(h.calls.reads, 0)
  }
})

test('hidden recent paste remains callable and later shows its replacement mode without creating a second production history entry', async t => {
  for (const standalone of [false, true]) {
    const original = model(); original.sheets[0].cells['4:4'] = sdk.createCell(4, 4, 'old'); original.sheets[0].cells['4:4'].style.font.bold = true
    original.sheets[0].cells['4:4'].authoredStyle.font = { bold: true }
    const h = host(t, { standalone, hidePasteOptions: true, model: original }), copied = await h.ui.runClipboardCommand('sheet.command.copy')
    h.select(range(4, 4)); await h.ui.runClipboardCommand('sheet.command.paste', { clipboardId: copied.clipboard.id })
    assert.equal(h.cell(4, 4).style.font.bold, false); assert.equal(h.ui.pasteOptions.value, undefined)
    const result = await h.ui.runClipboardCommand('sheet.command.optional-paste', { type: 'SPECIAL_PASTE_VALUE' })
    assert.equal(result.accepted, true); assert.equal(h.cell(4, 4).style.font.bold, true); assert.equal(h.cell(4, 5).formula, null)
    assert.equal(h.ui.pasteOptions.value, undefined); assert.equal(h.calls.reads, 0)
    h.hidePasteOptions.value = false; assert.equal(h.ui.pasteOptions.value.mode, 'values')
    assert.equal(h.calls.changed.length, 2); assert.equal(h.history().undo, standalone ? 0 : 1)
  }
})

test('UI operation permissions distinguish style from values and also guard native and explicit command writes', async t => {
  for (const standalone of [false, true]) {
    const h = host(t, { standalone, readerAvailable: false }), copied = await h.ui.runClipboardCommand('sheet.command.copy')
    h.permission.value = request => request.point !== 'setCellStyle'; h.select(range(4, 4))
    assert.equal(h.ui.capabilities.value.paste.all.disabled, true); assert.equal(h.ui.capabilities.value.paste.values.disabled, false)
    assert.equal(h.ui.capabilities.value.paste.formats.disabled, true); assert.equal(h.ui.capabilities.value.paste.columnWidths.disabled, false)
    const before = copy(h.current()); h.ui.handlePaste(clipboardEvent({ 'text/plain': copied.plain, 'text/html': copied.html }))
    await nextTick(); await new Promise(resolve => setImmediate(resolve))
    snapshotEqual(h.current(), before); assert.equal(h.calls.changed.length, 0); assert.equal(h.calls.notices.at(-1).type, 'error')
    const result = await h.ui.runClipboardCommand('sheet.command.paste-values', { clipboardId: copied.clipboard.id })
    assert.equal(result.accepted, true); assert.equal(h.cell(4, 4).value, 'rich'); assert.equal(h.cell(4, 5).formula, null)
    assert.equal(h.calls.reads, 0)
  }
})

test('copy permission and edit permission are separately enforced without erasing the cached ordinary copy', async t => {
  for (const standalone of [false, true]) {
    const h = host(t, { standalone, permission: request => request.point !== 'copy' })
    assert.equal(h.ui.capabilities.value.copy.disabled, true); assert.equal(h.ui.capabilities.value.cut.disabled, true)
    const before = copy(h.current()); assert.equal(await h.ui.runClipboardCommand('sheet.command.copy'), undefined)
    assert.equal(h.calls.written.length, 0); assert.equal(h.ui.copyRange.value, undefined)
    h.permission.value = request => request.point !== 'edit'
    assert.equal(h.ui.capabilities.value.copy.disabled, false); assert.equal(h.ui.capabilities.value.cut.disabled, true)
    const copied = await h.ui.runClipboardCommand('sheet.command.copy'); assert.equal(copied.accepted, true)
    h.ui.handleCopy(clipboardEvent(), true)
    snapshotEqual(h.current(), before); assert.deepEqual(h.ui.copyRange.value, range(0, 0, 0, 1)); assert.equal(h.history().undo, 0)
    if (!standalone) assert.equal(h.owner.value.sheetClipboard.clipboard.copyType, 'copy')
  }
})

test('replacing optional widths must retain permission to restore the old widths even when the new mode writes only values', async t => {
  for (const standalone of [false, true]) {
    const h = host(t, { standalone, permission: () => true }), copied = await h.ui.runClipboardCommand('sheet.command.copy')
    h.select(range(4, 4)); await h.ui.runClipboardCommand('sheet.command.paste', { clipboardId: copied.clipboard.id })
    await h.ui.runClipboardCommand('sheet.command.optional-paste', { mode: 'columnWidths' })
    h.permission.value = request => request.point !== 'setColumnWidth'
    const before = copy(h.current()), options = copy(h.ui.pasteOptions.value), depth = h.history(), published = h.calls.changed.length
    assert.equal(h.ui.pasteOptionsCapabilities.value.paste.values.disabled, true)
    assert.match(h.ui.pasteOptionsCapabilities.value.paste.values.reason, /列宽/)
    assert.equal(h.ui.capabilities.value.paste.values.disabled, false)
    assert.equal(await h.ui.runClipboardCommand('sheet.command.optional-paste', { mode: 'values' }), undefined)
    snapshotEqual(h.current(), before); assert.deepEqual(h.ui.pasteOptions.value, options); assert.deepEqual(h.history(), depth)
    assert.equal(h.calls.changed.length, published); assert.equal(h.calls.notices.at(-1).type, 'error')
  }
})

test('an explicitly unavailable reader uses cached content without reading and explicit plugin context does not change content history', async t => {
  for (const standalone of [false, true]) {
    const h = host(t, { standalone, readerAvailable: false })
    assert.equal(h.ui.capabilities.value.source.systemClipboardAvailable, false); assert.equal(h.ui.capabilities.value.paste.all.disabled, true)
    await h.ui.runClipboardCommand('sheet.command.copy'); h.select(range(4, 4))
    assert.equal(h.ui.capabilities.value.paste.all.disabled, false)
    assert.equal((await h.ui.runClipboardCommand('sheet.command.paste')).accepted, true); assert.equal(h.calls.reads, 0)
    const before = copy(h.current()), depth = h.history(), published = h.calls.changed.length
    h.exclusiveRange.value = true; assert.equal(h.ui.capabilities.value.pasteSpecial.hidden, true)
    assert.equal(h.ui.capabilities.value.copy.hidden, false); assert.equal(h.ui.capabilities.value.paste.all.hidden, false)
    h.shapeTextEditing.value = true; assert.equal(h.ui.capabilities.value.ribbonPaste.hidden, true)
    assert.equal(await h.ui.runClipboardCommand('sheet.command.copy'), undefined)
    snapshotEqual(h.current(), before); assert.deepEqual(h.history(), depth); assert.equal(h.calls.changed.length, published)
  }
})

test('formula paste writes ordinary values and sparse blanks while copy-formulas and cut retain history, target formatting and translated references', async t => {
  for (const standalone of [false, true]) for (const command of ['sheet.command.copy', 'sheet.command.copy-formula-only', 'sheet.command.cut']) {
    const original = formatsModel(), sheet = original.sheets[0]
    sheet.cells['0:0'] = copy(model().sheets[0].cells['0:0']); sheet.cells['0:2'] = { ...sdk.createCell(0, 2, 8), dataType: 'number', cachedDataType: null }
    sheet.cells['4:5'] = { ...sdk.createCell(4, 5, 4), formula: '=2+2', dataType: 'formula', cachedDataType: 'number' }
    sheet.cells['4:6'] = sdk.createCell(4, 6, 'old number'); sheet.cells['4:7'] = sdk.createCell(4, 7, 'old blank')
    const h = host(t, { standalone, model: original, permission: request => request.point !== 'setCellStyle' })
    const initial = copy(h.current()), target = copy(h.cell(4, 4)), values = [], dimensions = []
    h.owner.value?.events.addEvent('SheetValueChanged', event => values.push(copy(event)))
    h.owner.value?.events.addEvent('SheetDimensionsChanged', event => dimensions.push(copy(event)))
    h.select(range(0, 0, 0, 4)); const copied = await h.ui.runClipboardCommand(command); h.select(range(4, 4))
    assert.equal(h.ui.capabilities.value.paste.formulas.disabled, false)
    const result = await h.ui.runClipboardCommand(command === 'sheet.command.copy-formula-only' ? 'sheet.command.paste' : 'sheet.command.paste-formula',
      { clipboardId: copied.clipboard.id })
    assert.equal(result.accepted, true); assert.equal(result.changed, true)
    assert.equal(h.cell(4, 4).value, command === 'sheet.command.copy-formula-only' ? null : 'rich')
    assert.equal(h.cell(4, 4).formula, null); assert.equal(h.cell(4, 4).richText, undefined)
    snapshotEqual(h.cell(4, 4).style, target.style); assert.equal(h.cell(4, 4).hyperlink, target.hyperlink)
    assert.equal(h.cell(4, 5).formula, command === 'sheet.command.cut' ? '=A2+$A$2' : '=E6+$A$2'); assert.equal(h.cell(4, 5).value, null); assert.equal(h.cell(4, 5).cachedDataType, null)
    assert.equal(h.cell(4, 6).value, command === 'sheet.command.copy-formula-only' ? null : 8)
    assert.equal(h.cell(4, 7).value, null); assert.equal(h.cell(4, 8), undefined)
    for (const key of ['0:0', '0:1', '0:2', '1:0']) snapshotEqual(h.current().sheets[0].cells[key], initial.sheets[0].cells[key])
    assert.equal(h.ui.pasteOptions.value.mode, 'formulas'); assert.equal(h.history().undo, standalone ? 0 : 1)
    if (!standalone) assert.deepEqual(values.map(event => event.ranges.map(domainRange)), [[range(4, 4, 4, 7)]])
    assert.deepEqual(dimensions, [])
    const pasted = copy(h.current()), repeated = await h.ui.runClipboardCommand('sheet.command.optional-paste', { type: 'SPECIAL_PASTE_FORMULA' })
    assert.equal(repeated.accepted, true); assert.equal(repeated.changed, false)
    snapshotEqual(h.current(), pasted); assert.equal(h.calls.changed.length, 1); assert.equal(values.length, standalone ? 0 : 1)
    await nextTick(); assert.deepEqual(h.calls.focused.at(-1), range(4, 4, 4, 8))
    if (standalone) continue
    const api = sdk.FOffice.newAPI(h.owner.value), book = api.getActiveWorkbook()
    book.undo(); snapshotEqual(h.current().sheets[0].cells, initial.sheets[0].cells)
    book.redo(); snapshotEqual(h.current().sheets[0].cells, pasted.sheets[0].cells)
    const reopened = api.createWorkbook({ ...book.save(), id: 'clipboard-formulas-reopened-' + command })
    assert.deepEqual(h.owner.value.getWorkbookModel(reopened.getId()).sheets[0].cells, pasted.sheets[0].cells)
  }
  for (const standalone of [false, true]) {
    const h = host(t, { standalone, permission: request => request.point !== 'setCellValue' }), values = []
    h.owner.value?.events.addEvent('SheetValueChanged', event => values.push(copy(event)))
    const copied = await h.ui.runClipboardCommand('sheet.command.copy'); h.select(range(4, 4)); const before = copy(h.current())
    const rejected = await h.ui.runClipboardCommand('sheet.command.paste-formula', { clipboardId: copied.clipboard.id })
    assert.equal(rejected?.accepted ?? false, false); snapshotEqual(h.current(), before)
    assert.deepEqual(values, []); assert.equal(h.calls.changed.length, 0); assert.equal(h.history().undo, 0)
    assert.equal(h.ui.pasteOptions.value, undefined)
  }
})

test('column width paste skips hidden and zero-width columns without value validation and preserves a rejected recent replacement', async t => {
  for (const standalone of [false, true]) {
    const original = model(), source = original.sheets[0], target = original.sheets[1]
    source.columnWidths = { 0: 123, 1: 156, 2: 180, 3: 200, 4: 0, 5: 250 }
    target.columnWidths = { 4: 190, 5: 200, 6: 210, 7: 220, 8: 230, 9: 0 }
    target.hiddenColumns = [5]; target.columnHiddenSpans = [{ start: 6, end: 6, value: true }]
    target.outline = { summaryAbove: false, summaryLeft: false, groups: [{ id: 'collapsed-column', axis: 'column', start: 7, end: 7, collapsed: true }] }
    target.cells['4:4'] = { ...sdk.createCell(4, 4, 'target content'), dataType: 'text', cachedDataType: null }
    target.dataValidations = [{ id: 'reject-values', type: 'custom', formula1: '=FALSE()', allowBlank: false,
      showErrorMessage: true, errorStyle: 'stop', error: 'Value edits are blocked', ranges: [range(4, 4, 4, 9)] }]
    const h = host(t, { standalone, model: original, permission: request => !['setCellValue', 'setCellStyle'].includes(request.point) })
    const before = copy(h.current().sheets[1]), values = [], dimensions = []
    h.owner.value?.events.addEvent('SheetValueChanged', event => values.push(copy(event)))
    h.owner.value?.events.addEvent('SheetDimensionsChanged', event => dimensions.push(copy(event)))
    h.select(range(0, 0, 0, 5)); const copied = await h.ui.runClipboardCommand('sheet.command.copy')
    h.select(range(4, 4), target.id); assert.equal(h.ui.capabilities.value.paste.columnWidths.disabled, false)
    const result = await h.ui.runClipboardCommand('sheet.command.paste-column-widths', { clipboardId: copied.clipboard.id })
    assert.equal(result.accepted, true); assert.equal(result.changed, true); assert.deepEqual(result.issues, [])
    const pasted = copy(h.current().sheets[1])
    assert.deepEqual([4, 5, 6, 7, 8, 9].map(column => sdk.sheetColumnWidth(pasted, column)), [123, 200, 210, 220, 230, 0])
    assert.deepEqual(pasted.cells, before.cells); assert.deepEqual(pasted.dataValidations, before.dataValidations)
    assert.deepEqual(pasted.hiddenColumns, before.hiddenColumns); assert.deepEqual(pasted.columnHiddenSpans, before.columnHiddenSpans)
    assert.deepEqual(pasted.outline, before.outline); assert.deepEqual(values, [])
    if (!standalone) {
      assert.equal(dimensions.length, 1); assert.equal(dimensions[0].axis, 'column'); assert.equal(dimensions[0].automatic, false)
      assert.equal(dimensions[0].sheetId, target.id); assert.deepEqual(dimensions[0].ranges.map(domainRange), [range(0, 4, 39, 4)])
    }
    const repeated = await h.ui.runClipboardCommand('sheet.command.optional-paste', { type: 'SPECIAL_PASTE_COL_WIDTH' })
    assert.equal(repeated.accepted, true); assert.equal(repeated.changed, false); assert.equal(h.calls.changed.length, 1)
    h.permission.value = request => request.point !== 'setCellStyle'
    const current = copy(h.current()), depth = h.history(), options = copy(h.ui.pasteOptions.value)
    const rejected = await h.ui.runClipboardCommand('sheet.command.optional-paste', { type: 'SPECIAL_PASTE_FORMULA' })
    assert.equal(rejected.accepted, false); assert.equal(rejected.reason, 'validation')
    snapshotEqual(h.current(), current); assert.deepEqual(h.history(), depth); assert.deepEqual(h.ui.pasteOptions.value, options)
    assert.equal(h.calls.changed.length, 1); assert.deepEqual(values, []); assert.equal(dimensions.length, standalone ? 0 : 1)
    if (standalone) continue
    const api = sdk.FOffice.newAPI(h.owner.value), book = api.getActiveWorkbook()
    book.undo(); snapshotEqual(h.current().sheets[1], before)
    book.redo(); snapshotEqual(h.current().sheets[1], pasted)
    const reopened = api.createWorkbook({ ...book.save(), id: 'clipboard-hidden-widths-reopened' })
    assert.deepEqual(h.owner.value.getWorkbookModel(reopened.getId()).sheets[1], pasted)
  }
})

test('uniform whole-text runs use ordinary external parsing and target value fonts while forced strings and rich extensions keep their content', () => {
  const target = formatsModel().sheets[0].cells['4:4'], position = { row: 4, col: 4 }
  const options = { rowDelta: 4, columnDelta: 4, date1904: false, region: 'en-US' }
  for (const font of [{ font: { family: 'Arial', size: 24, bold: false, color: '#123456' } },
    { fontFamily: 'Arial', fontSize: 24, bold: false, color: '#123456' },
    ...[1, 2, 3].map(va => ({ font: { family: 'Arial', size: 24, bold: false, color: '#123456', va } }))]) {
    const source = sdk.createCell(0, 0, '00123'); source.richText = [{ id: 'uniform', text: '00123', ...font }]
    source.style.fill = '#ffeeaa'; source.authoredStyle = copy(source.style); const before = copy(source)
    const internal = clipboardCells.createSheetClipboardPastedCell(source, target, position, 'values', options)
    assert.equal(internal.value, '00123'); assert.equal(internal.richText, undefined); assert.deepEqual(internal.style, target.style)
    for (const mode of ['all', 'values']) {
      const pasted = clipboardCells.createSheetClipboardPastedCell(source, target, position, mode, { ...options, externalFormat: 'html' })
      assert.equal(pasted.value, 123); assert.equal(pasted.dataType, 'number'); assert.equal(pasted.formula, null); assert.equal(pasted.richText, undefined)
      if (mode === 'values') { assert.deepEqual(pasted.style, target.style); assert.equal(pasted.hyperlink, target.hyperlink); continue }
      assert.equal(pasted.style.font.family, 'Arial'); assert.equal(pasted.style.font.size, 24); assert.equal(pasted.style.font.bold, false)
      assert.equal(pasted.style.font.color, '#123456'); assert.equal(pasted.style.fill, source.style.fill)
      assert.equal(pasted.authoredStyle.font.family, 'Arial'); assert.equal(pasted.authoredStyle.font.size, 24)
      if (font.font?.va) assert.equal(pasted.style.font.script, { 1: 'baseline', 2: 'subscript', 3: 'superscript' }[font.font.va])
    }
    const textTarget = copy(target); textTarget.style.numberFormat = '@'; textTarget.authoredStyle.numberFormat = '@'
    const text = clipboardCells.createSheetClipboardPastedCell(source, textTarget, position, 'values', { ...options, externalFormat: 'html' })
    assert.equal(text.value, '00123'); assert.deepEqual(text.style, textTarget.style); assert.equal(text.richText, undefined)
    for (const type of ['force_string', 'force-string', 'forcestring']) for (const literal of ['00123', '=1+1']) {
      const forced = { ...copy(source), value: literal, dataType: type, richText: [{ id: 'uniform', text: literal, ...font }] }
      for (const mode of ['all', 'values']) {
        const pasted = clipboardCells.createSheetClipboardPastedCell(forced, target, position, mode, { ...options, externalFormat: 'html' })
        assert.equal(pasted.value, literal); assert.equal(pasted.dataType, type); assert.equal(pasted.formula, null)
      }
    }
    assert.deepEqual(source, before)
  }
  for (const runs of [
    [{ text: '00', font: { family: 'Arial', size: 24 } }, { text: '123', font: { family: 'Times New Roman', size: 18 } }],
    [{ text: '00123', font: { family: 'Arial', size: 24, language: 'ja-JP' } }],
    [{ text: '00123', font: { family: 'Arial', size: 24 }, vendor: { keep: 1 } }],
    [{ text: '00123', font: { family: 'Arial', size: 24 }, hyperlink: 'https://source.test/run' }],
    [{ text: '00\n123', font: { family: 'Arial', size: 24 } }],
  ]) {
    const source = { ...sdk.createCell(0, 0, runs.map(run => run.text).join('')), richText: runs }
    const pasted = clipboardCells.createSheetClipboardPastedCell(source, target, position, 'values', { ...options, externalFormat: 'html' })
    assert.equal(pasted.value, source.value); assert.deepEqual(pasted.richText, runs); assert.deepEqual(pasted.style, target.style)
  }
  const source = sdk.createCell(0, 0, '00123'); source.richText = [{ text: '00123', font: { family: 'Arial', size: 24 } }]
  source.image = { id: 'uniform-image', resource: imageSource.sheetImageResourceFromDataUrl(sheetImagePng, 'uniform.png', 'uniform-resource') }
  source.metadata = { publicBody: sdk.sheetCellImageToPublicBody(source), sheetImagePublicDrawingId: source.image.id }
  const image = clipboardCells.createSheetClipboardPastedCell(source, target, position, 'values', { ...options, externalFormat: 'html' })
  assert.equal(image.value, '00123'); assert.deepEqual(image.richText, source.richText); assert.notEqual(image.image.id, source.image.id)
  assert.notEqual(image.metadata.publicBody.id, source.metadata.publicBody.id)
  assert.equal(image.metadata.sheetImagePublicDrawingId, image.image.id)
  assert.deepEqual(image.metadata.publicBody.drawingsOrder, [image.image.id])
  assert.equal(image.metadata.publicBody.drawings[image.image.id].source, source.image.resource.source)
  assert.equal(image.metadata.publicBody.body.customBlocks[0].blockId, image.image.id)
  delete source.image; delete source.metadata.sheetImagePublicDrawingId
  const body = clipboardCells.createSheetClipboardPastedCell(source, target, position, 'values', { ...options, externalFormat: 'html' })
  assert.equal(body.value, '00123'); assert.deepEqual(body.richText, source.richText)
})

test('uniform-run values preserve target fonts and formula cleanup through recent history, undo, redo and internal reopen', async t => {
  for (const standalone of [false, true]) for (const formulaTarget of [false, true]) {
    const original = formatsModel(), source = original.sheets[0].cells['0:0']
    source.richText = [{ id: 'source-uniform', text: 'source', font: { family: 'Arial', size: 24, bold: false } }]
    if (formulaTarget) Object.assign(original.sheets[0].cells['4:4'], { value: 91, formula: '=90+1', dataType: 'formula', cachedDataType: 'number', display: '91' })
    const h = host(t, { standalone, model: original, permission: request => request.point !== 'setCellStyle' }), before = copy(h.cell(4, 4)), values = []
    h.owner.value?.events.addEvent('SheetValueChanged', event => values.push(copy(event)))
    h.select(range(0, 0)); const copied = await h.ui.runClipboardCommand('sheet.command.copy'); h.select(range(4, 4))
    assert.equal((await h.ui.runClipboardCommand('sheet.command.paste-values', { clipboardId: copied.clipboard.id })).accepted, true)
    assert.equal(h.cell(4, 4).value, 'source'); assert.equal(h.cell(4, 4).formula, null); assert.equal(h.cell(4, 4).richText, undefined)
    snapshotEqual(h.cell(4, 4).style, before.style); assert.equal(h.cell(4, 4).hyperlink, before.hyperlink)
    assert.deepEqual(richFonts.sheetCellFontValues(h.view.value.sheets[0].cells.E5, 'family'), ['Courier New'])
    assert.deepEqual(richFonts.sheetCellFontValues(h.view.value.sheets[0].cells.E5, 'size'), [16])
    h.permission.value = undefined
    assert.equal((await h.ui.runClipboardCommand('sheet.command.optional-paste', { mode: 'all' })).accepted, true)
    snapshotEqual(h.cell(4, 4).richText, source.richText)
    assert.equal((await h.ui.runClipboardCommand('sheet.command.optional-paste', { mode: 'values' })).accepted, true)
    const pasted = copy(h.cell(4, 4)), repeated = await h.ui.runClipboardCommand('sheet.command.optional-paste', { mode: 'values' })
    assert.equal(repeated.accepted, true); assert.equal(repeated.changed, false); assert.equal(pasted.richText, undefined)
    assert.deepEqual(pasted.style, before.style); assert.equal(h.calls.changed.length, 3); assert.equal(h.history().undo, standalone ? 0 : 1)
    snapshotEqual(h.cell(0, 0).richText, source.richText); assert.equal(h.ui.pasteOptions.value.mode, 'values')
    if (!standalone) assert.deepEqual(values.map(event => event.ranges.map(domainRange)), [[range(4, 4)], [range(4, 4)], [range(4, 4)]])
    await nextTick(); assert.deepEqual(h.calls.focused.at(-1), range(4, 4))
    if (standalone) continue
    const api = sdk.FOffice.newAPI(h.owner.value), book = api.getActiveWorkbook()
    book.undo(); snapshotEqual(h.cell(4, 4), before); book.redo(); snapshotEqual(h.cell(4, 4), pasted)
    const reopened = api.createWorkbook({ ...book.save(), id: 'clipboard-uniform-run-reopened' })
    assert.deepEqual(h.owner.value.getWorkbookModel(reopened.getId()).sheets[0].cells['4:4'], pasted)
  }
})

test('optional paste is bound to the displayed clipboard and the original target sheet', async t => {
  for (const standalone of [false, true]) {
    const h = host(t, { standalone })
    const copied = await h.ui.runClipboardCommand('sheet.command.copy')
    h.select(range(4, 4))
    await h.ui.runClipboardCommand('sheet.command.paste', { clipboardId: copied.clipboard.id })
    const menu = h.ui.pasteOptions.value
    assert.equal(menu.clipboardId, copied.clipboard.id)
    h.select(range(0, 0), h.current().sheets[1].id)
    assert.equal(h.ui.pasteOptions.value, undefined)
    assert.equal(h.ui.pasteOptionsCapabilities.value, undefined)
    const depth = h.history(), before = copy(h.current())
    const result = await h.ui.runClipboardCommand('sheet.command.optional-paste', { mode: 'values', clipboardId: menu.clipboardId })
    assert.equal(result.reason, 'stale-paste')
    snapshotEqual(h.current(), before); assert.deepEqual(h.history(), depth)
  }
})

test('a consumed values shortcut cannot change the next ordinary paste', async t => {
  for (const cancel of [
    () => clipboardWindow.dispatchEvent(new clipboardWindow.KeyboardEvent('keyup', { key: 'v' })),
    () => clipboardWindow.dispatchEvent(new clipboardWindow.Event('blur')),
    h => { h.active.value = false; h.active.value = true },
    h => h.ui.handlePaste({ ...clipboardEvent(), defaultPrevented: true }),
  ]) {
    const h = host(t), event = clipboardEvent()
    h.ui.handleCopy(event)
    h.select(range(4, 4))
    h.ui.handleClipboardKeydown(keyEvent('v', { shiftKey: true, view: clipboardWindow }))
    cancel(h)
    h.ui.handlePaste(clipboardEvent(Object.fromEntries(event.data)))
    await nextTick()
    assert.equal(h.cell(4, 4).style.fill, '#ffeeaa')
    assert.equal(h.cell(4, 5).formula, '=E6+$A$2')
    assert.deepEqual(h.history(), { undo: 1, redo: 0 })
  }
})

test('returning to a previous clipboard host does not revive a pending system read', async t => {
  for (const standalone of [false, true]) {
    for (const change of [h => { h.active.value = false; h.active.value = true }, h => {
      const original = h.sheetId.value
      h.sheetId.value = h.original.sheets[1].id
      h.sheetId.value = original
    }, h => {
      const original = h.currentUserId.value
      h.currentUserId.value = 'different-user'
      h.currentUserId.value = original
    }]) {
      const read = deferred(), h = host(t, { standalone, read: () => read.promise })
      const before = copy(h.current()), task = h.ui.runClipboardCommand('sheet.command.paste')
      change(h)
      read.resolve({ text: 'late' })
      assert.equal((await task).reason, 'stale-target')
      snapshotEqual(h.current(), before)
      assert.deepEqual(h.calls.applied, [])
      assert.deepEqual(h.calls.notices, [])
    }
  }
})


test('external HTML links retain exact run coverage through Facade paste and HTML-only copy', async t => {
  const h = host(t), api = sdk.FOffice.newAPI(h.owner.value)
  const html = '<table><tr><td><a href="#A1">甲<br><b>乙</b></a> / <a href="https://example.org/">丙</a></td>'
    + '<td><a href="#C3">A<i>B</i></a></td><td><a href="javascript:void(0)">plain</a><a href="#E5">link</a></td></tr></table>'
  h.select(range(5, 4))
  assert.equal(await api.pasteIntoSheet(html, ''), true)
  const links = cell => cell.richText.map(run => [run.text, run.hyperlink ?? null])
  assert.equal(h.cell(5, 4).hyperlink ?? null, null)
  assert.deepEqual(links(h.cell(5, 4)), [['甲', '#A1'], ['\n', '#A1'], ['乙', '#A1'], [' / ', null], ['丙', 'https://example.org/']])
  assert.equal(h.cell(5, 5).hyperlink, '#C3')
  assert.equal(h.cell(5, 6).hyperlink ?? null, null)
  assert.deepEqual(links(h.cell(5, 6)), [['plain', null], ['link', '#E5']])
  const exported = api.getActiveWorkbook().getActiveSheet().getRange('E6:G6').generateHTML()
  const table = new DOMParser().parseFromString(exported, 'text/html').querySelector('table')
  table.removeAttribute('data-office-clipboard-model')
  assert.equal(table.querySelectorAll('td')[1].querySelectorAll('a').length, 2)
  assert.equal(table.querySelectorAll('a[href^="javascript:"]').length, 0)
  const copy = clipboardContent.parseSheetClipboardHtml(table.outerHTML)
  assert.deepEqual(links(copy.cells['0:0']), links(h.cell(5, 4)))
  assert.equal(copy.cells['0:1'].hyperlink, '#C3')
  assert.deepEqual(links(copy.cells['0:2']), links(h.cell(5, 6)))
})

test('external Excel class borders survive inline overrides and zero rowspans end with the row group', () => {
  const data = clipboardContent.parseSheetClipboardHtml('<style>.xl1 {border:.5pt solid windowtext;background:yellow}</style>'
    + '<table><colgroup><col span="2" style="width:30pt"></colgroup><thead><tr><td class="xl1" rowspan="0" '
    + 'style="border-right:rgb(20, 30, 40) dashed 2px;border-left:none">A</td><td>B</td></tr>'
    + '<tr><td>C</td></tr></thead><tbody><tr><td>D</td></tr></tbody></table>')
  const style = data.cells['0:0'].style
  assert.equal(style.fill, 'yellow')
  assert.deepEqual(style.border.top, { style: 'thin', color: 'windowtext' })
  assert.deepEqual(style.border.bottom, style.border.top)
  assert.deepEqual(style.border.right, { style: 'medium-dashed', color: 'rgb(20, 30, 40)' })
  assert.equal(style.border.left, null)
  assert.deepEqual(data.columnWidths, [40, 40])
  assert.deepEqual(data.merges, [{ startRow: 0, endRow: 1, startCol: 0, endCol: 0 }])
  assert.equal(data.cells['1:1'].value, 'C')
  assert.equal(data.cells['2:0'].value, 'D')
  assert.match(clipboardContent.sheetClipboardContent(data).html, /border-right:2px dashed rgb\(20, 30, 40\)/)
})

test('identical destinations keep distinct range IDs and tooltip text around an embedded image', () => {
  const html = `<table><tr><td><a href="#A1" title="&quot;甲&quot;" data-rangeid="one"><b>🌐</b>一</a>`
    + `<img src="${sheetImagePng}" alt="middle"><a href="#A1" data-rangeid="two" title="乙">B</a></td></tr></table>`
  const snapshot = clipboardContent.parseSheetClipboardHtml(html), cell = snapshot.cells['0:0']
  assert.equal(cell.hyperlink ?? null, null)
  const body = cell.metadata.publicBody.body
  assert.equal(body.dataStream, '🌐一\u0008B\r\n')
  assert.deepEqual(body.customRanges.map(r => [r.startIndex, r.endIndex, r.rangeId, r.properties.tooltip]),
    [[0, 2, 'one', '"甲"'], [4, 4, 'two', '乙']])
  assert.equal(body.textRuns[1].ed, 3)
  assert.equal(cell.richText[0].font.bold, true)
  const table = new DOMParser().parseFromString(clipboardContent.sheetClipboardContent(snapshot).html, 'text/html').querySelector('table')
  table.removeAttribute('data-office-clipboard-model')
  const pasted = clipboardContent.parseSheetClipboardHtml(table.outerHTML).cells['0:0']
  assert.deepEqual(pasted.richText.map(run => [run.text, run.hyperlinkId, run.hyperlinkTooltip]),
    [['🌐', 'one', '"甲"'], ['一', 'one', '"甲"'], ['B', 'two', '乙']])
})

test('two author anchors to the same address remain independently editable even without data-rangeid', () => {
  const data = clipboardContent.parseSheetClipboardHtml('<table><tr><td><a href="#A1">a<b>b</b></a><a href="#A1">c</a></td></tr></table>')
  const cell = data.cells['0:0'], [a, b, c] = cell.richText
  assert.equal(a.hyperlinkId, b.hyperlinkId)
  assert.notEqual(a.hyperlinkId, c.hyperlinkId)
  assert.equal(cell.hyperlink ?? null, null)
})

test('Excel HTML combines table, row, cell and inline border components in order', () => {
  const source = '<style>.f{border-style:solid dashed double dotted;border-width:.5pt 2px 3px}'
    + '.r{border-color:red rgb(0, 1, 2) blue}</style><table class="f" style="text-align:center"><tr class="r">'
    + '<td style="border-left-color:green;border-bottom-style:none">a</td><td>b</td></tr></table>'
  const { cells } = clipboardContent.parseSheetClipboardHtml(source)
  const { border, horizontal: align } = cells['0:0'].style
  assert.equal(align, 'center')
  assert.deepEqual(border.top, { style: 'thin', color: 'red' })
  assert.deepEqual(border.right, { style: 'medium-dashed', color: 'rgb(0, 1, 2)' })
  assert.equal(border.bottom, null)
  assert.deepEqual(border.left, { style: 'dotted', color: 'green' })
  assert.deepEqual(cells['0:1'].style.border.bottom, { style: 'double', color: 'blue' })
  assert.ok(cells['0:1'].authoredStyle?.border?.left == null)
})

test('Excel HTML shared borders honor merged neighbours without dropping a partly covered edge', () => {
  const { cells } = clipboardContent.parseSheetClipboardHtml('<table><tr><td rowspan="2" style="border-right:solid red">a</td>'
    + '<td style="border-bottom:solid red">b</td><td>c</td></tr><tr>'
    + '<td colspan="2" style="border:1px dashed blue">d</td></tr></table>')
  const merged = cells['1:1']
  assert.ok(merged.style.border.left == null)
  assert.ok(merged.authoredStyle?.border?.left == null)
  assert.ok(merged.style.border.top == null)
  assert.deepEqual(cells['1:2'].style.border.top, { style: 'dashed', color: 'blue' })
  assert.deepEqual(cells['1:2'].authoredStyle.border.top, cells['1:2'].style.border.top)
})

test('image-only anchors survive style changes, HTML export and whole-link removal', () => {
  const input = `<table><tr><td><a href="#A2" data-rangeid="photo" title="tip"><img alt="cat" src="${sheetImagePng}"></a></td></tr></table>`
  const snapshot = clipboardContent.parseSheetClipboardHtml(input), cell = snapshot.cells['0:0']
  assert.equal(cell.hyperlink, '#A2')
  const id = cell.image.id
  assert.deepEqual(sheetPictureLinkAt(cell, 'A1', id), { key: 'A1', pictureId: id, target: '#A2', linkId: 'photo', tooltip: 'tip', display: 'cat' })
  assert.equal(sheetPictureLinkAt(cell, 'A1', 'removed'), undefined)
  const table = new DOMParser().parseFromString(clipboardContent.sheetClipboardContent(snapshot).html, 'text/html').querySelector('table')
  assert.equal(table.querySelector('a[data-rangeid="photo"] > img').getAttribute('alt'), 'cat')
  removeSheetCellHyperlink(snapshot, 0, 0)
  assert.equal(sheetPictureLinkAt(snapshot.cells['0:0'], 'A1', id), undefined)
  assert.ok(!clipboardContent.sheetClipboardContent(snapshot).html.includes('<a href='))
})

test('a mixed hyperlink follows each picture sentinel while an unlinked picture splits the surrounding link', () => {
  const img = `<img src="${sheetImagePng}">`
  const snapshot = clipboardContent.parseSheetClipboardHtml(`<table><tr><td><a href="#A1" data-rangeid="x">a${img}b</a>${img}`
    + `<a href="#B1" data-rangeid="y">${img}</a></td></tr></table>`)
  const cell = snapshot.cells['0:0']
  assert.equal(cell.hyperlink ?? null, null)
  cell.richText[0].italic = true
  const saved = sheetCellImageToPublicBody(cell)
  assert.deepEqual(saved.body.customRanges.map(r => [r.rangeId, r.startIndex, r.endIndex]), [['x', 0, 2], ['y', 4, 4]])
  const images = saved.body.customBlocks.map(block => sheetPictureLinkAt(cell, 'A1', block.blockId)?.target)
  assert.deepEqual(images, ['#A1', undefined, '#B1'])
  const html = clipboardContent.sheetClipboardContent(snapshot).html
  const table = new DOMParser().parseFromString(html, 'text/html').querySelector('table')
  assert.deepEqual([...table.querySelectorAll('img')].map(img => img.closest('a')?.getAttribute('href')), images)
})


test('picture span edits one occurrence without replacing neighbouring text, links or body extensions', () => {
  const img = `<img src="${sheetImagePng}">`
  const sheet = clipboardContent.parseSheetClipboardHtml(`<table><tr><td><a href="#A1" data-rangeid="x">🌐${img}b${img}</a></td></tr></table>`)
  const original = sheet.cells['0:0'], body = original.metadata.publicBody.body
  body.customRanges.push({ rangeType: 9, startIndex: 0, endIndex: 4, extra: true })
  const [first, second] = body.customBlocks.map(block => block.blockId)
  const span = { pictureId: first, expectedTarget: '#A1', linkId: 'x' }
  setSheetCellHyperlink({ sheets: [] }, sheet, 0, 0, { span, target: 'https://example.org/', display: 'ignored', tooltip: 'first' })
  const changed = sheet.cells['0:0'], link = sheetPictureLinkAt(changed, 'A1', first)
  assert.equal(changed.value, '🌐b')
  assert.equal(link.target, 'https://example.org/')
  assert.equal(link.tooltip, 'first')
  assert.notEqual(link.linkId, 'x')
  assert.equal(sheetPictureLinkAt(original, 'A1', first).target, '#A1')
  assert.throws(() => removeSheetCellHyperlink(sheet, 0, 0, span), /已更改/)
  assert.equal(sheet.cells['0:0'], changed)
  removeSheetCellHyperlink(sheet, 0, 0, { pictureId: first, expectedTarget: link.target, linkId: link.linkId })
  const result = sheet.cells['0:0']
  assert.equal(sheetPictureLinkAt(result, 'A1', first), undefined)
  assert.equal(sheetPictureLinkAt(result, 'A1', second).target, '#A1')
  assert.ok(result.richText.every(run => run.hyperlink === '#A1'))
  assert.ok(sheetCellImageToPublicBody(result).body.customRanges.some(range => range.extra === true))
})

test('whole-cell fallback becomes explicit sibling links when a single picture is unlinked', () => {
  const img = `<img src="${sheetImagePng}">`
  const sheet = clipboardContent.parseSheetClipboardHtml(`<table><tr><td>A${img}${img}</td></tr></table>`)
  const cell = sheet.cells['0:0'], [a, b] = cell.metadata.publicBody.body.customBlocks.map(block => block.blockId)
  cell.hyperlink = 'https://example.org/'
  cell.metadata.hyperlinkTooltip = 'shared'
  removeSheetCellHyperlink(sheet, 0, 0, { pictureId: b, expectedTarget: cell.hyperlink })
  const next = sheet.cells['0:0']
  assert.equal(next.hyperlink, null)
  assert.equal(next.richText[0].hyperlink, cell.hyperlink)
  assert.equal(sheetPictureLinkAt(next, 'A1', a).tooltip, 'shared')
  assert.equal(sheetPictureLinkAt(next, 'A1', b), undefined)
  setSheetCellHyperlink({ sheets: [] }, sheet, 0, 0, { span: { pictureId: b, expectedTarget: null }, display: '', target: 'https://example.net/' })
  assert.equal(sheetPictureLinkAt(sheet.cells['0:0'], 'A1', b).target, 'https://example.net/')
})


test('Excel HTML resolves ID, class, tag and inline styles for cells, text runs and column widths', () => {
  const html = `<style><!--
    /* exported by Excel */ TD, TH { color:#123456; text-align:right; mso-number-format:"0.000" }
    #cell {color:#aabbcc; mso-number-format:"0.00"}
    .red, .blue {color:#abcdef; mso-number-format:"0.0"}
    .later {mso-number-format:"0"}
    #inner {font-style:italic} span {font-weight:bold}
    .wide { width:90pt }
  --></style><table><colgroup><col class="wide"></colgroup><tr><td id="cell" class="red later">A<span id="inner">B</span></td>
    <td class="blue" style="color:#789abc">2</td><th>3</th></tr></table>`
  const { cells, columnWidths } = clipboardContent.parseSheetClipboardHtml(html)
  assert.equal(cells['0:0'].style.font.color, '#aabbcc')
  assert.equal(cells['0:0'].style.numberFormat, '0.0')
  assert.equal(cells['0:0'].richText[1].bold, true)
  assert.equal(cells['0:0'].richText[1].italic, true)
  assert.equal(cells['0:1'].style.font.color, '#789abc')
  assert.equal(cells['0:2'].style.horizontal, 'right')
  assert.equal(cells['0:2'].style.numberFormat, '0.000')
  assert.equal(columnWidths[0], 120)
})

test('border priority applies to individual longhands and quoted format braces do not terminate a rule', () => {
  const { cells } = clipboardContent.parseSheetClipboardHtml(`<style>.fmt{mso-number-format:"0{unit}";color:#478abc}</style>
    <table><tr><td class="fmt" style="border-left-color:blue !important;border:2px dashed red">5</td></tr></table>`)
  const style = cells['0:0'].style
  assert.equal(style.font.color, '#478abc')
  assert.equal(style.border.left.color, 'blue')
  assert.equal(style.border.right.color, 'red')
  assert.equal(style.border.left.style, 'medium-dashed')
})


test('changing an inline label shifts the following image, tooltip and opaque ranges by UTF-16 length', () => {
  const sheet = clipboardContent.parseSheetClipboardHtml(`<table><tr><td><a href="#A1" data-rangeid="text">a</a>`
    + `<a href="#A2" data-rangeid="image"><img src="${sheetImagePng}"></a>z</td></tr></table>`)
  const old = sheet.cells['0:0'].metadata.publicBody.body
  const image = old.customBlocks[0].blockId
  old.customRanges.find(range => range.rangeId === 'image').properties._xlsxHyperlinkTooltip = 'native'
  old.customDecorations = [{ startIndex: 2, endIndex: 2, properties: { startIndex: 2 } }]
  const span = { start: 0, end: 1, expectedText: 'az', linkId: 'text' }
  setSheetCellHyperlink({ sheets: [] }, sheet, 0, 0, { target: 'https://example.com/', display: '🌐去', span })
  const cell = sheet.cells['0:0'], body = sheetCellImageToPublicBody(cell).body
  assert.equal(body.dataStream, '🌐去\u0008z\r\n')
  assert.equal(body.customBlocks[0].startIndex, 3)
  assert.equal(body.paragraphs[0].startIndex, 5)
  assert.deepEqual(body.customDecorations, [{ startIndex: 4, endIndex: 4, properties: { startIndex: 2 } }])
  assert.equal(sheetPictureLinkAt(cell, 'A1', image).tooltip, 'native')
  assert.equal(old.customBlocks[0].startIndex, 1)
  assert.throws(() => setSheetCellHyperlink({ sheets: [] }, sheet, 0, 0, { span, target: 'https://example.com/', display: 'stale' }), /已变更/)
})

test('removing the whole-cell fallback on one text span preserves the drawing link', () => {
  const sheet = clipboardContent.parseSheetClipboardHtml(`<table><tr><td>abc<img src="${sheetImagePng}"></td></tr></table>`)
  const cell = sheet.cells['0:0'], image = cell.image.id
  cell.hyperlink = 'https://example.org/'
  removeSheetCellHyperlink(sheet, 0, 0, { start: 1, end: 2, expectedText: 'abc' })
  const result = sheet.cells['0:0']
  assert.equal(sheetPictureLinkAt(result, 'A1', image).target, cell.hyperlink)
  assert.equal(result.richText.find(run => run.text === 'b').hyperlink, undefined)
  assert.equal(result.hyperlink, null)
})


test('repeated HTML selectors keep important border components independent of later shorthands and inline overrides', () => {
  const { cells } = clipboardContent.parseSheetClipboardHtml(`<style><!--
    .xl, .other {border-left-color:blue !important; color:#123456 !important}
    .xl {border:2px dashed red;color:#abcdef}
    .other {color:#224466 !important}
    --></style><table><tr><td class="xl">a</td><td class="other">b</td>
    <td class="xl" style="color:#246810;border-left-color:green">c</td></tr></table>`)
  assert.equal(cells['0:0'].style.border.left.color, 'blue')
  assert.equal(cells['0:0'].style.border.left.style, 'medium-dashed')
  assert.equal(cells['0:0'].style.font.color, '#123456')
  assert.equal(cells['0:1'].style.font.color, '#224466')
  assert.equal(cells['0:2'].style.font.color, '#246810')
  assert.equal(cells['0:2'].style.border.left.color, 'green')
})


test('a vertical HTML merge excludes only the shared segments in a portable copy', () => {
  const source = clipboardContent.parseSheetClipboardHtml('<table><tr><td>A</td><td rowspan="3" style="border-left:solid blue">B</td></tr>'
    + '<tr><td style="border-right:solid red">C</td></tr><tr><td>D</td></tr></table>')
  const saved = clipboardContent.parseSheetClipboardHtml(clipboardContent.sheetClipboardContent(source).html)
  for (const snapshot of [source, saved]) {
    assert.equal(snapshot.cells['0:1'].style.border.left.color, 'blue')
    assert.equal(snapshot.cells['1:1'].style.border.left, null)
    assert.equal(snapshot.cells['1:1'].authoredStyle.border.left, null)
    assert.equal(snapshot.cells['1:0'].style.border.right.color, 'red')
    assert.equal(snapshot.cells['2:1'], undefined)
  }
})

test('Excel overflow keeps styled blank columns and a separate row merge without duplicating links', () => {
  const source = clipboardContent.parseSheetClipboardHtml('<table><tr>'
    + '<td rowspan="2" colspan="3" style="MSO-IGNORE:padding, CoLsPaN; border-bottom:solid red"><a href="https://example.org">A</a></td>'
    + '<td>B</td></tr><tr><td colspan="2">C</td></tr></table>')
  assert.deepEqual(source.merges, [{ startRow: 0, endRow: 1, startCol: 0, endCol: 0 },
    { startRow: 1, endRow: 1, startCol: 3, endCol: 4 }])
  assert.equal(source.cells['0:3'].value, 'B')
  assert.equal(source.cells['1:3'].value, 'C')
  for (const key of ['0:1', '0:2', '1:1', '1:2']) {
    assert.equal(source.cells[key].value, null)
    assert.ok(!source.cells[key].hyperlink)
    assert.equal(source.cells[key].style.border.bottom.color, 'red')
  }
})

test('a span cannot swallow the middle of a prior vertical merge', () => {
  assert.throws(() => clipboardContent.parseSheetClipboardHtml('<table><tr><td>A</td><td rowspan="2">B</td></tr>'
    + '<tr><td colspan="3">C</td></tr></table>'), /区域重叠/)
})

test('later left neighbours can also restore a suppressed first border segment', () => {
  const source = clipboardContent.parseSheetClipboardHtml('<table><tr><td style="border-right:solid red">A</td>'
    + '<td rowspan="2" style="border-left:solid blue">B</td></tr><tr><td>C</td></tr></table>')
  assert.ok(!source.cells['0:1'].style.border?.left)
  assert.equal(source.cells['1:1'].style.border.left.color, 'blue')
})

test('a picture hit re-resolves the whole-cell fallback before editing and keeps its siblings linked', () => {
  const img = `<img src="${sheetImagePng}" alt="same">`
  const sheet = clipboardContent.parseSheetClipboardHtml(`<table><tr><td>${img}A${img}</td></tr></table>`)
  const cell = sheet.cells['0:0'], [first, second] = cell.metadata.publicBody.body.customBlocks.map(block => block.blockId)
  cell.hyperlink = 'https://example.org/'
  cell.metadata.hyperlinkTooltip = 'inherited'
  const hit = sheetPictureLinkAt(cell, 'A1', second)
  assert.deepEqual(hit, { key: 'A1', pictureId: second, target: cell.hyperlink, display: 'same', tooltip: 'inherited', linkId: undefined })
  const span = { pictureId: hit.pictureId, expectedTarget: hit.target, linkId: hit.linkId }
  cell.hyperlink = 'https://example.net/'
  assert.throws(() => removeSheetCellHyperlink(sheet, 0, 0, span), /已更改/)
  assert.equal(sheetPictureLinkAt(cell, 'A1', second).target, cell.hyperlink)
  setSheetCellHyperlink({ sheets: [] }, sheet, 0, 0, { span: { ...span, expectedTarget: cell.hyperlink },
    display: '', target: 'https://example.com/', tooltip: '' })
  assert.equal(sheetPictureLinkAt(sheet.cells['0:0'], 'A1', second).tooltip, undefined)
  assert.equal(sheetPictureLinkAt(sheet.cells['0:0'], 'A1', first).tooltip, 'inherited')
  assert.equal(sheetPictureLinkAt(sheet.cells['0:0'], 'A1', first).target, cell.hyperlink)
})

test('portable merges check rectangle intersections across index branches before export and paste', () => {
  const snapshot = clipboardContent.parseSheetClipboardText('A\tB\tC\tD\n1\n2\n3\n4\n5')
  const merge = (startRow, endRow, startCol, endCol) => ({ startRow, endRow, startCol, endCol })
  snapshot.merges = [merge(0, 1, 0, 1), merge(1, 3, 1, 1), merge(2, 4, 2, 2), merge(4, 5, 3, 3)]
  assert.throws(() => clipboardContent.sheetClipboardContent(snapshot), /合并区域重叠/)
  const encoded = JSON.stringify(snapshot).replaceAll('"', '&quot;')
  assert.throws(() => clipboardContent.parseSheetClipboardHtml(
    `<table data-office-clipboard-id="${snapshot.id}" data-office-clipboard-model="${encoded}"></table>`), /合并区域重叠/)
  snapshot.merges[1].startRow = 2
  const decoded = clipboardContent.parseSheetClipboardHtml(clipboardContent.sheetClipboardContent(snapshot).html)
  assert.deepEqual(decoded.merges, snapshot.merges)
})

test('clipboard follows fixed inline emphasis and weight semantics and keeps single decorated runs', () => {
  const input = `<table><tr><td><em>A</em><i>B</i><em style="font-style:Italic">C</em></td>
    <td><span style="font-weight:400">D</span><span style="font-weight:500">E</span></td>
    <td><del>F</del></td><td style="text-align:RIGHT;vertical-align:TOP;white-space:PRE-WRAP">
    <font style="/* preserved */ text-decoration:UNDERLINE LINE-THROUGH">G</font></td></tr></table>`
  const source = clipboardContent.parseSheetClipboardHtml(input)
  for (const { cells } of [source, clipboardContent.parseSheetClipboardHtml(clipboardContent.sheetClipboardContent(source).html)]) {
    assert.deepEqual(cells['0:0'].richText.map(run => [!!run.bold, !!run.italic]), [[true, false], [false, true], [true, true]])
    assert.deepEqual(cells['0:1'].richText.map(run => !!run.bold), [false, true])
    assert.equal(cells['0:2'].richText[0].strike, true)
    const last = cells['0:3']
    assert.equal(last.style.horizontal, 'right')
    assert.equal(last.style.vertical, 'top')
    assert.equal(last.style.wrap, true)
    assert.ok(last.richText.some(run => run.text === 'G' && run.underline && run.strike))
  }
})

test('Excel mso-spacerun padding can surround a locale number without replacing raw values or linked text', async t => {
  const h = host(t), studio = h.owner.value, api = sdk.FOffice.newAPI(studio)
  const pad = '<span style="mso-spacerun:yes">&nbsp;&nbsp; </span>'
  const html = `<table lang="de-DE"><tr><td>${pad}1.234,50</td><td>${pad}12,50%</td>
    <td x:num="1234.495">${pad}1.234,50</td><td x:str>${pad}1.234,50</td>
    <td><a href="https://example.org/">${pad}12,50%</a></td><td>${pad}text</td></tr></table>`
  const { cells } = clipboardContent.parseSheetClipboardHtml(html)
  assert.equal(cells['0:0'].value, 1234.5)
  assert.equal(cells['0:0'].richText, undefined)
  assert.equal(cells['0:1'].value, 0.125)
  assert.equal(cells['0:1'].style.numberFormat, '0.00%')
  assert.equal(cells['0:2'].value, 1234.495)
  assert.equal(cells['0:3'].value, '\u00a0\u00a0 1.234,50')
  assert.equal(cells['0:4'].hyperlink, 'https://example.org/')
  assert.equal(cells['0:5'].value, '\u00a0\u00a0 text')
  h.select(range(4, 1))
  assert.equal(await api.pasteIntoSheet(html, ''), true)
  assert.equal(h.cell(4, 2).value, 0.125)
  assert.equal(h.cell(4, 3).value, 1234.495)
  studio.undo('workbook', h.view.value.id)
  assert.equal(h.cell(4, 2)?.value ?? null, null)
})


test('content paste transfers tooltip ownership while ordinary values retain destination hyperlinks', () => {
  const source = sdk.createCell(0, 0, 'new'), target = sdk.createCell(1, 1, 'prior')
  target.hyperlink = '#D2'; target.metadata = { hyperlinkTooltip: 'prior', unrelated: true }
  const paste = (mode, options = {}) => clipboardCells.createSheetClipboardPastedCell(source, target, { row: 1, col: 1 }, mode,
    { rowDelta: 1, columnDelta: 1, date1904: false, region: 'en-US', ...options })
  assert.equal(paste('values').metadata.hyperlinkTooltip, 'prior')
  assert.equal(paste('all', { contentOnly: true }).metadata.hyperlinkTooltip, undefined)
  source.hyperlink = '#C2'; source.metadata = { hyperlinkTooltip: 'new tip' }
  const result = paste('all', { contentOnly: true })
  assert.equal(result.hyperlink, '#C2'); assert.equal(result.metadata.hyperlinkTooltip, 'new tip')
  source.formula = '=HYPERLINK("#C3","new")'
  source.metadata.formulaPresentation = { version: 1, kind: 'hyperlink', target: '#C3' }
  const calculated = paste('values')
  assert.equal(calculated.hyperlink, '#C3'); assert.equal(calculated.metadata.hyperlinkTooltip, undefined)
  assert.equal(calculated.metadata.unrelated, true); assert.equal(target.metadata.hyperlinkTooltip, 'prior')
})

test('Excel text number format protects padded values and leading zeros without replacing explicit native numbers', () => {
  const { cells } = clipboardContent.parseSheetClipboardHtml(`<table><tr>
    <td style="mso-number-format:'@'"><span style="mso-spacerun:yes">&nbsp;</span>1,234.50</td>
    <td style="mso-number-format:'@'">00123</td><td style="mso-number-format:'@'" x:num="123">00123</td>
  </tr></table>`)
  assert.equal(cells['0:0'].value, '\u00a01,234.50')
  assert.equal(cells['0:1'].value, '00123')
  assert.equal(cells['0:2'].value, 123)
})

test('whole-cell links retain one identity across styled runs and image slots including legacy pictures', () => {
  for (const legacy of [true, false]) {
    const source = clipboardContent.parseSheetClipboardHtml(`<table><tr><td><strong>left</strong><img src="${sheetImagePng}" title="picture"><em>right</em></td></tr></table>`)
    const cell = source.cells['0:0']
    if (legacy) cell.metadata.publicBody = undefined
    cell.hyperlink = 'https://example.org/'
    cell.metadata.hyperlinkTooltip = 'link title'
    const html = clipboardContent.sheetClipboardContent(source).html
    const restored = clipboardContent.parseSheetClipboardHtml(html).cells['0:0']
    assert.equal(restored.hyperlink, cell.hyperlink)
    assert.equal(restored.metadata.hyperlinkTooltip, 'link title')
    assert.equal(sheetPictureLinkAt(restored, 'A1', 'missing-picture'), undefined)
    const hit = sheetPictureLinkAt(restored, 'A1', restored.image.id)
    assert.equal(hit.target, cell.hyperlink)
    assert.equal(hit.tooltip, 'link title')
  }
})


test('splitting a picture link keeps a later badge above the suffix even in reverse source order', () => {
  const img = `<img src="${sheetImagePng}">`
  const sheet = clipboardContent.parseSheetClipboardHtml(`<table><tr><td>${img}${img}</td></tr></table>`)
  const body = sheet.cells['0:0'].metadata.publicBody.body
  const [a, b] = body.customBlocks.map(block => block.blockId)
  body.customRanges = [
    { rangeType: 0, rangeId: 'badge', startIndex: 1, endIndex: 1, properties: { url: '#B1' } },
    { rangeType: 0, rangeId: 'base', startIndex: 0, endIndex: 1, properties: { url: '#A1' } },
  ]
  removeSheetCellHyperlink(sheet, 0, 0, { pictureId: a, expectedTarget: '#A1', linkId: 'base' })
  assert.equal(sheetPictureLinkAt(sheet.cells['0:0'], 'A1', a), undefined)
  assert.equal(sheetPictureLinkAt(sheet.cells['0:0'], 'A1', b).linkId, 'badge')
  removeSheetCellHyperlink(sheet, 0, 0, { pictureId: b, expectedTarget: '#B1', linkId: 'badge' })
  assert.equal(sheetPictureLinkAt(sheet.cells['0:0'], 'A1', b).linkId, 'base')
})

test('legacy single images and plain captions keep independent targets after partial removal', () => {
  for (const part of ['image', 'text', 'hidden']) {
    const sheet = clipboardContent.parseSheetClipboardHtml(`<table><tr><td><img src="${sheetImagePng}">ABC</td></tr></table>`)
    const cell = sheet.cells['0:0'], pictureId = cell.image.id
    cell.metadata = { hyperlinkTooltip: 'shared' }
    cell.richText = undefined
    cell.hyperlink = 'https://example.org/'
    const span = { pictureId, expectedTarget: cell.hyperlink }
    if (part === 'hidden') {
      cell.image.metadata = { ...cell.image.metadata, publicDrawing: { visible: false } }
      assert.equal(sheetPictureLinkAt(cell, 'A1', pictureId), undefined)
      assert.throws(() => removeSheetCellHyperlink(sheet, 0, 0, span), /已更改/)
      assert.equal(sheet.cells['0:0'], cell)
      continue
    }
    removeSheetCellHyperlink(sheet, 0, 0, part === 'image' ? span : { start: 1, end: 2, expectedText: 'ABC' })
    const result = sheet.cells['0:0']
    assert.equal(result.value, 'ABC')
    assert.equal(result.metadata.publicBody.body.dataStream, '\u0008ABC\r\n')
    assert.equal(result.hyperlink, null)
    const link = sheetPictureLinkAt(result, 'A1', pictureId)
    if (part === 'image') {
      assert.equal(link, undefined)
      assert.equal(result.richText[0].hyperlinkTooltip, 'shared')
    } else {
      assert.equal(link.target, cell.hyperlink)
      assert.equal(link.tooltip, 'shared')
      assert.equal(result.richText.filter(run => !run.hyperlink).map(run => run.text).join(''), 'B')
    }
  }
})


test('zero span is bounded by its own tbody and absent or empty spans stay one row', () => {
  const snapshot = clipboardContent.parseSheetClipboardHtml('<table><tbody><tr><td>A</td><td rowspan="">B</td></tr>'
    + '<tr><td>C</td><td rowspan="00">D</td></tr><tr><td>E</td><td>F</td></tr></tbody>'
    + '<tbody><tr><td>G</td><td>H</td></tr></tbody></table>')
  assert.deepEqual(snapshot.merges, [{ startRow: 1, endRow: 2, startCol: 1, endCol: 1 }])
  assert.equal(snapshot.cells['2:2'].value, 'F')
  assert.equal(snapshot.cells['3:1'].value, 'H')
})


test('external HTML omits hidden picture links while portable copy retains the author body', () => {
  const img = `<img src="${sheetImagePng}">`
  const snapshot = clipboardContent.parseSheetClipboardHtml(`<table><tr><td>a<a href="#A1">${img}</a>b<a href="#B1">${img}</a></td></tr></table>`)
  const body = snapshot.cells['0:0'].metadata.publicBody, id = body.body.customBlocks[0].blockId
  body.drawings[id].visible = false
  const { html } = clipboardContent.sheetClipboardContent(snapshot)
  const td = new DOMParser().parseFromString(html, 'text/html').querySelector('td')
  assert.equal(td.textContent, 'ab')
  assert.deepEqual([...td.querySelectorAll('img')].map(item => item.closest('a')?.getAttribute('href')), ['#B1'])
  const saved = clipboardContent.parseSheetClipboardHtml(html).cells['0:0'].metadata.publicBody
  assert.equal(saved.body.customBlocks.length, 2)
  assert.equal(saved.drawings[id].visible, false)
})
