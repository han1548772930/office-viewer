import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { effectScope, nextTick, shallowReactive } from 'vue'
import { createBlankSheet, createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { useSheetTableWorkbench } from '../src/components/spreadsheet/use-sheet-table-workbench.ts'
import { SHEET_TABLE_COMMANDS } from '../src/features/sheet-tables/sheet-table-create.ts'

// Implementation-phase drafts; no test runner or dev server has been started.
let vite, OfficeStudio, FOffice
beforeAll(async () => {
  vite = await createServer({ configFile: './vite.config.ts', server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  ;({ OfficeStudio, FOffice } = await vite.ssrLoadModule('/packages/office-studio/src/index.ts'))
})
afterAll(async () => { await vite?.close() })
const range = { startRow: 0, endRow: 2, startCol: 0, endCol: 1 }
function host() {
  const model = createBlankWorkbook(), sheet = model.sheets[0], other = createBlankSheet('Other')
  model.id = 'table-host'; model.calculationMode = 'manual'; model.activeSheetId = sheet.id = 'data'; other.id = 'other'; model.sheets.push(other)
  sheet.cells['0:0'] = createCell(0, 0, '部门'); sheet.cells['0:1'] = createCell(0, 1, '数量')
  sheet.cells['1:0'] = createCell(1, 0, '研发'); sheet.cells['1:1'] = createCell(1, 1, 0)
  sheet.cells['2:0'] = createCell(2, 0, '财务'); sheet.cells['2:1'] = createCell(2, 1, false)
  const studio = new OfficeStudio({ workbook: model }), book = FOffice.newAPI(studio).getActiveWorkbook(), scope = effectScope()
  const state = shallowReactive({ studio, unitId: model.id, sheetId: sheet.id, active: true, blocked: false, userId: studio.currentUserId, ranges: [range] })
  const refreshed = [], focused = [], options = { state: () => state, refresh: (_studio, id) => refreshed.push(id),
    focus: () => focused.push(state.unitId), canRestoreFocus: () => !state.blocked }
  const controller = scope.run(() => useSheetTableWorkbench(options))
  return { studio, book, scope, state, options, controller, refreshed, focused,
    model: () => studio.getWorkbookModel(model.id), history: () => studio.editor.history.units[model.id]?.undo.length ?? 0,
    dispose: () => { scope.stop(); studio.dispose() } }
}

test('opening captures an independent request and blocked API requests cannot replace the active draft', () => {
  const h = host()
  try {
    const before = cloneModel(h.model())
    h.state.ranges = [{ startRow: 7, endRow: 8, startCol: 4, endCol: 5 }, range]
    assert.equal(h.controller.openSelector(), true); assert.deepEqual(h.controller.request.value.range, range)
    const request = h.controller.request.value
    h.state.ranges = [{ startRow: 9, endRow: 10, startCol: 6, endCol: 7 }]
    assert.equal(h.controller.openSelector(), false); assert.equal(h.controller.request.value, request)
    assert.deepEqual(h.model(), before); assert.equal(h.history(), 0)
    h.controller.cancel(); h.state.blocked = true
    assert.equal(h.controller.openSelector(), false)
    h.studio.executeCommandSync(SHEET_TABLE_COMMANDS.openSelector, { range })
    assert.equal(h.controller.open.value, false); assert.equal(h.controller.request.value, undefined)
  } finally { h.dispose() }
})

test('confirmation publishes one real table/history item and focuses only after the close callback', async () => {
  const h = host()
  try {
    h.controller.openSelector(); assert.equal(h.controller.confirm('A1:B3'), true)
    assert.equal(h.model().tables.length, 1); assert.equal(h.history(), 1); assert.deepEqual(h.refreshed, ['table-host'])
    assert.equal(h.controller.open.value, false); assert.deepEqual(h.focused, [])
    h.controller.afterClose(); await nextTick(); assert.deepEqual(h.focused, ['table-host'])
    h.controller.afterClose(); await nextTick(); assert.equal(h.focused.length, 1)
    const added = cloneModel(h.model().tables); h.book.undo(); assert.equal(h.model().tables?.length ?? 0, 0)
    h.book.redo(); assert.deepEqual(h.model().tables, added)
  } finally { h.dispose() }
})

test('cancel writes no content/history and defers legal focus while a competing input blocks focus', async () => {
  const h = host()
  try {
    const before = cloneModel(h.model()); h.controller.openSelector(); h.controller.cancel()
    assert.deepEqual(h.focused, []); assert.equal(h.history(), 0); assert.deepEqual(h.model(), before)
    h.state.blocked = true; h.controller.afterClose(); await nextTick(); assert.deepEqual(h.focused, [])
    h.state.blocked = false; h.controller.openSelector(); h.controller.cancel(); h.controller.afterClose(); await nextTick()
    assert.deepEqual(h.focused, ['table-host']); assert.deepEqual(h.refreshed, [])
  } finally { h.dispose() }
})

test('invalid ranges retain the draft and visible error; successful correction uses the same captured owner', () => {
  const h = host()
  try {
    h.controller.openSelector(); const request = h.controller.request.value
    assert.equal(h.controller.confirm('A0:B1'), false); assert.equal(h.controller.open.value, true)
    assert.equal(h.controller.request.value, request); assert.ok(h.controller.error.value); assert.equal(h.history(), 0)
    assert.equal(h.controller.confirm('A1:B3'), true); assert.equal(h.history(), 1); assert.equal(h.controller.error.value, '')
  } finally { h.dispose() }
})

test('canvas range picking is bound to its table request and rejects one-row drafts before publication', () => {
  const h = host()
  try {
    const before = cloneModel(h.model())
    assert.equal(h.controller.openSelector(), true)
    assert.equal(h.controller.draft.value, 'A1:B3')
    h.controller.beginPick()
    const first = h.controller.rangeCanvas.value
    assert.ok(first)
    h.controller.pickRange(first.owner, { startRow: 3, endRow: 3, startColumn: 3, endColumn: 4 })
    assert.equal(h.controller.auxiliary.value, 'D4:E4')
    assert.equal(h.controller.draft.value, 'A1:B3')
    assert.match(h.controller.validation.value, /两行/)
    assert.equal(h.controller.confirm('D4:E4'), false)
    assert.deepEqual(h.model(), before); assert.equal(h.history(), 0)
    h.controller.cancel()
    assert.equal(first.canSelect({ startRow: 3, endRow: 5, startColumn: 3, endColumn: 4 }), false)
    assert.equal(h.controller.openSelector(), true)
    h.controller.beginPick()
    const second = h.controller.rangeCanvas.value
    assert.notEqual(second.owner, first.owner)
    h.controller.pickRange(first.owner, { startRow: 3, endRow: 5, startColumn: 3, endColumn: 4 })
    assert.equal(h.controller.draft.value, 'A1:B3')
    h.controller.pickRange(second.owner, { startRow: 3, endRow: 5, startColumn: 3, endColumn: 4 })
    assert.equal(h.controller.auxiliary.value, 'D4:E6')
    h.controller.closeAuxiliary(true)
    assert.equal(h.controller.draft.value, 'D4:E6')
    assert.equal(h.controller.validation.value, '')
    assert.equal(h.controller.confirm('D4:E6'), true)
    assert.deepEqual(h.model().tables[0].range, { startRow: 3, endRow: 5, startCol: 3, endCol: 4 })
    assert.equal(h.history(), 1)
  } finally { h.dispose() }
})

test('sheet, workbook, user and active-session changes cancel pending requests without focusing a replacement', async () => {
  for (const change of [state => { state.sheetId = 'other' }, state => { state.unitId = 'replacement' },
    state => { state.userId = 'replacement-user' }, state => { state.active = false; state.active = true }]) {
    const h = host()
    try {
      h.controller.openSelector(); change(h.state)
      assert.equal(h.controller.open.value, false); assert.equal(h.controller.request.value, undefined)
      h.controller.afterClose(); await nextTick(); assert.deepEqual(h.focused, []); assert.equal(h.history(), 0)
    } finally { h.dispose() }
  }
})

test('history replacement and content revision changes reject old drafts and their delayed focus', async () => {
  for (const change of [h => h.studio.editor.history.clear('table-host'),
    h => h.book.getActiveSheet().getRange('G10').setValue('external revision')]) {
    const h = host()
    try {
      h.controller.openSelector(); change(h); const before = cloneModel(h.model()), history = h.history()
      assert.equal(h.controller.confirm('A1:B3'), false); assert.match(h.controller.error.value, /更改/)
      assert.deepEqual(h.model(), before); assert.equal(h.history(), history)
      h.controller.cancel(); h.controller.afterClose(); await nextTick(); assert.deepEqual(h.focused, [])
    } finally { h.dispose() }
  }
})

test('a replacement model with the same workbook ID cannot receive the previous dialog commit or focus', async () => {
  const h = host()
  try {
    h.controller.openSelector(); h.studio.editor.workbook.replace(cloneModel(h.model()))
    assert.equal(h.controller.confirm('A1:B3'), false); assert.equal(h.model().tables?.length ?? 0, 0)
    h.controller.cancel(); h.controller.afterClose(); await nextTick(); assert.deepEqual(h.focused, [])
  } finally { h.dispose() }
})

test('command cancellation retains the request and disposal removes its event subscription and late focus', async () => {
  const h = host()
  try {
    const stop = h.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === SHEET_TABLE_COMMANDS.add) event.cancel = true })
    h.controller.openSelector(); const request = h.controller.request.value
    assert.equal(h.controller.confirm('A1:B3'), false); assert.equal(h.controller.request.value, request); assert.equal(h.history(), 0)
    stop.dispose(); h.controller.cancel(); h.scope.stop(); h.controller.afterClose(); await nextTick()
    assert.deepEqual(h.focused, []); assert.equal(h.studio.events.hasListeners('SheetTableSelectorRequested'), false)
  } finally { h.dispose() }
})

test('reentrant CommandExecuted host switches leave the committed table on its owner and skip stale UI refresh/focus', async () => {
  const h = host()
  try {
    h.studio.events.addEvent('CommandExecuted', event => {
      if (event.id === SHEET_TABLE_COMMANDS.add) h.studio.createWorkbook({ id: 'replacement-host' })
    })
    h.controller.openSelector(); assert.equal(h.controller.confirm('A1:B3'), true)
    assert.equal(h.model().tables.length, 1); assert.equal(h.studio.getWorkbookModel('replacement-host').tables?.length ?? 0, 0)
    assert.equal(h.controller.open.value, false); assert.deepEqual(h.refreshed, [])
    h.controller.afterClose(); await nextTick(); assert.deepEqual(h.focused, [])
  } finally { h.dispose() }
})

test('same-ID model replacement during UI refresh closes the obsolete request without repeating the completed commit', async () => {
  const h = host()
  try {
    h.options.refresh = () => h.studio.editor.workbook.replace(cloneModel(h.model()))
    h.controller.openSelector(); assert.equal(h.controller.confirm('A1:B3'), true)
    assert.equal(h.model().tables.length, 1); assert.equal(h.controller.open.value, false)
    h.controller.afterClose(); await nextTick(); assert.deepEqual(h.focused, [])
  } finally { h.dispose() }
})

test('auxiliary table picks have isolated drafts, reject stale gestures and never publish the creation command', () => {
  const h = host(), ui = h.controller
  try {
    ui.openSelector(); ui.beginPick()
    const inline = ui.rangeCanvas.value
    const next = { startRow: 3, endRow: 6, startColumn: 2, endColumn: 3 }
    ui.openAuxiliary()
    const popup = ui.rangeCanvas.value
    assert.equal(inline.canSelect(next), false)
    popup.onPreview(next)
    assert.equal(ui.draft.value, 'A1:B3'); assert.equal(ui.auxiliary.value, 'C4:D7')
    assert.equal(ui.confirm('A1:B3'), false)
    ui.closeAuxiliary(false)
    assert.equal(ui.draft.value, 'A1:B3')
    ui.openAuxiliary(); ui.pickRange(popup.owner, next)
    assert.equal(ui.auxiliary.value, 'A1:B3')
    ui.updateDraft('Other!A1:B3'); ui.closeAuxiliary(true)
    assert.ok(ui.auxiliaryError.value)
    ui.pickRange(ui.rangeCanvas.value.owner, next); ui.closeAuxiliary(true)
    assert.equal(ui.draft.value, 'C4:D7'); assert.equal(ui.auxiliary.value, undefined)
    assert.equal(h.history(), 0); assert.equal(ui.open.value, true)
    assert.equal(ui.confirm(ui.draft.value), true); assert.equal(h.history(), 1)
  } finally { h.dispose() }
})


test('manual edits and composition invalidate old table drag callbacks, while a helper preview keeps its gesture alive', () => {
  const h = host(), c = h.controller
  try {
    c.openSelector(); c.beginPick()
    const replacement = { startRow: 3, endRow: 7, startColumn: 1, endColumn: 3 }
    const first = c.rangeCanvas.value
    c.updateDraft('C3:D6'); c.pickRange(first.owner, replacement)
    assert.equal(c.draft.value, 'C3:D6'); assert.equal(first.canSelect(replacement), false)
    const second = c.rangeCanvas.value
    c.stopPick(); c.beginPick(); c.pickRange(second.owner, replacement)
    assert.equal(c.draft.value, 'C3:D6')
    c.openAuxiliary(); const helper = c.rangeCanvas.value
    helper.onPreview(replacement); assert.equal(c.auxiliary.value, 'B4:D8'); assert.equal(helper.canSelect(replacement), true)
    c.updateDraft('D4:F8'); helper.onPreview(replacement); c.pickRange(helper.owner, replacement)
    assert.equal(c.auxiliary.value, 'D4:F8'); c.closeAuxiliary(true)
    assert.equal(c.draft.value, 'D4:F8'); assert.equal(c.open.value, true); assert.equal(h.history(), 0)
  } finally { h.dispose() }
})

test('auxiliary acceptance applies a valid changed resize once and rejects invalid, cancelled or unchanged references', () => {
  const h = host(), c = h.controller
  try {
    c.openSelector(); assert.equal(c.confirm('A1:B3'), true)
    const id = h.model().tables[0].id, before = cloneModel(h.model()), depth = h.history()
    assert.equal(c.openResize(id), true)
    c.openAuxiliary(); c.updateDraft('A2:B4'); c.closeAuxiliary(true)
    assert.match(c.auxiliaryError.value, /起始行相同/); assert.equal(c.auxiliary.value, 'A2:B4')
    c.closeAuxiliary(false); assert.equal(c.draft.value, 'A1:B3')
    c.openAuxiliary(); c.closeAuxiliary(true); assert.equal(c.open.value, true)
    assert.deepEqual(h.model(), before); assert.equal(h.history(), depth)
    c.openAuxiliary(); c.updateDraft('A1:B5'); c.closeAuxiliary(true); c.closeAuxiliary(true)
    assert.equal(c.open.value, false); assert.deepEqual(h.model().tables[0].range, { ...range, endRow: 4 })
    assert.equal(h.history(), depth + 1); h.book.undo(); assert.deepEqual(h.model().tables, before.tables)
  } finally { h.dispose() }
})

test('a drag from the focused range editor opens the helper without losing the live pointer or accepting a cancelled drag', () => {
  const h = host(), c = h.controller
  try {
    c.openSelector(); c.confirm('A1:B3')
    const depth = h.history(), id = h.model().tables[0].id
    c.openResize(id)
    const first = c.rangeCanvas.value, next = { startRow: 0, endRow: 5, startColumn: 0, endColumn: 1 }
    first.onPreview({ ...next, endRow: 0 })
    assert.equal(c.auxiliary.value, 'A1:B1'); assert.equal(first.canSelect(next), true)
    first.onPreview(next); assert.equal(c.auxiliary.value, 'A1:B6'); assert.equal(c.draft.value, 'A1:B3')
    c.closeAuxiliary(false); c.beginPick(); c.pickRange(first.owner, next)
    assert.equal(c.auxiliary.value, undefined); assert.equal(h.history(), depth)
    c.pickRange(c.rangeCanvas.value.owner, next)
    c.closeAuxiliary(true); first.onPreview(next)
    assert.equal(c.open.value, false); assert.equal(h.history(), depth + 1)
    assert.equal(h.model().tables[0].range.endRow, 5)
  } finally { h.dispose() }
})
