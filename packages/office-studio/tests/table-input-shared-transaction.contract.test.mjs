import assert from 'node:assert/strict'
import { afterAll, beforeAll, test, vi } from 'vitest'
import { createServer } from 'vite'
import { Window } from 'happy-dom'
import { nodeComputeWorkerOptions } from './fixtures/node-compute-worker.mjs'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { planSheetCellInputTransaction } from '../src/features/sheet-workbench/sheet-cell-input-transaction.ts'
import { sheetCellInputCommandInput } from '../src/features/sheet-workbench/sheet-cell-input-command.ts'
import { createSheetClipboardPastePlan, parseSheetClipboardText } from '../src/features/sheet-workbench/sheet-clipboard.ts'
import { SheetTableRowMergeConfirmationError } from '../src/features/sheet-tables/sheet-table-rows.ts'

// Deferred contracts: no test server or business assertions run in this phase.
const defaults = { region: 'en-US', currentYear: 2026, userId: 'local-user' }
function fixture() {
  const model = createBlankWorkbook(); model.id = 'table-input-shared'; model.calculationMode = 'automatic'
  const sheet = model.sheets[0]; model.activeSheetId = sheet.id = 'data'; sheet.name = 'Data'; sheet.rowCount = 20; sheet.columnCount = 8
  for (const [row, a, b] of [[0, 'Input', 'Double'], [1, 10, 20], [2, 20, 40]]) {
    sheet.cells[`${row}:0`] = createCell(row, 0, a); sheet.cells[`${row}:1`] = createCell(row, 1, b)
    if (row) Object.assign(sheet.cells[`${row}:1`], { formula: `=A${row + 1}*2`, dataType: 'formula' })
  }
  sheet.cells['5:0'] = createCell(5, 0, 'tail'); sheet.cells['5:3'] = createCell(5, 3, 'outside')
  model.tables = [{ id: 'orders', name: 'Orders', sheetId: 'data', range: { startRow: 0, endRow: 2, startCol: 0, endCol: 1 },
    columns: [{ id: 'input', name: 'Input' }, { id: 'double', name: 'Double', formula: '=A2*2' }],
    showHeaderRow: true, showTotalsRow: false, styleName: 'TableStyleMedium2' }]
  return model
}
const input = (row, column, text, extra = {}) => ({ unitId: 'table-input-shared', sheetId: 'data', row, column, input: text, ...extra })
const point = (row, column) => ({ ranges: [{ startRow: row, endRow: row, startCol: column, endCol: column }], primary: { row, column } })
const paste = (model, text, mode = 'all') => createSheetClipboardPastePlan(model, { unitId: model.id, sheetId: 'data',
  range: { startRow: 3, endRow: 3, startCol: 0, endCol: 0 } }, parseSheetClipboardText(text), mode, defaults)

test('cell input metadata growth and generated column formulas form one detached candidate', () => {
  const model = fixture(), before = cloneModel(model), plan = planSheetCellInputTransaction(model, input(3, 0, '7'), defaults)
  assert.equal(plan.result.accepted, true); assert.equal(plan.workbook.tables[0].range.endRow, 3)
  assert.equal(plan.workbook.sheets[0].cells['3:0'].value, 7); assert.equal(plan.workbook.sheets[0].cells['3:1'].formula, '=A4*2')
  assert.equal(plan.workbook.sheets[0].cells['5:0'].value, 'tail'); assert.deepEqual(model, before)
})

test('a STOP on generated cells rejects the input and complete growth candidate', () => {
  const model = fixture(), sheet = model.sheets[0]
  sheet.dataValidations = [{ id: 'stop', type: 'whole', operator: 'between', formula1: '0', formula2: '5', errorStyle: 'stop',
    showErrorMessage: true, allowBlank: true, ranges: [{ startRow: 3, endRow: 3, startCol: 1, endCol: 1 }] }]
  const before = cloneModel(model), plan = planSheetCellInputTransaction(model, input(3, 0, '7'), defaults)
  assert.equal(plan.result.accepted, false); assert.equal(plan.result.reason, 'validation'); assert.deepEqual(plan.workbook, before)
  assert.deepEqual(model, before)
})

test('input plus end-of-table Tab appends a physical row and keeps the original input in that transaction', () => {
  const model = fixture(), before = cloneModel(model), plan = planSheetCellInputTransaction(model, input(2, 1, '41', { navigation: 'tab' }), defaults, point(2, 1))
  assert.equal(plan.workbook.sheets[0].cells['2:1'].value, 41); assert.equal(plan.workbook.tables[0].range.endRow, 3)
  assert.equal(plan.workbook.sheets[0].cells['3:1'].formula, '=A4*2'); assert.equal(plan.workbook.sheets[0].cells['6:0'].value, 'tail')
  assert.equal(plan.workbook.sheets[0].cells['5:3'].value, 'outside'); assert.deepEqual(plan.navigation, { row: 3, column: 0 })
  assert.equal(plan.edit.axis, 'row'); assert.deepEqual(model, before)
})

test('Tab appends even when the editor source is unchanged, while interior navigation has no model change', () => {
  const model = fixture(), append = planSheetCellInputTransaction(model, input(2, 1, '=A3*2', { navigation: 'tab' }), defaults, point(2, 1))
  assert.equal(append.result.changed, true); assert.equal(append.workbook.tables[0].range.endRow, 3)
  const move = planSheetCellInputTransaction(model, input(1, 0, '10', { navigation: 'tab' }), defaults, point(1, 0))
  assert.equal(move.result.changed, false); assert.deepEqual(move.navigation, { row: 1, column: 1 })
})

test('unrelated selections and Shift Tab before the first data cell cannot request a physical append', () => {
  const model = fixture(), unrelated = planSheetCellInputTransaction(model, input(2, 1, '41', { navigation: 'tab' }), defaults, point(1, 0))
  assert.equal(unrelated.navigation, undefined); assert.equal(unrelated.workbook.tables[0].range.endRow, 2)
  const reverse = planSheetCellInputTransaction(model, input(1, 0, '10', { navigation: 'shift-tab' }), defaults, point(1, 0))
  assert.equal(reverse.navigation, undefined); assert.equal(reverse.result.changed, false)
})

test('a partial merge requests confirmation without committing input and a confirmed candidate retains the same draft', () => {
  const model = fixture(); model.sheets[0].mergedRanges = [{ startRow: 4, endRow: 4, startCol: 1, endCol: 2 }]
  const before = cloneModel(model), request = input(2, 1, '41', { navigation: 'tab' })
  assert.throws(() => planSheetCellInputTransaction(model, request, defaults, point(2, 1)), SheetTableRowMergeConfirmationError)
  assert.deepEqual(model, before)
  const confirmed = planSheetCellInputTransaction(model, { ...request, dismantleMerges: true }, defaults, point(2, 1))
  assert.equal(confirmed.workbook.sheets[0].cells['2:1'].value, 41); assert.deepEqual(confirmed.workbook.sheets[0].mergedRanges, [])
})

test('multirow paste grows the metadata and protects explicitly blank and authored cells from generated fill', () => {
  const model = fixture(), before = cloneModel(model), plan = paste(model, '7\t\n8\t99')
  assert.equal(plan.result.accepted, true); assert.equal(plan.workbookResources.tables[0].range.endRow, 4)
  const sheet = plan.sheetChanges.find(sheet => sheet.id === 'data')
  assert.equal(sheet.cells['3:1']?.formula ?? null, null); assert.equal(sheet.cells['3:1']?.value ?? null, null)
  assert.equal(sheet.cells['4:1'].value, 99); assert.equal(sheet.cells['5:0'].value, 'tail'); assert.deepEqual(model, before)
})

test('narrow paste fills untouched calculated columns and overwide below-table paste never absorbs extra columns', () => {
  const model = fixture(), narrow = paste(model, '7\n8')
  assert.equal(narrow.workbookResources.tables[0].range.endRow, 4)
  assert.equal(narrow.sheetChanges[0].cells['3:1'].formula, '=A4*2'); assert.equal(narrow.sheetChanges[0].cells['4:1'].formula, '=A5*2')
  const wide = paste(model, '7\t8\t9')
  assert.equal(wide.workbookResources?.tables?.[0]?.range.endRow ?? 2, 2)
})

test('the runtime input boundary admits only actual Tab navigation and explicit merge confirmation', () => {
  assert.equal(sheetCellInputCommandInput(input(1, 0, 'x', { navigation: 'tab', dismantleMerges: true })).navigation, 'tab')
  for (const extra of [{ navigation: 'enter' }, { dismantleMerges: true }, { navigation: 'shift-tab', dismantleMerges: true }, { navigation: 'tab', dismantleMerges: 'true' }]) {
    assert.throws(() => sheetCellInputCommandInput(input(1, 0, 'x', extra)))
  }
})

let server, module, clipboardWindow, formulaRecalculationOptions
beforeAll(async () => {
  clipboardWindow = new Window()
  vi.stubGlobal('DOMParser', clipboardWindow.DOMParser); vi.stubGlobal('Node', clipboardWindow.Node)
  formulaRecalculationOptions = await nodeComputeWorkerOptions()
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  module = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
})
afterAll(async () => { await server?.close(); vi.unstubAllGlobals(); await clipboardWindow?.happyDOM.close() })
function host(t) {
  const studio = new module.OfficeStudio({ workbook: fixture(), formulaRecalculationOptions }); t.onTestFinished(() => studio.dispose())
  const facade = module.FOffice.newAPI(studio), book = facade.getActiveWorkbook(), sheet = book.getActiveSheet()
  return { studio, facade, book, sheet, model: () => studio.getWorkbookModel(book.getId()), history: () => studio.editor.history.units[book.getId()].undo.length }
}

test('Facade input growth is one undoable history entry and internal save reopens its real table and formulas', async t => {
  const state = host(t); state.sheet.getRange('A4').activate(); const before = state.history()
  const result = state.sheet.getRange('A4').setInputText('7')
  await state.book.waitForCalculation()
  assert.equal(result.accepted, true); assert.equal(state.history(), before + 1); assert.equal(state.sheet.getRange('B4').getValue(), 14)
  state.book.undo(); assert.equal(state.model().tables[0].range.endRow, 2); assert.equal(state.sheet.getRange('A4').getValue(), null)
  state.book.redo(); assert.equal(state.model().tables[0].range.endRow, 3)
  const reopened = state.facade.createWorkbook({ ...state.book.save(), id: 'grown-reopened' })
  assert.equal(reopened.save().tables[0].range.endRow, 3); assert.equal(reopened.getActiveSheet().getRange('B4').getFormula(), '=A4*2')
})

test('Tab input and append preserve before/after selection across the same undo and redo', t => {
  const state = host(t); state.sheet.getRange('B3').activate(); const before = state.history()
  const result = state.sheet.getRange('B3').setInputText('41', { navigation: 'tab' })
  assert.deepEqual(result.selection, { row: 3, column: 0 }); assert.equal(state.history(), before + 1)
  state.book.undo(); assert.equal(state.sheet.getRange('B3').getFormula(), '=A3*2'); assert.deepEqual(state.studio.getSelectionState().primary, { row: 2, column: 1 })
  state.book.redo(); assert.equal(state.sheet.getRange('B3').getValue(), 41); assert.deepEqual(state.studio.getSelectionState().primary, { row: 3, column: 0 })
})

test('optional paste format replacement restores the original table and generated cells within the same history', t => {
  const state = host(t), before = state.history(), unitId = state.book.getId(), sheetId = state.sheet.getSheetId()
  state.sheet.getRange('A4').activate()
  const html = '<table><tr><td style="color:#ff0000">7</td></tr><tr><td style="color:#ff0000">8</td></tr></table>'
  assert.equal(state.facade.executeCommandSync('sheet.command.paste', { unitId, sheetId, html }).accepted, true)
  assert.equal(state.model().tables[0].range.endRow, 4); assert.equal(state.sheet.getRange('B5').getFormula(), '=A5*2')
  assert.equal(state.facade.executeCommandSync('sheet.command.optional-paste', { unitId, sheetId, mode: 'formats' }).accepted, true)
  assert.equal(state.model().tables[0].range.endRow, 2); assert.equal(state.sheet.getRange('A4').getValue(), null)
  assert.equal(state.sheet.getRange('B5').getFormula(), ''); assert.equal(state.history(), before + 1)
  state.book.undo(); assert.equal(state.model().tables[0].range.endRow, 2)
})

test('BeforeCommand hooks cannot redirect a frozen input or its Tab selection', t => {
  for (const kind of ['params', 'selection']) {
    const state = host(t); state.sheet.getRange('B3').activate(); const before = state.history()
    state.facade.addEvent(state.facade.Event.BeforeCommandExecute, event => {
      if (event.id !== module.COMMIT_SHEET_CELL_INPUT_COMMAND) return
      if (kind === 'params') event.params.input = '99'
      else state.sheet.getRange('A2').activate()
    })
    assert.throws(() => state.sheet.getRange('B3').setInputText('41', { navigation: 'tab' }))
    assert.equal(state.history(), before); assert.equal(state.model().tables[0].range.endRow, 2)
    assert.equal(state.sheet.getRange('B3').getFormula(), '=A3*2')
  }
})

test('a selection observer can choose a newer primary without the input result pulling it back', t => {
  const state = host(t); state.sheet.getRange('B3').activate(); let moved = false
  state.facade.addEvent(state.facade.Event.SelectionChanged, () => {
    if (!moved && state.studio.getSelectionState()?.primary?.row === 3) { moved = true; state.sheet.getRange('D6').activate() }
  })
  const result = state.sheet.getRange('B3').setInputText('41', { navigation: 'tab' })
  assert.equal(result.accepted, true); assert.equal(result.selection, undefined)
  assert.deepEqual(state.studio.getSelectionState().primary, { row: 5, column: 3 }); assert.equal(state.model().tables[0].range.endRow, 3)
})

test('a newly appended filtered row returns the actual visible selection after the one content commit', t => {
  const model = fixture(); model.tables[0].autoFilter = { range: { ...model.tables[0].range },
    columns: { 0: { kind: 'values', selectedItems: [10, 20] } }, filteredRows: [] }
  const studio = new module.OfficeStudio({ workbook: model }); t.onTestFinished(() => studio.dispose())
  const facade = module.FOffice.newAPI(studio), sheet = facade.getActiveWorkbook().getActiveSheet()
  sheet.getRange('B3').activate(); const before = studio.editor.history.units[model.id].undo.length
  const result = sheet.getRange('B3').setInputText('=A3*2', { navigation: 'tab' })
  assert.equal(result.accepted, true); assert.equal(studio.editor.history.units[model.id].undo.length, before + 1)
  assert.ok(studio.getWorkbookModel(model.id).tables[0].autoFilter.filteredRows.includes(3))
  assert.deepEqual(result.selection, studio.getSelectionState().primary); assert.deepEqual(result.selection, { row: 4, column: 0 })
})
