import { nodeComputeWorkerOptions } from './fixtures/node-compute-worker.js'
import assert from 'node:assert/strict'
import { beforeAll, afterAll, test } from 'vitest'
import { createServer } from 'vite'
import { createBlankWorkbook, createBlankSheet, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { SHEET_TABLE_ROW_COMMANDS, assertSheetTableRowOperation, planSheetTableRowCommand, sheetTableRowCommandInput, sheetTableAppendRowsInput } from '../src/features/sheet-tables/sheet-table-rows.ts'
import { SHEET_TABLE_CALCULATED_COLUMN_COMMAND, fillSheetTableCalculatedColumns, normalizeSheetTableCalculatedFormula, prepareSheetTableCalculatedColumn,
  sheetTableCalculatedColumnInput } from '../src/features/sheet-tables/sheet-table-calculated-columns.ts'
import { createSheetContextMenuItems } from '../src/components/spreadsheet/sheet-context-menu.ts'

// Deferred implementation drafts. No tests, dev server, type/build or Office runs in this phase.
const target = { unitId: 'table-rows', sheetId: 'data', tableId: 'orders' }
function sample() {
  const model = createBlankWorkbook(), sheet = model.sheets[0]
  model.id = target.unitId; model.activeSheetId = sheet.id = 'data'; sheet.name = 'Data'; model.calculationMode = 'automatic'
  sheet.rowCount = 12; sheet.columnCount = 10; sheet.rowHeights = { 3: 51 }; sheet.hiddenRows = [8]; sheet.frozenRows = 2
  const values = [['Input', 'Double', 'Note'], [10, 20, 'first'], [20, 40, 'second'], ['TOTAL', 60, 'summary']]
  for (const [index, row] of values.entries()) for (const [offset, value] of row.entries()) sheet.cells[`${index + 2}:${offset + 2}`] = createCell(index + 2, offset + 2, value)
  for (const row of [3, 4]) Object.assign(sheet.cells[`${row}:3`], { formula: `=C${row + 1}*2`, dataType: 'formula', cachedDataType: 'number' })
  sheet.cells['9:2'] = createCell(9, 2, 'tail'); sheet.cells['9:1'] = createCell(9, 1, 'left'); sheet.cells['9:5'] = createCell(9, 5, 'right')
  sheet.cells['0:2'] = createCell(0, 2, 'above')
  model.tables = [{ id: 'orders', name: 'Orders', sheetId: sheet.id, range: { startRow: 2, endRow: 5, startCol: 2, endCol: 4 },
    columns: [{ id: 'input', name: 'Input', officeColumnId: 10 }, { id: 'double', name: 'Double', officeColumnId: 20, formula: '=C4*2' },
      { id: 'note', name: 'Note', officeColumnId: 30 }], showHeaderRow: true, showTotalsRow: true, styleName: 'TableStyleMedium2', officeTableId: 7,
    autoFilter: { range: { startRow: 2, endRow: 4, startCol: 2, endCol: 4 }, columns: { 2: { kind: 'values', selectedItems: [10] } }, filteredRows: [4] },
    sortInfo: { criteria: [{ columnId: 'input', direction: 'ascending' }] } }]
  return model
}
function plan(index, action = 'insert', count = 1, model = sample(), extra = {}) {
  return planSheetTableRowCommand(model, { ...target, index, count, ...extra }, action, 'local-user', 'zh-CN')
}

test('fixed insert-at and selection IDs coexist with explicitly local append/remove-at APIs and strict absolute indices', () => {
  assert.equal(SHEET_TABLE_ROW_COMMANDS.insert, 'sheet.command.table-insert-row-at')
  assert.equal(SHEET_TABLE_ROW_COMMANDS.insertSelection, 'sheet.command.table-insert-row'); assert.equal(SHEET_TABLE_ROW_COMMANDS.removeSelection, 'sheet.command.table-remove-row')
  assert.equal(sheetTableRowCommandInput({ ...target, index: 3 }).count, 1); assert.equal(sheetTableAppendRowsInput(target).count, 1)
  for (const input of [{ ...target, index: 3, count: 0 }, { ...target, index: -1 }, { ...target, index: 1_048_576 },
    { ...target, index: 3, count: 1.5 }, { ...target, index: 3, extra: true }, { ...target, index: 3, dismantlePartialMerges: 'yes' }]) assert.throws(() => sheetTableRowCommandInput(input))
  assert.throws(() => sheetTableAppendRowsInput({ ...target, index: 3 }))
})

test('first and interior insertion retain the header boundary, stable columns and axes while shifting the full column-band tail', () => {
  for (const index of [3, 4, 5]) {
    const model = sample(), before = cloneModel(model), result = plan(index, 'insert', 2, model), sheet = result.workbook.sheets[0], table = result.workbook.tables[0]
    assert.deepEqual(table.range, { startRow: 2, endRow: 7, startCol: 2, endCol: 4 })
    assert.deepEqual(table.columns.map(column => [column.id, column.officeColumnId]), [['input', 10], ['double', 20], ['note', 30]])
    assert.equal(sheet.cells['11:2'].value, 'tail'); assert.equal(sheet.cells['9:1'].value, 'left'); assert.equal(sheet.cells['9:5'].value, 'right')
    assert.equal(sheet.cells['0:2'].value, 'above'); assert.equal(sheet.cells['2:2'].value, 'Input'); assert.equal(sheet.cells['7:2'].value, 'TOTAL')
    assert.deepEqual(sheet.rowHeights, before.sheets[0].rowHeights); assert.deepEqual(sheet.hiddenRows, [8]); assert.equal(sheet.frozenRows, 2)
    assert.deepEqual(model, before)
  }
})

test('removing data shifts the totals and trailing content inside the table column band and contracts the filter data boundary', () => {
  const model = sample(), result = plan(3, 'remove', 1, model), sheet = result.workbook.sheets[0], table = result.workbook.tables[0]
  assert.deepEqual(table.range, { startRow: 2, endRow: 4, startCol: 2, endCol: 4 }); assert.equal(sheet.cells['3:2'].value, 20)
  assert.equal(sheet.cells['4:2'].value, 'TOTAL'); assert.equal(sheet.cells['8:2'].value, 'tail'); assert.equal(sheet.cells['9:1'].value, 'left')
  assert.equal(table.autoFilter.range.endRow, 3); assert.deepEqual(table.sortInfo, model.tables[0].sortInfo)
})

test('inserted rows receive only configured calculated columns and exclude header/totals while preserving authored styles', () => {
  const model = sample(), result = plan(4, 'insert', 2, model), sheet = result.workbook.sheets[0]
  for (const row of [4, 5]) {
    assert.equal(sheet.cells[`${row}:3`].formula, `=C${row + 1}*2`); assert.equal(sheet.cells[`${row}:3`].value, null)
    assert.equal(sheet.cells[`${row}:3`].metadata.tableCalculatedColumn.formula, `=C${row + 1}*2`)
    assert.equal(sheet.cells[`${row}:2`]?.value ?? null, null); assert.equal(sheet.cells[`${row}:4`]?.value ?? null, null)
  }
  assert.equal(sheet.cells['2:3'].formula, null); assert.equal(sheet.cells['7:3'].value, 60)
})

test('header and totals rows are excluded and deleting the final data rows retains the physical table before future insertion', () => {
  const model = sample(), empty = plan(3, 'remove', 2, model).workbook, table = empty.tables[0]
  assert.equal(table.range.endRow, 3); assert.equal(empty.sheets[0].cells['3:2'].value, 'TOTAL'); assert.deepEqual(table.autoFilter.filteredRows, [])
  assert.throws(() => plan(2, 'insert', 1, model)); assert.throws(() => plan(5, 'remove', 1, model)); assert.throws(() => plan(6, 'insert', 1, model))
  const next = plan(3, 'insert', 1, empty).workbook
  assert.equal(next.sheets[0].cells['4:2'].value, 'TOTAL'); assert.equal(next.sheets[0].cells['3:3'].formula, '=C4*2')
})

test('headerless tables accept their first data row and a headerless table without totals retains one physical row', () => {
  const model = sample(); model.tables[0].showHeaderRow = false
  assert.doesNotThrow(() => assertSheetTableRowOperation(model.tables[0], 2, 1, 'insert'))
  const inserted = plan(2, 'insert', 1, model).workbook
  assert.equal(inserted.tables[0].range.startRow, 2); assert.equal(inserted.sheets[0].cells['2:2']?.value ?? null, null)
  model.tables[0].showTotalsRow = false
  assert.throws(() => plan(2, 'remove', 4, model)); assert.equal(plan(2, 'remove', 3, model).workbook.tables[0].range.endRow, 2)
})

test('Office overflow, protected trailing cells and partial cross-band merges produce atomic failures or detached confirmations', () => {
  const model = sample(); model.sheets[0].cells['1048575:2'] = createCell(1048575, 2, 'edge')
  const before = cloneModel(model); assert.throws(() => plan(3, 'insert', 1, model)); assert.deepEqual(model, before)
  const locked = sample(); locked.sheets[0].rangeProtectionRules = [{ id: 'tail-lock', permissionId: 'tail-lock', ownerUserId: 'owner',
    allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView', ranges: [{ startRow: 9, endRow: 9, startCol: 2, endCol: 2 }] }]
  assert.throws(() => plan(3, 'insert', 1, locked), /保护/)
  const merged = sample(); merged.sheets[0].mergedRanges = [{ startRow: 9, endRow: 9, startCol: 1, endCol: 2 }]
  const detached = plan(3, 'insert', 1, merged); assert.equal(detached.requiresConfirmation, true); assert.deepEqual(merged.sheets[0].mergedRanges, detached.mergeRanges)
  assert.equal(plan(3, 'insert', 1, merged, { dismantlePartialMerges: true }).requiresConfirmation, false)
})

test('calculated formula normalization binds implicit structured columns, preserves strings/external prefixes and translates relative A1 references', () => {
  assert.equal(normalizeSheetTableCalculatedFormula('[@Input]*2+SUM([Input])+"[@Input]"', 'Orders'), '=Orders[[#This Row],[Input]]*2+SUM(Orders[Input])+"[@Input]"')
  const formula = '=Other[@Input]+[book]!Other[Input]+[book]Other[Input]+\'[book.xlsx]Data\'!Other[Input]+[@[Tax\'] rate]]'
  assert.equal(normalizeSheetTableCalculatedFormula(formula, 'Orders'), '=Other[[#This Row],[Input]]+[book]!Other[Input]+[book]Other[Input]+\'[book.xlsx]Data\'!Other[Input]+Orders[[#This Row],[Tax\'] rate]]')
  const model = sample(), table = model.tables[0]; table.columns[1].formula = '=$C4+$C$4+"C4"+[@Input]'
  fillSheetTableCalculatedColumns(model.sheets[0], table, 4, 4)
  assert.equal(model.sheets[0].cells['4:3'].formula, '=$C5+$C$4+"C4"+Orders[[#This Row],[Input]]')
})

test('the public calculated config validates identities/flags and rejects ambiguous structure or mixed config changes', () => {
  assert.equal(SHEET_TABLE_CALCULATED_COLUMN_COMMAND, 'sheet.command.set-table-config')
  assert.equal(sheetTableCalculatedColumnInput({ ...target, calculatedColumn: { columnId: 'double', formula: ' C4*3 ' } }).calculatedColumn.formula, '=C4*3')
  for (const input of [{ ...target, calculatedColumn: { columnId: 'double', formula: '=' } },
    { ...target, calculatedColumn: { columnId: 'double', formula: '=1', formulaIsArray: 1 } },
    { ...target, calculatedColumn: { columnId: 'double', formula: '=1' }, updateRange: {} },
    { ...target, calculatedColumn: { columnId: 'double', formula: '=1', extra: true } }]) assert.throws(() => sheetTableCalculatedColumnInput(input))
  assert.throws(() => prepareSheetTableCalculatedColumn(sample(), { ...target, calculatedColumn: { columnId: 'missing', formula: '=1' } }))
})

let server, api, formulaRecalculationOptions
beforeAll(async () => { formulaRecalculationOptions = await nodeComputeWorkerOptions();
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  api = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
})
afterAll(async () => { await server?.close() })
function host(model = sample()) {
  const studio = new api.OfficeStudio({ workbook: model, formulaRecalculationOptions }), book = api.FOffice.newAPI(studio).getActiveWorkbook(), sheet = book.getActiveSheet(), table = sheet.getTableById('orders')
  return { studio, book, sheet, table, model: () => studio.getWorkbookModel(model.id), history: () => { const state = studio.editor.history.units[model.id]; return { undo: state.undo.length, redo: state.redo.length } } }
}

test('row Facade commands commit one undo entry and preserve stable identities, filter visibility and save/reopen state', async () => {
  const state = host()
  try {
    const before = cloneModel(state.model()), depth = state.history()
    state.table.insertRowsAt(4, 2); await state.book.waitForCalculation()
    const after = cloneModel(state.model()); assert.equal(state.history().undo, depth.undo + 1)
    assert.deepEqual(after.tables[0].autoFilter.filteredRows, [4, 5, 6]); assert.equal(after.sheets[0].cells['4:3'].value, 0)
    const reopened = state.studio.createWorkbook({ ...state.book.save(), id: 'rows-reopened' }, false)
    assert.deepEqual(reopened.tables, after.tables); assert.deepEqual(reopened.sheets[0].cells, after.sheets[0].cells)
    state.book.undo(); assert.deepEqual(state.model().tables, before.tables); assert.deepEqual(state.model().sheets[0].cells, before.sheets[0].cells)
    state.book.redo(); assert.deepEqual(state.model().tables, after.tables); assert.deepEqual(state.model().sheets[0].cells, after.sheets[0].cells)
  } finally { state.studio.dispose() }
})

test('appending inserts immediately before totals and grows current canvas row capacity while band-external data stays in place', () => {
  const model = sample(); model.sheets[0].rowCount = 6; delete model.sheets[0].cells['9:2']; delete model.sheets[0].cells['9:1']; delete model.sheets[0].cells['9:5']
  const state = host(model)
  try {
    state.table.appendRows(2); const sheet = state.model().sheets[0]
    assert.equal(state.model().tables[0].range.endRow, 7); assert.equal(sheet.rowCount, 8)
    assert.equal(sheet.cells['7:2'].value, 'TOTAL'); assert.equal(sheet.cells['5:3'].formula, '=C6*2'); assert.equal(sheet.cells['6:3'].formula, '=C7*2')
  } finally { state.studio.dispose() }
})

test('first-data insertion and deletion preserve the calculated A1 base for a later append', () => {
  for (const action of ['insert', 'remove']) {
    const state = host()
    try {
      if (action === 'insert') state.table.insertRowsAt(3)
      else state.table.removeRowsAt(3)
      assert.equal(state.model().tables[0].columns[1].formula, '=C4*2')
      state.table.appendRows()
      const table = state.model().tables[0], last = table.range.endRow - 1
      assert.equal(state.model().sheets[0].cells[`${last}:3`].formula, `=C${last + 1}*2`)
    } finally { state.studio.dispose() }
  }
})

test('fixed Worksheet setTableColumnFormula fills data rows only and ordinary public config uses the same one-history chain', async () => {
  const state = host()
  try {
    const before = cloneModel(state.model()), history = state.history()
    assert.equal(state.sheet.setTableColumnFormula('orders', 'double', '[@Input]*3'), true); await state.book.waitForCalculation()
    const after = state.model(); assert.equal(state.history().undo, history.undo + 1)
    assert.equal(after.tables[0].columns[1].formula, '=[@Input]*3')
    assert.equal(after.sheets[0].cells['3:3'].formula, '=Orders[[#This Row],[Input]]*3'); assert.equal(after.sheets[0].cells['3:3'].value, 30)
    assert.equal(after.sheets[0].cells['4:3'].value, 60); assert.equal(after.sheets[0].cells['2:3'].value, 'Double'); assert.equal(after.sheets[0].cells['5:3'].value, 60)
    assert.equal(after.sheets[0].cells['3:2'].value, 10); assert.equal(after.sheets[0].cells['3:4'].value, 'first')
    state.book.undo(); assert.deepEqual(state.model().tables, before.tables); assert.deepEqual(state.model().sheets[0].cells, before.sheets[0].cells)
  } finally { state.studio.dispose() }
})

test('stopping future automatic fills preserves existing cells and CSE intent through later appends and internal save', () => {
  const state = host()
  try {
    state.table.setColumnFormula('double', '[@Input]*2', true)
    const filled = cloneModel(state.model().sheets[0].cells), formula = filled['3:3'].formula
    assert.deepEqual(filled['3:3'].metadata.nativeFormula, { type: 'array', formula })
    assert.equal(filled['3:3'].metadata.tableCalculatedColumn.formulaIsArray, true)
    state.table.setColumnFormula('double', '')
    assert.deepEqual(state.model().sheets[0].cells, filled); assert.equal(state.model().tables[0].columns[1].formula, '')
    state.table.appendRows(); assert.equal(state.model().sheets[0].cells['5:3']?.formula ?? null, null)
    assert.deepEqual(state.book.save().sheets[0].cells['3:3'].metadata.nativeFormula, { type: 'array', formula })
    state.book.undo(); state.book.undo(); assert.equal(state.model().tables[0].columns[1].formulaIsArray, true)
  } finally { state.studio.dispose() }
})

test('replacing an array calculated column with ordinary formulas clears exact CSE metadata and a later structural edit keeps active markers current', () => {
  const state = host()
  try {
    state.table.setColumnFormula('double', '[@Input]*2', true); state.table.insertRowsAt(3)
    const moved = state.model().sheets[0].cells['4:3']
    assert.equal(moved.metadata.nativeFormula.formula, moved.formula); assert.equal(moved.metadata.tableCalculatedColumn.formula, moved.formula)
    state.table.setColumnFormula('double', '[@Input]*3', false)
    assert.equal(state.model().sheets[0].cells['4:3'].metadata.nativeFormula, undefined); assert.equal(state.model().tables[0].columns[1].formulaIsArray, false)
  } finally { state.studio.dispose() }
})

test('public selection row commands respect contiguous table data ranges and reject headers, multiple ranges and a mismatched table', () => {
  const state = host()
  try {
    state.sheet.getRange('C4:E5').activate()
    state.studio.executeCommandSync(SHEET_TABLE_ROW_COMMANDS.insertSelection, target)
    assert.equal(state.model().tables[0].range.endRow, 7)
    state.book.undo(); state.sheet.getRange('C4:E5').activate(); state.studio.executeCommandSync(SHEET_TABLE_ROW_COMMANDS.removeSelection, target)
    assert.equal(state.model().tables[0].range.endRow, 3)
    state.book.undo(); state.sheet.getRange('C3:E3').activate(); const before = cloneModel(state.model()), history = state.history()
    assert.throws(() => state.studio.executeCommandSync(SHEET_TABLE_ROW_COMMANDS.insertSelection, target)); assert.deepEqual(state.model(), before); assert.deepEqual(state.history(), history)
    state.studio.setSelections(target.unitId, target.sheetId, [{ startRow: 3, endRow: 3, startColumn: 2, endColumn: 2 }, { startRow: 4, endRow: 4, startColumn: 2, endColumn: 2 }])
    assert.throws(() => state.studio.executeCommandSync(SHEET_TABLE_ROW_COMMANDS.removeSelection, target)); assert.deepEqual(state.model(), before)
    assert.throws(() => state.studio.executeCommandSync(SHEET_TABLE_ROW_COMMANDS.removeSelection, { ...target, tableId: 'missing' }))
  } finally { state.studio.dispose() }
})

test('stale requests, BeforeCommand parameter edits and merge cancellation never publish partial rows or an extra history entry', () => {
  const state = host()
  try {
    const before = cloneModel(state.model()), history = state.history()
    assert.throws(() => state.table.appendRows(1, { expectedRevision: state.studio.getWorkbookRevision(target.unitId) + 1 }))
    const listener = state.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === SHEET_TABLE_ROW_COMMANDS.insert) event.params.index = 4 })
    assert.throws(() => state.table.insertRowsAt(3), /参数|改变|更改/); listener.dispose()
    assert.deepEqual(state.model(), before); assert.deepEqual(state.history(), history)
    state.sheet.getRange('C4').activate()
    const selectionListener = state.studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id === SHEET_TABLE_ROW_COMMANDS.insertSelection) state.sheet.getRange('C6').activate()
    })
    assert.throws(() => state.studio.executeCommandSync(SHEET_TABLE_ROW_COMMANDS.insertSelection, target), /选区|改变|更改/)
    selectionListener.dispose(); assert.deepEqual(state.model(), before); assert.deepEqual(state.history(), history)
  } finally { state.studio.dispose() }
  const model = sample(); model.sheets[0].mergedRanges = [{ startRow: 9, endRow: 9, startCol: 1, endCol: 2 }]
  const merged = host(model)
  try {
    const before = cloneModel(merged.model()), history = merged.history()
    assert.throws(() => merged.table.appendRows(), error => error.name === 'SheetTableRowMergeConfirmationError')
    assert.deepEqual(merged.model(), before); assert.deepEqual(merged.history(), history)
    merged.table.appendRows(1, { dismantlePartialMerges: true }); assert.equal(merged.history().undo, history.undo + 1)
    merged.book.undo(); assert.deepEqual(merged.model().sheets[0].mergedRanges, before.sheets[0].mergedRanges)
  } finally { merged.studio.dispose() }
})

test('row edits reject protected cross-sheet formula dependents and calculated-column writes reject protected data cells', () => {
  const model = sample(), report = createBlankSheet('Report'); report.id = 'report'; model.sheets.push(report)
  report.cells['0:0'] = { ...createCell(0, 0, null), formula: '=Data!C4' }
  report.rangeProtectionRules = [{ id: 'dependent', permissionId: 'dependent', ownerUserId: 'owner', allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView', ranges: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }] }]
  const state = host(model)
  try { const before = cloneModel(state.model()); assert.throws(() => state.table.insertRowsAt(3), /保护/); assert.deepEqual(state.model(), before) }
  finally { state.studio.dispose() }
  const locked = sample(); locked.sheets[0].rangeProtectionRules = [{ ...report.rangeProtectionRules[0], ranges: [{ startRow: 3, endRow: 3, startCol: 3, endCol: 3 }] }]
  const guarded = host(locked)
  try { const before = cloneModel(guarded.model()); assert.throws(() => guarded.table.setColumnFormula('double', '=1'), /保护/); assert.deepEqual(guarded.model(), before) }
  finally { guarded.studio.dispose() }
})

test('STOP validation is checked on calculated fill and inserted formula cells before any history publication', () => {
  for (const action of ['configure', 'insert']) {
    const model = sample()
    model.sheets[0].dataValidations = [{ id: 'stop', type: 'custom', formula1: '=FALSE()', allowBlank: false, showErrorMessage: true,
      errorStyle: 'stop', error: '禁止计算列写入', ranges: [{ startRow: 3, endRow: 4, startCol: 3, endCol: 3 }] }]
    const state = host(model)
    try {
      const before = cloneModel(state.model()), history = state.history()
      assert.throws(() => action === 'configure' ? state.table.setColumnFormula('double', '=1') : state.table.insertRowsAt(4), /禁止计算列|验证/)
      assert.deepEqual(state.model(), before); assert.deepEqual(state.history(), history)
    } finally { state.studio.dispose() }
  }
})

test('calculated-column permission checks allow editable data columns beside protected peer columns and still require complete table visibility', async () => {
  const model = sample()
  model.sheets[0].rangeProtectionRules = [{ id: 'peer', permissionId: 'peer', ownerUserId: 'owner', allowedUserIds: [], editState: 'onlyMe',
    viewState: 'othersCanView', ranges: [{ startRow: 3, endRow: 4, startCol: 2, endCol: 2 }] }]
  const state = host(model)
  try {
    assert.equal(state.sheet.setTableColumnFormula('orders', 'double', '=5'), true); await state.book.waitForCalculation()
    assert.equal(state.model().sheets[0].cells['3:3'].value, 5); assert.equal(state.model().sheets[0].cells['3:2'].value, 10)
    const before = cloneModel(state.model()); assert.throws(() => state.table.setColumnFormula('input', '=1'), /保护/); assert.deepEqual(state.model(), before)
  } finally { state.studio.dispose() }
})

test('table context entries keep fixed insert/remove root ordering and distinguish data rows, headers, tails and stable field operations', () => {
  const options = { sheetId: 'data', canDeleteRow: true, canDeleteColumn: true, frozen: false, hasHiddenRows: false, hasHiddenColumns: false,
    rowCount: 12, columnCount: 10, selectedRanges: [{ startRow: 3, endRow: 4, startColumn: 2, endColumn: 4 }],
    table: { target, startRow: 2, endRow: 5, startCol: 2, endCol: 4, firstDataRow: 3, lastDataRow: 4, canEditRows: true, canEditColumns: true, canEdit: true } }
  const menu = createSheetContextMenuItems({ kind: 'cell', row: 3, column: 2, key: 'C4' }, options)
  const roots = menu.filter(item => item.id.startsWith('sheet.table.context-'))
  assert.deepEqual(roots.map(item => item.id), ['sheet.table.context-insert_menu-id', 'sheet.table.context-remove_menu-id'])
  assert.equal(roots[0].children[0].commandId, SHEET_TABLE_ROW_COMMANDS.insertSelection)
  assert.deepEqual(roots[0].children.map(item => item.id), ['table-row-before', 'table-column-left', 'table-row-after', 'table-column-right'])
  assert.deepEqual(roots[0].children.slice(1).map(item => [item.params.index, item.params.count]), [[2, 3], [5, 2], [5, 3]])
  assert.equal(roots[0].children[2].commandId, SHEET_TABLE_ROW_COMMANDS.insert)
  assert.equal(roots[1].children[0].disabled, false); assert.equal(roots[1].children[1].disabled, true)
  const header = createSheetContextMenuItems({ kind: 'cell', row: 2, column: 2, key: 'C3' }, { ...options, selectedRanges: [{ startRow: 2, endRow: 2, startColumn: 2, endColumn: 2 }] })
  assert.deepEqual(header.find(item => item.id === roots[0].id).children.map(item => item.id), ['table-column-left', 'table-column-right'])
  assert.deepEqual(header.find(item => item.id === roots[1].id).children.map(item => item.id), ['table-remove-columns'])
})
