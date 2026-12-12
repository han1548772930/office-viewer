import { nodeComputeWorkerOptions } from './fixtures/node-compute-worker.js'
import assert from 'node:assert/strict'
import { beforeAll, afterAll, test } from 'vitest'
import { createServer } from 'vite'
import { createBlankWorkbook, createBlankSheet, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { planSheetTableColumnCommand, sheetTableColumnCommandInput, SHEET_TABLE_COLUMN_COMMANDS } from '../src/features/sheet-tables/sheet-table-columns.ts'

// Implementation drafts only. Business tests, type/build and browsers remain deferred.
const target = { unitId: 'table-columns', sheetId: 'data', tableId: 'orders' }
function sample() {
  const model = createBlankWorkbook(), sheet = model.sheets[0]
  model.id = target.unitId; sheet.id = model.activeSheetId = 'data'; sheet.name = 'Data'; model.calculationMode = 'manual'
  sheet.rowCount = 30; sheet.columnCount = 20; sheet.columnWidths = { 3: 222 }; sheet.hiddenColumns = [8]; sheet.frozenRows = 3; sheet.frozenCols = 1
  const values = [['Region', 'Sales', 'ID'], ['East', 10, 'a'], ['West', 20, 'b'], ['TOTAL', 30, 'summary']]
  values.forEach((row, index) => row.forEach((value, offset) => { sheet.cells[`${index + 2}:${offset + 2}`] = createCell(index + 2, offset + 2, value) }))
  sheet.cells['3:7'] = createCell(3, 7, 'tail'); sheet.cells['0:3'] = createCell(0, 3, 'above'); sheet.cells['6:3'] = createCell(6, 3, 'below')
  model.tables = [{ id: 'orders', name: 'Orders', sheetId: sheet.id, range: { startRow: 2, endRow: 5, startCol: 2, endCol: 4 },
    columns: [{ id: 'region', name: 'Region', officeColumnId: 10 }, { id: 'sales', name: 'Sales', officeColumnId: 20, showFilterButton: false },
      { id: 'id', name: 'ID', officeColumnId: 30 }], showHeaderRow: true, showTotalsRow: true, styleName: 'TableStyleMedium2', officeTableId: 7,
    autoFilter: { range: { startRow: 2, endRow: 4, startCol: 2, endCol: 4 }, columns: { 3: { kind: 'tableCondition', filterInfo: { conditionType: 'number', compareType: 'above' } } }, filteredRows: [3] },
    sortInfo: { criteria: [{ columnId: 'sales', direction: 'descending' }, { columnId: 'region', direction: 'ascending' }] },
    officeSource: { partName: 'xl/tables/table7.xml', xml: '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="7" name="Orders" displayName="Orders" ref="C3:F6" headerRowCount="1" totalsRowCount="1"><tableColumns count="4"><tableColumn id="10" name="Region"/><tableColumn id="20" name="Sales"/><tableColumn id="30" name="ID"/><tableColumn id="50" name="retained-old"/></tableColumns></table>' } }]
  return model
}
function plan(index, action = 'insert', count = 1, model = sample(), extra = {}) {
  return planSheetTableColumnCommand(model, { ...target, index, count, ...extra }, action, 'local-user', 'zh-CN')
}

test('fixed public column commands validate absolute indices/count and preserve their default count', () => {
  assert.equal(SHEET_TABLE_COLUMN_COMMANDS.insert, 'sheet.command.table-insert-column-at')
  assert.equal(SHEET_TABLE_COLUMN_COMMANDS.remove, 'sheet.command.table-remove-column-at')
  assert.equal(sheetTableColumnCommandInput({ ...target, index: 2 }).count, 1)
  for (const input of [{ ...target, index: -1 }, { ...target, index: 2, count: 0 }, { ...target, index: 2, count: 1.5 },
    { ...target, index: 2, count: Infinity }, { ...target, index: 2, extra: true }]) assert.throws(() => sheetTableColumnCommandInput(input))
})

test('prepending shifts the full row-band tail and grows the table while preserving its original left boundary and axis properties', () => {
  const model = sample(), original = cloneModel(model), result = plan(2, 'insert', 1, model), sheet = result.workbook.sheets[0], table = result.workbook.tables[0]
  assert.deepEqual(table.range, { startRow: 2, endRow: 5, startCol: 2, endCol: 5 })
  assert.deepEqual(table.columns.slice(1).map(column => column.id), ['region', 'sales', 'id'])
  assert.equal(sheet.cells['3:8'].value, 'tail'); assert.equal(sheet.cells['3:2']?.value ?? null, null)
  assert.equal(sheet.cells['2:2'].value, table.columns[0].name)
  assert.equal(sheet.cells['0:3'].value, 'above'); assert.equal(sheet.cells['6:3'].value, 'below')
  assert.deepEqual(sheet.columnWidths, original.sheets[0].columnWidths); assert.deepEqual(sheet.hiddenColumns, [8]); assert.equal(sheet.frozenCols, 1)
  assert.equal(table.columns[0].officeColumnId, 51); assert.deepEqual(model, original)
})

test('appending and interior multi-column insertion retain native identity and move filters/sort keys with their original column IDs', () => {
  for (const index of [3, 5]) {
    const result = plan(index, 'insert', 2), table = result.workbook.tables[0], offset = index - 2
    assert.equal(table.range.startCol, 2); assert.equal(table.range.endCol, 6)
    assert.equal(table.columns.length, 5)
    assert.deepEqual(table.columns.slice(offset, offset + 2).map(column => column.officeColumnId), [51, 52])
    assert.equal(new Set(table.columns.map(column => column.name.toLowerCase())).size, 5)
    assert.deepEqual(table.columns.filter(column => ['region', 'sales', 'id'].includes(column.id)).map(column => column.officeColumnId), [10, 20, 30])
    const sales = table.range.startCol + table.columns.findIndex(column => column.id === 'sales')
    assert.equal(table.columns[sales - 2].showFilterButton, false); assert.equal(table.autoFilter.columns[sales].kind, 'tableCondition')
    assert.deepEqual(table.sortInfo.criteria.map(key => key.columnId), ['sales', 'region'])
    assert.equal(result.workbook.sheets[0].cells['3:9'].value, 'tail')
  }
})

test('removing a table column shifts only its row band, removes its criteria/sort key and keeps at least one stable column', () => {
  const result = plan(3, 'remove'), table = result.workbook.tables[0], sheet = result.workbook.sheets[0]
  assert.equal(table.range.startCol, 2); assert.equal(table.range.endCol, 3)
  assert.deepEqual(table.columns.map(column => column.id), ['region', 'id']); assert.equal(sheet.cells['3:3'].value, 'a')
  assert.equal(sheet.cells['3:6'].value, 'tail'); assert.deepEqual(table.autoFilter.columns, {})
  assert.deepEqual(table.sortInfo.criteria.map(key => key.columnId), ['region'])
  assert.equal(sheet.cells['0:3'].value, 'above'); assert.equal(sheet.cells['6:3'].value, 'below')
  assert.throws(() => plan(2, 'remove', 3)); assert.throws(() => plan(5, 'remove')); assert.throws(() => plan(1))
})

test('a headerless table inserts data blanks rather than a manufactured header value', () => {
  const model = sample(); model.tables[0].showHeaderRow = false
  const result = plan(2, 'insert', 1, model), table = result.workbook.tables[0]
  assert.equal(table.showHeaderRow, false); assert.equal(table.columns.length, 4)
  assert.equal(result.workbook.sheets[0].cells['2:2']?.value ?? null, null)
  assert.equal(result.workbook.sheets[0].cells['2:3'].value, 'Region')
})

test('partial trailing merges produce a detached confirmation plan and explicit dismantling remains part of the same candidate', () => {
  const model = sample(); model.sheets[0].mergedRanges = [{ startRow: 1, endRow: 3, startCol: 7, endCol: 7 }]
  delete model.sheets[0].cells['3:7']; model.sheets[0].cells['1:7'] = createCell(1, 7, 'merged')
  const before = cloneModel(model), result = plan(3, 'insert', 1, model)
  assert.equal(result.requiresConfirmation, true); assert.deepEqual(result.mergeRanges, model.sheets[0].mergedRanges)
  assert.deepEqual(model, before)
  const confirmed = plan(3, 'insert', 1, model, { dismantlePartialMerges: true })
  assert.equal(confirmed.requiresConfirmation, false); assert.deepEqual(confirmed.workbook.sheets[0].mergedRanges, [])
  assert.equal(confirmed.workbook.sheets[0].cells['1:7'].value, 'merged')
})

test('column edits reject Office overflow and protected tail ranges before touching source data', () => {
  const model = sample(), before = cloneModel(model)
  model.sheets[0].cells['3:16383'] = createCell(3, 16383, 'edge')
  assert.throws(() => plan(3, 'insert', 1, model)); assert.equal(model.sheets[0].cells['3:16383'].value, 'edge')
  const locked = sample(); locked.sheets[0].rangeProtectionRules = [{ id: 'tail-lock', permissionId: 'tail-lock', ownerUserId: 'owner',
    allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView', ranges: [{ startRow: 3, endRow: 3, startCol: 7, endCol: 7 }] }]
  const lockedBefore = cloneModel(locked)
  assert.throws(() => plan(3, 'insert', 1, locked), /保护/)
  assert.deepEqual(locked, lockedBefore); assert.deepEqual(model.tables, before.tables)
})

let server, api, formulaRecalculationOptions
beforeAll(async () => { formulaRecalculationOptions = await nodeComputeWorkerOptions();
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  api = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
})
afterAll(async () => { await server?.close() })
function host(model = sample()) {
  const studio = new api.OfficeStudio({ workbook: model, formulaRecalculationOptions }), book = api.FOffice.newAPI(studio).getActiveWorkbook(), table = book.getActiveSheet().getTableById('orders')
  return { studio, book, table, model: () => studio.getWorkbookModel(model.id), history: () => { const h = studio.editor.history.units[model.id]; return { undo: h.undo.length, redo: h.redo.length } } }
}

test('public insert/remove facade commands commit one table/history transaction and save/reopen retain native IDs and filtering', () => {
  const state = host()
  try {
    const before = cloneModel(state.model()), depth = state.history()
    state.table.insertColumnsAt(2)
    const inserted = cloneModel(state.model()), columnIds = inserted.tables[0].columns.map(column => column.id)
    assert.equal(state.history().undo, depth.undo + 1); assert.equal(inserted.tables[0].range.endCol, 5)
    state.book.undo(); assert.deepEqual(state.model().tables, before.tables); assert.deepEqual(state.model().sheets[0].cells, before.sheets[0].cells)
    state.book.redo(); assert.deepEqual(state.model().tables[0].columns.map(column => column.id), columnIds)
    const reopened = state.studio.createWorkbook({ ...state.book.save(), id: 'columns-reopened' }, false)
    assert.deepEqual(reopened.tables, state.model().tables)
    state.table.removeColumnsAt(2); assert.equal(state.history().undo, depth.undo + 2)
    assert.deepEqual(state.model().tables[0].columns.map(column => column.id), ['region', 'sales', 'id'])
  } finally { state.studio.dispose() }
})

test('automatic column deletion refreshes persisted table visibility after formula recalculation across save, undo and redo', async () => {
  const model = createBlankWorkbook(), sheet = model.sheets[0]
  model.id = target.unitId; model.calculationMode = 'automatic'; model.activeSheetId = sheet.id = 'data'; sheet.name = 'Data'
  sheet.rowCount = 5; sheet.columnCount = 5
  sheet.cells = { '0:0': createCell(0, 0, 'X'), '0:1': createCell(0, 1, 'Y'),
    '1:0': { ...createCell(1, 0, 10), formula: '=SUM(Orders[Y])', dataType: 'formula', cachedDataType: 'number' },
    '1:1': createCell(1, 1, 10) }
  model.tables = [{ id: 'orders', name: 'Orders', sheetId: sheet.id, range: { startRow: 0, endRow: 1, startCol: 0, endCol: 1 },
    columns: [{ id: 'x', name: 'X' }, { id: 'y', name: 'Y' }], showHeaderRow: true, showTotalsRow: false, styleName: 'TableStyleMedium2',
    autoFilter: { range: { startRow: 0, endRow: 1, startCol: 0, endCol: 1 }, columns: { 0: { kind: 'values', selectedItems: [10] } }, filteredRows: [] } }]
  const state = host(model)
  try {
    const before = cloneModel(state.model()), history = state.history()
    assert.deepEqual(before.tables[0].autoFilter.filteredRows, [])
    state.table.removeColumnsAt(1); await state.book.waitForCalculation()
    const after = cloneModel(state.model()), cell = after.sheets[0].cells['1:0']
    assert.equal(state.history().undo, history.undo + 1)
    assert.equal(cell.formula, '=SUM(#REF!)'); assert.equal(cell.value, '#REF!'); assert.equal(cell.cachedDataType, 'error')
    assert.deepEqual(after.tables[0].autoFilter.filteredRows, [1]); assert.equal(after.sheets[0].autoFilter, undefined)
    const saved = state.book.save()
    assert.deepEqual(saved.tables[0].autoFilter, after.tables[0].autoFilter)
    const reopened = state.studio.createWorkbook({ ...saved, id: 'columns-calculated-reopened' }, false)
    assert.equal(reopened.sheets[0].cells['1:0'].value, '#REF!'); assert.deepEqual(reopened.tables[0].autoFilter.filteredRows, [1])
    state.book.undo()
    assert.deepEqual(state.model().tables, before.tables); assert.deepEqual(state.model().sheets[0].cells, before.sheets[0].cells)
    assert.deepEqual(state.model().tables[0].autoFilter.filteredRows, [])
    state.book.redo()
    assert.deepEqual(state.model().tables, after.tables); assert.deepEqual(state.model().sheets[0].cells, after.sheets[0].cells)
    assert.deepEqual(state.book.save().tables[0].autoFilter.filteredRows, [1])
    assert.equal(state.history().undo, history.undo + 1)
  } finally { state.studio.dispose() }
})

test('cell and structured references outside the moved band are transformed together, preserving quoted literals and other table names', () => {
  const model = sample(), sheet = model.sheets[0], summary = createBlankSheet('Summary')
  summary.id = 'summary'; model.sheets.push(summary)
  summary.cells['0:0'] = { ...createCell(0, 0, null), formula: '=Data!D4+Orders[Sales]' }
  summary.cells['0:1'] = { ...createCell(0, 1, null), formula: '="Orders[Sales]"' }
  sheet.cells['3:4'].formula = '=[@Sales]*2'
  const state = host(model)
  try {
    state.table.removeColumnsAt(3)
    const changed = state.model().sheets.find(sheet => sheet.id === 'summary')
    assert.equal(changed.cells['0:0'].formula, '=Data!#REF!+#REF!')
    assert.equal(changed.cells['0:1'].formula, '="Orders[Sales]"')
    assert.equal(state.model().sheets[0].cells['3:3'].formula, '=#REF!*2')
    state.book.undo(); assert.equal(state.model().sheets[1].cells['0:0'].formula, '=Data!D4+Orders[Sales]')
  } finally { state.studio.dispose() }
})

test('public merge confirmation errors and stale or rewritten requests do not add history or publish partial columns', () => {
  const model = sample(); model.sheets[0].mergedRanges = [{ startRow: 1, endRow: 3, startCol: 7, endCol: 7 }]
  const state = host(model)
  try {
    const before = cloneModel(state.model()), history = state.history()
    assert.throws(() => state.table.insertColumnsAt(3), error => error.name === 'SheetTableColumnMergeConfirmationError' && error.ranges.length === 1)
    assert.deepEqual(state.model(), before); assert.deepEqual(state.history(), history)
    assert.throws(() => state.table.insertColumnsAt(3, 1, { expectedRevision: state.studio.getWorkbookRevision(target.unitId) + 1 }))
    assert.deepEqual(state.model(), before)
    const listener = state.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === SHEET_TABLE_COLUMN_COMMANDS.insert) event.params.index = 2 })
    assert.throws(() => state.table.insertColumnsAt(3), /参数|更改|改变/); listener.dispose()
    assert.deepEqual(state.history(), history); assert.deepEqual(state.model(), before)
    state.table.insertColumnsAt(3, 1, { dismantlePartialMerges: true }); assert.equal(state.history().undo, history.undo + 1)
    state.book.undo(); assert.deepEqual(state.model().sheets[0].mergedRanges, before.sheets[0].mergedRanges)
  } finally { state.studio.dispose() }
})

test('deleting the last table column and edits affecting protected cross-sheet dependents are atomically rejected', () => {
  const state = host()
  try {
    state.table.removeColumnsAt(2, 2); const before = cloneModel(state.model()), history = state.history()
    assert.throws(() => state.table.removeColumnsAt(2)); assert.deepEqual(state.model(), before); assert.deepEqual(state.history(), history)
  } finally { state.studio.dispose() }
  const model = sample(), summary = createBlankSheet('Summary'); summary.id = 'summary'; model.sheets.push(summary)
  summary.cells['0:0'] = { ...createCell(0, 0, null), formula: '=Data!D4' }
  summary.rangeProtectionRules = [{ id: 'dependent-lock', permissionId: 'dependent-lock', ownerUserId: 'owner', allowedUserIds: [],
    editState: 'onlyMe', viewState: 'othersCanView', ranges: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }] }]
  const locked = host(model)
  try { const before = cloneModel(locked.model()); assert.throws(() => locked.table.insertColumnsAt(3), /保护/); assert.deepEqual(locked.model(), before) }
  finally { locked.studio.dispose() }
})


test('selection column commands resolve the containing table and restore the selection together with its columns', () => {
  const state = host(), { unitId, sheetId } = target
  const select = (startColumn, endColumn) => state.studio.setSelection(unitId, sheetId,
    { unitId, sheetId, startRow: 3, endRow: 4, startColumn, endColumn, rangeType: 0 })
  try {
    select(3, 4)
    const before = cloneModel(state.model().tables), selection = state.studio.getSelectionState(unitId, sheetId), depth = state.history()
    assert.equal(state.studio.executeCommandSync(api.SHEET_TABLE_SELECTION_COLUMN_COMMANDS.insert, { unitId, subUnitId: sheetId }), true)
    assert.equal(state.model().tables[0].range.endCol, 6)
    assert.equal(state.model().tables[0].columns[3].id, 'sales')
    assert.equal(state.history().undo, depth.undo + 1)
    state.book.undo()
    assert.deepEqual(state.studio.getSelectionState(unitId, sheetId), selection)
    assert.deepEqual(state.model().tables, before)
    state.table.removeSelectedColumns()
    assert.deepEqual(state.model().tables[0].columns.map(item => item.id), ['region'])
    state.book.undo()
    select(1, 2)
    assert.equal(state.studio.executeCommandSync(api.SHEET_TABLE_SELECTION_COLUMN_COMMANDS.remove, target), false)
    select(3, 3)
    assert.throws(() => state.studio.executeCommandSync(api.SHEET_TABLE_SELECTION_COLUMN_COMMANDS.insert, { ...target, count: 2 }))
    state.table.insertSelectedColumns()
    assert.equal(state.model().tables[0].range.endCol, 5)
  } finally { state.studio.dispose() }
})
