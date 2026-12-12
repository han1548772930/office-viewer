import assert from 'node:assert/strict'
import { beforeAll, afterAll, test } from 'vitest'
import { createServer } from 'vite'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { setSheetCellStyleProperties } from '../src/features/sheet-workbench/sheet-style-inheritance.ts'
import { configureSheetTableFilter, refreshSheetTableFilter, sheetTableAutoFilterRange, sheetTableDataRange,
  sheetTableDataRows, sheetTableFilterSource, sheetTableHeaderFilterVisible, sheetTableSortInfo,
  SHEET_TABLE_FILTER_COMMANDS as commands } from '../src/features/sheet-tables/sheet-table-filter.ts'
import { readDataPanelValues, readDataPanelColors, readDataPanelSelectedValueKeys } from '../src/features/sheet-sort-filter/sheet-data-panel-state.ts'
import { SHEET_TABLE_FILTER_EMPTY_VALUE, sheetTableFilterText } from '../src/features/sheet-sort-filter/sheet-filter-table-text.ts'
import { sheetTableFilterHeaderControls } from '../src/features/sheet-sort-filter/sheet-filter-header.ts'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { SpreadsheetGeometry } from '../src/rendering/spreadsheet/layout.ts'

// Implementation-phase drafts: no test runner, build, dev server or browser was executed.
function sample({ header = true, totals = true, start = 2 } = {}) {
  const model = createBlankWorkbook(), sheet = model.sheets[0]
  model.id = 'table-filter'; model.activeSheetId = sheet.id = 'data'; model.calculationMode = 'manual'
  sheet.rowCount = 30; sheet.columnCount = 16; sheet.name = 'Data'
  const records = [...(header ? [['Region', 'Sales', 'ID']] : []), ['East', 30, 'a'], ['West', 10, 'b'],
    ['East', 20, 'c'], ['West', 40, 'd'], ...(totals ? [['TOTAL', 100, 'summary']] : [])]
  records.forEach((values, offset) => values.forEach((value, column) => { sheet.cells[`${start + offset}:${column + 2}`] = createCell(start + offset, column + 2, value) }))
  model.tables = [{ id: 'orders', name: 'Orders', sheetId: sheet.id, range: { startRow: start, endRow: start + records.length - 1, startCol: 2, endCol: 4 },
    columns: [{ id: 'region', name: 'Region', officeColumnId: 17 }, { id: 'sales', name: 'Sales', officeColumnId: 42 }, { id: 'record', name: 'ID', officeColumnId: 99 }],
    showHeaderRow: header, showTotalsRow: totals, styleName: 'TableStyleMedium2', officeTableId: 9, officeSheetId: 3 }]
  sheet.autoFilter = { range: { startRow: 0, endRow: 1, startCol: 8, endCol: 8 }, columns: {}, filteredRows: [] }
  return model
}
const target = { unitId: 'table-filter', sheetId: 'data', tableId: 'orders' }
const east = { kind: 'values', selectedItems: ['East'] }

test('table filters own their criteria and only hide data rows, preserving worksheet filters, titles, totals and native IDs', () => {
  const model = sample(), sheet = model.sheets[0], original = cloneModel(sheet.autoFilter), table = model.tables[0]
  configureSheetTableFilter(model, { ...target, columns: { 2: east } })
  assert.deepEqual(table.autoFilter.filteredRows, [4, 6]); assert.deepEqual(table.autoFilter.range, { startRow: 2, endRow: 6, startCol: 2, endCol: 4 })
  assert.deepEqual(sheet.autoFilter, original); assert.equal(table.officeTableId, 9)
  assert.deepEqual(table.columns.map(column => column.officeColumnId), [17, 42, 99]); assert.equal(sheet.cells['7:2'].value, 'TOTAL')
})

test('structured table conditions retain escaped wildcard literals and negated edges', () => {
  const model = sample(), sheet = model.sheets[0], table = model.tables[0]
  sheet.cells['3:2'] = createCell(3, 2, '*East')
  sheet.cells['4:2'] = createCell(4, 2, 'West~')
  configureSheetTableFilter(model, { ...target, columns: { 2: {
    kind: 'tableCondition', filterInfo: { conditionType: 'logic', compareType: 'and', expectedValue: [
      { conditionType: 'string', compareType: 'notStartsWith', expectedValue: '~*' },
      { conditionType: 'string', compareType: 'notEndsWith', expectedValue: '~~' },
    ] },
  } } })
  assert.deepEqual(table.autoFilter.filteredRows, [3, 4])
})

test('headerless first rows participate, totals-only and header-only tables retain predicates with no hidden data rows', () => {
  const model = sample({ header: false, start: 0 }), sheet = model.sheets[0], table = model.tables[0]
  configureSheetTableFilter(model, { ...target, columns: { 2: { kind: 'values', selectedItems: ['West'] } } })
  assert.deepEqual(table.autoFilter.filteredRows, [0, 2]); assert.deepEqual(sheetTableDataRange(table), { startRow: 0, endRow: 3, startCol: 2, endCol: 4 })
  table.range.endRow = 0
  assert.equal(sheetTableDataRange(table), null); refreshSheetTableFilter(sheet, table, model)
  assert.deepEqual(table.autoFilter.filteredRows, []); assert.deepEqual(table.autoFilter.columns[2].selectedItems, ['West'])
  assert.deepEqual(sheetTableAutoFilterRange(table), table.range)
  table.showHeaderRow = true; table.showTotalsRow = false
  refreshSheetTableFilter(sheet, table, model); assert.deepEqual(table.autoFilter.filteredRows, [])
})

test('table candidates ignore their current-column predicate, obey other table columns and exclude the totals row', () => {
  const model = sample(), sheet = model.sheets[0], table = model.tables[0]
  setSheetCellStyleProperties(sheet.cells['3:2'], { fill: '#ff0000' }); setSheetCellStyleProperties(sheet.cells['5:2'], { fill: '#00ff00' })
  configureSheetTableFilter(model, { ...target, columns: { 2: { kind: 'values', selectedItems: ['West'] },
    3: { kind: 'condition', operator: 'between', value: 20, secondValue: 30 } } })
  const before = cloneModel(model), source = sheetTableFilterSource(sheet, table, model), rows = sheetTableDataRows(table)
  assert.deepEqual(readDataPanelValues(source, table.autoFilter.range, 2, model, rows).map(item => item.value), ['East'])
  assert.deepEqual(readDataPanelColors(model, source, table.autoFilter.range, 2, 'fill', rows).map(item => item.value), ['#ff0000', '#00ff00'])
  assert.deepEqual(model, before)
})

test('table button visibility composes header, global and per-column flags across frozen pane geometry', () => {
  const model = sample(), table = model.tables[0]
  model.sheets[0].frozenRows = 3; model.sheets[0].frozenCols = 3
  table.columns[1].showFilterButton = false
  const view = toExcelWorkbookView(model), geometry = new SpreadsheetGeometry(view.sheets[0])
  const viewport = { width: 900, height: 400, scrollLeft: 0, scrollTop: 0, zoom: 1, headerWidth: geometry.headerWidth, headerHeight: geometry.headerHeight }
  const controls = sheetTableFilterHeaderControls(geometry, viewport, [table], () => true)
  assert.deepEqual(controls.map(control => control.column).sort((a, b) => a - b), [2, 4]); assert.ok(controls.every(control => control.tableId === table.id && control.row === 2))
  assert.equal(sheetTableHeaderFilterVisible(table, 2.5), false)
  table.showAutoFilter = false; assert.deepEqual(sheetTableFilterHeaderControls(geometry, viewport, [table], () => true), [])
  table.showAutoFilter = true; table.showHeaderRow = false
  assert.deepEqual(sheetTableFilterHeaderControls(geometry, viewport, [table], () => true), [])
})

test('sort metadata uses stable column identities and validates duplicate, sparse and out-of-table keys before publication', () => {
  const table = sample().tables[0]
  assert.deepEqual(sheetTableSortInfo(table, [{ column: 3, direction: 'descending' }, { column: 2, direction: 'ascending' }], 'en-US'), {
    criteria: [{ columnId: 'sales', direction: 'descending' }, { columnId: 'region', direction: 'ascending' }], locale: 'en-US' })
  for (const keys of [[], new Array(1), [{ column: 1, direction: 'ascending' }], [{ column: 2, direction: 'up' }],
    [{ column: 2, direction: 'ascending' }, { column: 2, direction: 'descending' }]]) assert.throws(() => sheetTableSortInfo(table, keys))
})

let server, api, panel
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  api = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
  panel = await server.ssrLoadModule('/packages/office-studio/src/api/sheet-filter-panel-commands.ts')
})
afterAll(async () => { await server?.close() })
function host(options) {
  const studio = new api.OfficeStudio({ workbook: sample(options) }), book = api.FOffice.newAPI(studio).getActiveWorkbook()
  const sheet = book.getActiveSheet(), table = sheet.getTableById('orders')
  return { studio, book, sheet, table, model: () => studio.getWorkbookModel('table-filter'), history: () => {
    const history = studio.editor.history.units['table-filter']; return { undo: history.undo.length, redo: history.redo.length }
  } }
}

test('facade getTables/getTableByCell expose detached table data and filter once through the shared history', () => {
  const state = host()
  try {
    assert.equal(state.sheet.getTables()[0].getId(), 'orders'); assert.equal(state.sheet.getTableByCell(4, 3).id, 'orders')
    assert.equal(state.sheet.getTableByCell(0, 0), undefined); assert.equal(state.sheet.getTableHandleByCell(4, 3).getId(), 'orders')
    assert.equal(state.sheet.getTableHandleByCell(0, 0), null); assert.equal(state.table.getAutoFilter(), undefined)
    const columns = state.table.getColumns(); columns[0].name = 'Mutated'; assert.equal(state.table.getColumns()[0].name, 'Region')
    const before = cloneModel(state.model().sheets[0].autoFilter), history = state.history()
    state.table.setFilterCriteria('region', east)
    assert.deepEqual(state.table.getAutoFilter().filteredRows, [4, 6]); assert.equal(state.history().undo, history.undo + 1)
    assert.deepEqual(state.model().sheets[0].autoFilter, before)
    state.book.undo(); assert.equal(state.table.getAutoFilter(), undefined)
    state.book.redo(); assert.deepEqual(state.table.getAutoFilter().filteredRows, [4, 6])
    const reopened = state.studio.createWorkbook({ ...state.book.save(), id: 'table-filter-reopened' }, false)
    assert.deepEqual(reopened.tables[0].autoFilter, state.model().tables[0].autoFilter)
  } finally { state.studio.dispose() }
})

test('the public set-table-filter column is relative, while the panel configure DTO uses absolute columns', () => {
  const state = host()
  try {
    state.studio.executeCommandSync(commands.setColumn, { ...target, column: 0, tableFilter: { filterType: 'manual', values: ['East'] } })
    assert.deepEqual(state.table.getAutoFilter().filteredRows, [4, 6]); assert.deepEqual(Object.keys(state.table.getAutoFilter().columns), ['2'])
    state.studio.executeCommandSync(commands.setColumn, { ...target, column: 1, tableFilter: {
      filterType: 'condition', filterInfo: { conditionType: 'number', compareType: 'greaterThan', expectedValue: 25 } } })
    assert.deepEqual(state.table.getAutoFilter().filteredRows, [4, 5, 6])
    state.table.clearFilter(1); assert.deepEqual(state.table.getAutoFilter().filteredRows, [4, 6])
    state.table.clearFilter(); assert.deepEqual(state.table.getAutoFilter().columns, {})
  } finally { state.studio.dispose() }
})

test('public typed record filters preserve error/number/string identities and exclusion mode', () => {
  const state = host()
  try {
    state.studio.executeCommandSync(commands.setColumn, { ...target, column: 1, tableFilter: {
      filterType: 'record', mode: 'exclude', values: [{ type: 'number', value: 10 }, { type: 'string', value: '30' }] } })
    assert.deepEqual(state.table.getAutoFilter().filteredRows, [4]); assert.equal(state.table.getAutoFilter().columns[3].recordDate1904, false)
    assert.deepEqual(state.table.getAutoFilter().columns[3].recordSelection.values, [{ type: 'number', value: 10 }, { type: 'string', value: '30' }])
  } finally { state.studio.dispose() }
})

test('public manual text keys preserve numeric/boolean/error/body coercion and distinguish explicit v:null, missing values and empty strings after reopen', () => {
  const initial = host()
  let studio
  try {
    initial.sheet.getRange('C4:C13').setValues([[30], ['30'], [true], [{ v: false, t: 'b' }], [{ v: null }], [{ s: {} }], [{ v: '' }],
      [{ v: '#DIV/0!', t: 'e' }], [{ v: 'ignored', p: { body: { dataStream: 'Body\r\n' } } }], [{ p: {} }]])
    const saved = initial.book.save(); saved.tables[0].range.endRow = 13; saved.tables[0].showTotalsRow = false
    initial.studio.dispose()
    studio = new api.OfficeStudio({ workbook: saved })
    const book = api.FOffice.newAPI(studio).getActiveWorkbook(), sheet = book.getActiveSheet(), table = sheet.getTableById('orders')
    const model = () => studio.getWorkbookModel(target.unitId), cells = () => model().sheets[0].cells
    assert.equal(sheetTableFilterText(cells()['7:2']), 'null'); assert.equal(sheetTableFilterText(cells()['8:2']), SHEET_TABLE_FILTER_EMPTY_VALUE)
    assert.equal(sheetTableFilterText(cells()['9:2']), ''); assert.equal(sheetTableFilterText(cells()['12:2']), '')
    studio.executeCommandSync(commands.setColumn, { ...target, column: 0, tableFilter: { filterType: 'manual',
      values: ['30', 'TRUE', 'null', SHEET_TABLE_FILTER_EMPTY_VALUE, '#DIV/0!', 'Body'] } })
    const filter = table.getAutoFilter()
    assert.equal(filter.columns[2].comparison, 'tableText'); assert.deepEqual(filter.filteredRows, [6, 9, 12])
    const source = sheetTableFilterSource(model().sheets[0], model().tables[0], model()), rows = sheetTableDataRows(model().tables[0])
    const candidates = readDataPanelValues(source, filter.range, 2, model(), rows)
    assert.equal(candidates.find(item => item.value === '30').count, 2)
    assert.equal(candidates.find(item => item.value === SHEET_TABLE_FILTER_EMPTY_VALUE).count, 2)
    const selected = readDataPanelSelectedValueKeys(source, filter.range, 2, candidates, filter.columns[2], model(), rows)
    assert.deepEqual(candidates.filter(item => selected.includes(item.key)).map(item => item.value), ['30', 'TRUE', 'null', SHEET_TABLE_FILTER_EMPTY_VALUE, '#DIV/0!', 'Body'])
    const reopened = studio.createWorkbook({ ...book.save(), id: 'manual-text-reopened' }, false)
    assert.equal(reopened.tables[0].autoFilter.columns[2].comparison, 'tableText')
    assert.equal(reopened.sheets[0].cells['7:2'].metadata.publicTableValueNull, true)
    sheet.getRange('C7').setValue(30); table.reapplyFilter()
    assert.deepEqual(table.getAutoFilter().filteredRows, [9, 12])
    sheet.getRange('C8').setValue(null); assert.equal(cells()['7:2'].metadata?.publicTableValueNull, undefined)
    const before = cloneModel(model().tables)
    assert.throws(() => table.setFilterCriteria(0, { kind: 'values', selectedItems: ['30'], comparison: 'tableText', recordSelection: { mode: 'include', values: [30] } }))
    assert.deepEqual(model().tables, before)
  } finally { studio?.dispose(); initial.studio.dispose() }
})

test('hiding global or column buttons preserves active rules and removing the filter clears only the target table', () => {
  const state = host()
  try {
    state.table.setFilterCriteria(0, east); const filter = state.table.getAutoFilter(), worksheet = cloneModel(state.model().sheets[0].autoFilter)
    state.table.setShowAutoFilter(false); assert.deepEqual(state.table.getAutoFilter(), filter)
    state.table.setFilterButtons({ columns: { region: false } }); assert.equal(state.table.getColumns()[0].showFilterButton, false)
    state.table.setShowAutoFilter(true); assert.deepEqual(state.table.getAutoFilter(), filter)
    state.table.removeFilter(); assert.equal(state.table.getAutoFilter(), null); assert.equal(state.table.isShowAutoFilter(), false)
    assert.deepEqual(state.model().sheets[0].autoFilter, worksheet)
    state.book.undo(); assert.deepEqual(state.table.getAutoFilter(), filter)
  } finally { state.studio.dispose() }
})

test('reapplying derives current table rows without adding history or changing undo/redo', () => {
  const state = host()
  try {
    state.table.setFilterCriteria(0, east)
    state.sheet.getRange('C5').setValue('East')
    const before = state.history(), dirty = state.model().modified
    state.table.reapplyFilter()
    assert.deepEqual(state.model().tables[0].autoFilter.filteredRows, [6]); assert.deepEqual(state.history(), before)
    assert.equal(state.model().modified, dirty)
  } finally { state.studio.dispose() }
})

test('table sorting moves complete visible data records and sort metadata in one undo step, preserving totals and outside cells', async () => {
  const state = host()
  try {
    const before = cloneModel(state.model()), history = state.history()
    await state.table.sort([{ column: 3, direction: 'ascending' }], { locale: 'en-US' })
    assert.deepEqual([3, 4, 5, 6].map(row => state.model().sheets[0].cells[`${row}:4`].value), ['b', 'c', 'a', 'd'])
    assert.deepEqual(state.model().sheets[0].cells['2:2'], before.sheets[0].cells['2:2'])
    assert.deepEqual(state.model().sheets[0].cells['7:2'], before.sheets[0].cells['7:2'])
    assert.equal(state.history().undo, history.undo + 1)
    assert.deepEqual(state.table.getSortInfo(), { criteria: [{ columnId: 'sales', direction: 'ascending' }], locale: 'en-US' })
    state.book.undo(); assert.deepEqual(state.model().sheets[0].cells, before.sheets[0].cells); assert.equal(state.table.getSortInfo(), undefined)
    state.book.redo(); assert.equal(state.table.getSortInfo().criteria[0].columnId, 'sales')
    state.table.clearSortState(); assert.deepEqual(state.table.getSortInfo(), { criteria: [] })
  } finally { state.studio.dispose() }
})

test('filtered and manually hidden table records retain their exact positions during sorting', async () => {
  const model = sample(); model.sheets[0].hiddenRows = [3]
  const studio = new api.OfficeStudio({ workbook: model }), book = api.FOffice.newAPI(studio).getActiveWorkbook(), table = book.getActiveSheet().getTableById('orders')
  try {
    table.setFilterCriteria(0, east); const before = cloneModel(studio.getWorkbookModel(model.id).sheets[0].cells)
    await table.sort([{ column: 3, direction: 'descending' }])
    for (const row of [3, 4, 6, 7]) assert.deepEqual(studio.getWorkbookModel(model.id).sheets[0].cells[`${row}:4`], before[`${row}:4`])
    assert.deepEqual(table.getAutoFilter().filteredRows, [4, 6])
  } finally { studio.dispose() }
})

test('cancelled or stale asynchronous table sorting never publishes cells, sort state or history', async () => {
  const state = host(), controller = new AbortController()
  try {
    const before = cloneModel(state.model()), history = state.history()
    controller.abort(); await assert.rejects(state.table.sort([{ column: 3, direction: 'ascending' }], { signal: controller.signal }))
    assert.deepEqual(state.model(), before); assert.deepEqual(state.history(), history)
    await assert.rejects(state.table.sort([{ column: 3, direction: 'ascending' }], {}, { expectedRevision: state.studio.getWorkbookRevision(target.unitId) - 1 }))
    assert.deepEqual(state.model(), before); assert.deepEqual(state.history(), history)
  } finally { state.studio.dispose() }
})

test('invalid criteria, column identities, permission revocation and command observer reentry leave table and history intact', () => {
  const state = host()
  try {
    const before = cloneModel(state.model()), history = state.history()
    for (const criterion of [{ kind: 'values', selectedItems: [NaN] }, { kind: 'values', selectedItems: new Array(1) },
      { kind: 'compound', join: 'xor', conditions: [{ kind: 'condition', operator: 'equals', value: 1 }] }]) {
      assert.throws(() => state.table.setFilterCriteria(0, criterion)); assert.deepEqual(state.model(), before)
    }
    assert.throws(() => state.table.setFilterCriteria('missing', east)); assert.deepEqual(state.history(), history)
    const listener = state.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === commands.setColumn) Object.defineProperty(state.studio, 'currentUserId', { configurable: true, value: 'replacement' }) })
    assert.throws(() => state.table.setFilterCriteria(0, east), /用户|工作簿|改变|更改/); listener.dispose()
    assert.deepEqual(state.model().tables, before.tables); assert.deepEqual(state.history(), history)
  } finally { state.studio.dispose() }
  const model = sample(); model.sheets[0].rangeProtectionRules = [{ id: 'locked', permissionId: 'locked', ownerUserId: 'owner', editState: 'onlyMe',
    viewState: 'othersCanView', allowedUserIds: [], ranges: [{ startRow: 7, endRow: 7, startCol: 2, endCol: 4 }] }]
  const studio = new api.OfficeStudio({ workbook: model })
  try { assert.throws(() => studio.executeCommandSync(commands.configure, { ...target, columns: { 2: east } }), /保护/) }
  finally { studio.dispose() }
})

test('before-command observers cannot redirect a table ID or rewrite its condition in place', () => {
  for (const change of ['table', 'condition']) {
    const state = host()
    try {
      const before = cloneModel(state.model()), history = state.history(), input = { ...target, columns: { 2: cloneModel(east) } }
      const listener = state.studio.events.addEvent('BeforeCommandExecute', event => {
        if (event.id !== commands.configure) return
        if (change === 'table') event.params.tableId = 'missing'
        else event.params.columns[2].selectedItems = ['West']
      })
      assert.throws(() => state.studio.executeCommandSync(commands.configure, input), /参数|改变|更改/)
      listener.dispose(); assert.deepEqual(state.model(), before); assert.deepEqual(state.history(), history)
    } finally { state.studio.dispose() }
  }
})

test('a waiting numeric table sort rejects cancellation, replaced owners and same-ID reopened workbooks', async () => {
  for (const invalidation of ['cancel', 'owner', 'replacement']) {
    const state = host(), controller = new AbortController()
    let release, started, ownerCurrent = true
    const waiting = new Promise(resolve => { release = resolve }), ready = new Promise(resolve => { started = resolve })
    const sortRows = state.studio.numericIndexService.sortRows
    state.studio.numericIndexService.sortRows = async () => { started(); return waiting }
    try {
      const before = cloneModel(state.model()), history = state.history()
      const pending = state.table.sort([{ column: 3, direction: 'ascending' }], { signal: controller.signal,
        assertCurrent: () => { if (!ownerCurrent) throw new Error('Panel owner changed') } })
      await ready
      if (invalidation === 'cancel') controller.abort()
      else if (invalidation === 'owner') ownerCurrent = false
      else { state.studio.disposeUnit(target.unitId); state.studio.createWorkbook(before) }
      release(null)
      await assert.rejects(pending)
      assert.deepEqual(state.model().sheets[0].cells, before.sheets[0].cells)
      assert.equal(state.model().tables[0].sortInfo, undefined)
      if (invalidation !== 'replacement') assert.deepEqual(state.history(), history)
      else assert.equal(state.history().undo, 0)
    } finally { state.studio.numericIndexService.sortRows = sortRows; state.studio.dispose() }
  }
})

test('the fixed table panel operation captures table ID and absolute header coordinates and rejects hidden/missing targets', () => {
  const state = host(), opened = []
  try {
    const editor = panel.registerSheetFilterPanelEditor(state.studio, target.unitId, { open: target => { opened.push(target); return true }, close: () => true, release: () => {} })
    const input = { unitId: target.unitId, subUnitId: target.sheetId, tableId: target.tableId, row: 2, col: 3 }
    const before = cloneModel(state.model()), history = state.history()
    assert.equal(editor.execute(panel.SHEET_FILTER_PANEL_COMMANDS.openTable, input), true)
    assert.equal(opened[0].tableId, 'orders'); assert.equal(opened[0].column, 3)
    assert.deepEqual(state.model(), before); assert.deepEqual(state.history(), history)
    assert.equal(editor.execute(panel.SHEET_FILTER_PANEL_COMMANDS.openTable, { ...input, row: 3 }), false)
    assert.equal(editor.execute(panel.SHEET_FILTER_PANEL_COMMANDS.openTable, { ...input, tableId: 'missing' }), false)
    state.table.setFilterButtons({ columns: { sales: false } })
    assert.equal(editor.execute(panel.SHEET_FILTER_PANEL_COMMANDS.openTable, input), false)
    editor.dispose()
  } finally { state.studio.dispose() }
})


test('table header triggers follow theme and column identity without changing filter state for sort alone', () => {
  const model = sample(), table = model.tables[0]
  table.styleDefinition = { name: 'Custom', headerRowStyle: { font: { color: '#ddeeff' }, fill: '#112233' } }
  table.sortInfo = { criteria: [{ columnId: table.columns[0].id, direction: 'descending' }] }
  const geometry = new SpreadsheetGeometry(toExcelWorkbookView(model).sheets[0])
  const viewport = { width: 900, height: 400, scrollLeft: 0, scrollTop: 0, zoom: 1.5, headerWidth: geometry.headerWidth, headerHeight: geometry.headerHeight }
  const controls = sheetTableFilterHeaderControls(geometry, viewport, [table], () => true)
  const control = controls.find(item => item.column === table.range.startCol)
  assert.equal(control.tableColumnId, table.columns[0].id)
  assert.equal(control.tableIconColor, '#ddeeff'); assert.equal(control.tableHoverColor, '#112233')
  assert.equal(control.rect.width, 24); assert.equal(control.active, false)
  table.styleDefinition = { name: 'Empty' }
  const fallback = sheetTableFilterHeaderControls(geometry, viewport, [table], () => false)[0]
  assert.equal(fallback.tableIconColor, '#fff'); assert.equal(fallback.tableHoverColor, '#202124'); assert.equal(fallback.disabled, true)
})


import { sheetTableAnchors, sheetTableCanvasMenu, sheetTableInsertHandle } from '../src/features/sheet-tables/sheet-table-canvas-controls.ts'

test('table title uses a single top gap at row zero and remains attached to the frozen cell at 150 percent', () => {
  const model = sample({ start: 0 }), sheet = toExcelWorkbookView(model).sheets[0]
  sheet.freeze = { rows: 1, columns: 3 }
  const geometry = new SpreadsheetGeometry(sheet, undefined, 0)
  const viewport = { width: 1500, height: 780, zoom: 1.5, scrollTop: 100, scrollLeft: 70 }
  const cell = geometry.cellRect(0, 2, viewport, false)
  const [anchor] = sheetTableAnchors(geometry, viewport, model.tables)
  assert.equal(cell.y, geometry.headerHeight + 48)
  assert.equal(anchor.left, cell.x); assert.equal(anchor.top + 42, cell.y); assert.equal(anchor.width, 122)
  assert.equal(geometry.hitTest(cell.x + 4, anchor.top + 1, viewport), undefined)
  assert.equal(geometry.hitTest(cell.x + 4, cell.y + 2, viewport).row, 0)
  assert.equal(new SpreadsheetGeometry(sheet).cellRect(0, 2, viewport, false).y, geometry.headerHeight)
  assert.deepEqual(sheetTableCanvasMenu.map(item => item.key), ['rename', 'range', 'theme', 'settings', 'delete'])
})

test('data-row insertion is anchored at the lower edge, skips headers and totals, and clips with scrolling', () => {
  const model = sample(), geometry = new SpreadsheetGeometry(toExcelWorkbookView(model).sheets[0], undefined, 2)
  const viewport = { width: 1300, height: 800, zoom: 1, scrollTop: 0, scrollLeft: 0 }
  const read = row => {
    const point = geometry.cellRect(row, 4, viewport, false)
    return sheetTableInsertHandle(geometry, viewport, model.tables, point.x + 5, point.y + 5)
  }
  assert.equal(read(2), undefined); assert.equal(read(7), undefined)
  const last = read(6), start = geometry.cellRect(6, 2, viewport, false)
  assert.equal(last.index, 7); assert.equal(last.size, 22); assert.equal(last.left + 11, start.x)
  assert.equal(last.top + 11, start.y + start.height)
  assert.deepEqual(sheetTableAnchors(geometry, { ...viewport, scrollTop: 500 }, model.tables), [])
})


test('top table spacing credits visible short rows and restores the original origin at the anchor height', () => {
  const model = sample({ start: 1 }), sheet = toExcelWorkbookView(model).sheets[0]
  const view = { width: 1200, height: 740, zoom: 1.5, scrollTop: 0, scrollLeft: 0 }
  for (const height of [12, 26, 27, 28, 40]) {
    const geometry = new SpreadsheetGeometry({ ...sheet, rowHeights: { 0: height }, freeze: { rows: 2, columns: 0 } }, undefined, 1)
    const tableTop = geometry.headerHeight + (height < 28 ? 32 : height) * view.zoom
    const [anchor] = sheetTableAnchors(geometry, view, model.tables)
    assert.equal(geometry.sheetOriginY, height < 28 ? height - 32 : 0)
    assert.equal(geometry.cellRect(1, 2, view, false).y, tableTop)
    assert.equal(anchor.top + 28 * view.zoom, tableTop)
    assert.equal(geometry.hitTest(anchor.left + 4, tableTop + 2, view).row, 1)
  }
})

test('row handle clips the hit box at frozen and scrolling pane edges at fractional zoom', () => {
  const model = sample(), sheet = toExcelWorkbookView(model).sheets[0]
  sheet.freeze = { rows: 4, columns: 2 }
  const geometry = new SpreadsheetGeometry(sheet, undefined, 2)
  const view = { width: 1300, height: 800, zoom: 1.5, scrollTop: 0, scrollLeft: 6 }
  const point = geometry.cellRect(3, 3, view, false)
  const handle = sheetTableInsertHandle(geometry, view, model.tables, point.x + 2, point.y + 2)
  assert.equal(handle.index, 4); assert.equal(handle.size, 33)
  assert.equal(handle.clipPath, 'inset(0px 0px 16.5px 6px)')
  assert.equal(handle.left + 6, geometry.headerWidth + geometry.frozenWidth * view.zoom)
  const hidden = { ...view, scrollLeft: 45 }
  assert.equal(sheetTableInsertHandle(geometry, hidden, model.tables, point.x, point.y + 2), undefined)
})
