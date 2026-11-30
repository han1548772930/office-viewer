import { assertWorkbookContent } from './fixtures/assert-model-snapshot.mjs'
import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { createBlankSheet, createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { DELETE_SHEET_TABLE_COMMAND, SHEET_TABLE_CONFIG_COMMAND, prepareSheetTableConfigMetadata, sheetTableConfigInput } from '../src/features/sheet-tables/sheet-table-config.ts'
import { sheetTableDataRows, sheetTableHeaderFilterVisible } from '../src/features/sheet-tables/sheet-table-filter.ts'
import { resolveSheetTableStyle, SHEET_TABLE_BUILTIN_THEMES, SHEET_TABLE_BUILTIN_THEME_NAMES } from '../src/features/sheet-tables/sheet-table-style.ts'
import { resolveSheetCellStyle } from '../src/features/sheet-workbench/sheet-style-inheritance.ts'
import { applyWorkbookTableConfigResources } from '../src/features/sheet-workbench/sheet-table-config-resources.ts'
import { workbookCommandParamsSignature } from '../src/api/workbook-command-guards.ts'

// Deferred contracts: do not execute tests, dev, type/build or Office checks in this implementation phase.
const target = { unitId: 'table-config', sheetId: 'data', tableId: 'orders' }
const range = { startRow: 2, endRow: 5, startCol: 2, endCol: 4 }
function sample() {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  workbook.id = target.unitId; workbook.activeSheetId = sheet.id = target.sheetId; sheet.name = 'Data'
  workbook.calculationMode = 'manual'; sheet.rowCount = 12; sheet.columnCount = 10
  for (const [row, values] of [['Input', 'Double', 'Note'], [10, 20, 'first'], [20, 40, 'second'], ['TOTAL', 60, 'summary']].entries()) {
    for (const [column, value] of values.entries()) sheet.cells[`${row + 2}:${column + 2}`] = createCell(row + 2, column + 2, value)
  }
  sheet.cells['9:2'] = createCell(9, 2, 'tail'); sheet.cells['9:5'] = createCell(9, 5, 'outside')
  workbook.tables = [{ id: target.tableId, name: 'Orders', sheetId: sheet.id, range: { ...range },
    columns: [{ id: 'input', name: 'Input', officeColumnId: 10 }, { id: 'double', name: 'Double', officeColumnId: 20 }, { id: 'note', name: 'Note', officeColumnId: 30 }],
    showHeaderRow: true, showTotalsRow: true, showAutoFilter: true, styleName: 'table-default-0', officeTableId: 7,
    autoFilter: { range: { ...range, endRow: 4 }, columns: { 2: { kind: 'values', selectedItems: [10] } }, filteredRows: [4] },
    sortInfo: { criteria: [{ columnId: 'double', direction: 'descending' }] } }]
  return workbook
}
function prepare(config, model = sample()) { return prepareSheetTableConfigMetadata(model, { ...target, ...config }) }
function resources(config, model = sample()) {
  const candidate = prepare(config, model); applyWorkbookTableConfigResources(candidate, model, target.tableId); return candidate
}
function lock(ranges, viewState = 'othersCanView') {
  return [{ id: 'locked', permissionId: 'locked', ownerUserId: 'owner', allowedUserIds: [], editState: 'onlyMe', viewState, ranges }]
}
const body = sheet => [3, 4, 5, 9].map(row => [2, 3, 4, 5].map(column => sheet.cells[`${row}:${column}`]?.value ?? null))

test('fixed config accepts all eight fields and canonicalizes public ranges without inventing reference geometry', () => {
  const examples = [{ name: 'Revenue' }, { theme: 'table-default-1' }, { options: { showHeader: false } }, { filterButtons: { columns: { input: false } } },
    { sortInfo: { columnIndex: 1, sortState: 'desc' } }, { calculatedColumn: { columnId: 'double', formula: ' C4*2 ' } },
    { rowColOperation: { operationType: 'insert', rowColType: 'row', index: 4, count: 1 } },
    { updateRange: { newRange: { startRow: 2, endRow: 6, startColumn: 2, endColumn: 4, rangeType: 1, startAbsoluteRefType: 3, endAbsoluteRefType: 2 } } }]
  assert.equal(SHEET_TABLE_CONFIG_COMMAND, 'sheet.command.set-table-config'); assert.equal(DELETE_SHEET_TABLE_COMMAND, 'sheet.command.delete-table')
  for (const config of examples) assert.doesNotThrow(() => sheetTableConfigInput({ ...target, ...config }))
  assert.deepEqual(sheetTableConfigInput({ ...target, ...examples.at(-1) }).updateRange.newRange, { ...range, endRow: 6 })
})

test('strict config rejects unknown fields, conflicting aliases, bad fixed flags and invalid Unicode before a candidate exists', () => {
  const invalid = [{}, { unknown: true }, { options: { showFooter: true } }, { options: { showHeader: 1 } },
    { filterButtons: { columns: { input: 'yes' } } }, { sortInfo: { columnIndex: 0, sortState: 'ascending' } },
    { name: '\ud800' }, { theme: 'bad\u0000' }, { calculatedColumn: { columnId: 'double', formula: '=\udfff' } },
    { updateRange: { newRange: { ...range, startColumn: 1 } } }, { updateRange: { newRange: { ...range, rangeType: 4 } } },
    { updateRange: { newRange: { ...range, extra: true } } }]
  for (const config of invalid) assert.throws(() => sheetTableConfigInput({ ...target, ...config }))
  assert.throws(() => sheetTableConfigInput({ ...target, subUnitId: 'other', name: 'Revenue' }))
})

test('calculated columns can combine with ordinary settings while geometry remains explicitly incompatible', () => {
  const config = { calculatedColumn: { columnId: 'double', formula: 'C4*3' }, name: 'Revenue', theme: 'table-default-2',
    options: { showHeader: false }, filterButtons: { showAutoFilter: false }, sortInfo: { columnIndex: 0, sortState: 'asc' } }
  assert.equal(sheetTableConfigInput({ ...target, ...config }).calculatedColumn.formula, '=C4*3')
  for (const geometry of [{ updateRange: { newRange: range } }, { rowColOperation: { operationType: 'insert', rowColType: 'row', index: 4, count: 1 } }]) {
    assert.throws(() => sheetTableConfigInput({ ...target, ...config, ...geometry }))
  }
})

test('renaming is case aware for display and rejects sheet, table and every scoped defined-name collision', () => {
  assert.equal(prepare({ name: 'oRders' }).tables[0].name, 'oRders')
  for (const name of ['Data', 'A1', 'R1C1', 'R', 'C', 'bad name', '1Table', 'x'.repeat(256)]) assert.throws(() => prepare({ name }))
  const model = sample(), peer = cloneModel(model.tables[0]); peer.id = 'peer'; peer.name = 'Peer'; peer.range = { startRow: 8, endRow: 9, startCol: 7, endCol: 9 }; model.tables.push(peer)
  model.metadata = { definedNames: [{ name: 'GlobalName', refersTo: '=1' }] }; model.sheets[0].metadata = { localDefinedNames: [{ name: 'LocalName', refersTo: '=1' }] }
  for (const name of ['peer', 'globalname', 'LOCALNAME']) assert.throws(() => prepare({ name }, model))
  const next = prepare({ name: 'Revenue' }, model)
  assert.deepEqual(next.tables[0].columns.map(column => [column.id, column.officeColumnId]), [['input', 10], ['double', 20], ['note', 30]])
  assert.equal(next.tables[0].officeTableId, 7)
})

test('resizing preserves absolute column intersections, retained native IDs, rich headers and all data coordinates', () => {
  const model = sample(), sheet = model.sheets[0]
  sheet.cells['2:1'] = { ...createCell(2, 1, null), richText: [{ text: 'Region', style: { bold: true } }], authoredStyle: { fill: '#123456' } }
  model.tables[0].officeSource = { partName: 'xl/tables/table1.xml', xml: '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><tableColumns><tableColumn id="99" name="Removed"/></tableColumns></table>' }
  const before = cloneModel(model), next = prepare({ updateRange: { newRange: { ...range, startCol: 1, endCol: 3, endRow: 6 } } }, model)
  assert.deepEqual(next.tables[0].columns.slice(1).map(column => column.id), ['input', 'double'])
  assert.equal(next.tables[0].columns[0].name, 'Region'); assert.equal(next.tables[0].columns[0].officeColumnId, 100)
  assert.deepEqual(next.sheets[0].cells['2:1'], before.sheets[0].cells['2:1']); assert.deepEqual(body(next.sheets[0]), body(sheet))
  assert.deepEqual(model, before)
})

test('left growth at XFD keeps old right-edge columns and header duplicates receive unique actual captions', () => {
  const model = sample(), table = model.tables[0]
  table.range = { ...range, startCol: 16381, endCol: 16383 }; table.autoFilter = null
  const next = prepare({ updateRange: { newRange: { ...table.range, startCol: 16380 } } }, model)
  assert.deepEqual(next.tables[0].columns.slice(1).map(column => column.id), ['input', 'double', 'note'])
  const duplicate = sample(); duplicate.sheets[0].cells['2:1'] = createCell(2, 1, 'Input')
  const result = prepare({ updateRange: { newRange: { ...range, startCol: 1 } } }, duplicate)
  assert.equal(result.tables[0].columns[0].name, 'Input_2'); assert.equal(result.sheets[0].cells['2:1'].value, 'Input_2')
})

test('disjoint relocation creates new stable fields and grows Canvas capacity while old cells remain present', () => {
  const model = sample(), next = prepare({ updateRange: { newRange: { startRow: 20, endRow: 23, startCol: 15, endCol: 16 } } }, model)
  assert.equal(next.sheets[0].rowCount, 24); assert.equal(next.sheets[0].columnCount, 17)
  assert.ok(next.tables[0].columns.every(column => !model.tables[0].columns.some(old => old.id === column.id)))
  assert.equal(next.sheets[0].cells['20:15'].value, next.tables[0].columns[0].name)
  assert.deepEqual(body(next.sheets[0]), body(model.sheets[0]))
})

test('new geometry rejects other tables, pivot output, merges, empty physical shapes and Office overflow atomically', () => {
  const overlapping = sample(), peer = cloneModel(overlapping.tables[0]); peer.id = 'peer'; peer.name = 'Peer'; peer.range = { ...range, startCol: 5, endCol: 7 }; overlapping.tables.push(peer)
  const pivot = sample(); pivot.pivotTables = [{ id: 'pivot', anchor: { subUnitId: 'data', row: 2, column: 5 }, outputRange: { startRow: 2, endRow: 4, startCol: 5, endCol: 6 } }]
  const merged = sample(); merged.sheets[0].mergedRanges = [{ startRow: 6, endRow: 6, startCol: 2, endCol: 3 }]
  for (const [model, newRange] of [[overlapping, { ...range, endCol: 5 }], [pivot, { ...range, endCol: 5 }], [merged, { ...range, endRow: 6 }],
    [sample(), { ...range, endRow: 2 }], [sample(), { ...range, endCol: 16384 }]]) {
    const before = cloneModel(model); assert.throws(() => prepare({ updateRange: { newRange } }, model)); assert.deepEqual(model, before)
  }
})

test('rowColOperation changes metadata only and keeps every data/tail cell on its original coordinates', () => {
  for (const operationType of ['insert', 'delete']) {
    const model = sample(), next = prepare({ rowColOperation: { operationType, rowColType: 'row', index: 3, count: 1 } }, model)
    assert.equal(next.tables[0].range.endRow, operationType === 'insert' ? 6 : 4)
    assert.deepEqual(next.sheets[0].cells, model.sheets[0].cells)
    assert.deepEqual(next.tables[0].columns, model.tables[0].columns)
  }
  assert.throws(() => prepare({ rowColOperation: { operationType: 'delete', rowColType: 'row', index: 2, count: 1 } }))
})

test('column metadata insertion preserves public JSON, supplies a fresh native identity and hydrates only its header', () => {
  const model = sample(), source = { id: 'tax', displayName: 'Tax', dataType: 'list', formula: '=1+1', formulaIsArray: true,
    totalsRowFunction: 'custom', totalsRowFormula: '=SUM(Orders[Tax])', showFilterButton: false,
    meta: { allowed: ['A', '😀'], nested: { exact: 1 } }, style: { bg: { rgb: '#112233' } } }
  const next = prepare({ rowColOperation: { operationType: 'insert', rowColType: 'column', index: 3, count: 1, columnsJson: [source] } }, model)
  const column = next.tables[0].columns[1]
  assert.equal(column.id, 'tax'); assert.equal(column.officeColumnId, 31); assert.equal(column.formula, '=1+1')
  assert.deepEqual(column.publicSource, { dataType: 'list', meta: source.meta, style: source.style }); assert.equal(column.showFilterButton, false)
  assert.equal(next.sheets[0].cells['2:3'].value, 'Tax'); assert.deepEqual(body(next.sheets[0]), body(model.sheets[0]))
  column.publicSource.meta.allowed.push('B'); assert.deepEqual(source.meta.allowed, ['A', '😀'])
})

test('column source DTO rejects ID/caption collisions, wrong types, malformed formulas, lossy JSON and sparse lists', () => {
  const base = { id: 'tax', displayName: 'Tax' }, cyclic = {}; cyclic.self = cyclic
  for (const source of [{ ...base, id: 'input' }, { ...base, displayName: 'INPUT' }, { ...base, dataType: 'integer' },
    { ...base, formula: '=' }, { ...base, meta: { bad: undefined } }, { ...base, style: { bad: Infinity } },
    { ...base, meta: { bad: '\udfff' } }, { ...base, meta: cyclic }, { ...base, extra: true }]) {
    assert.throws(() => prepare({ rowColOperation: { operationType: 'insert', rowColType: 'column', index: 3, count: 1, columnsJson: [source] } }))
  }
  assert.throws(() => sheetTableConfigInput({ ...target, rowColOperation: { operationType: 'insert', rowColType: 'column', index: 3, count: 1, columnsJson: Array(1) } }))
})

test('metadata column deletion retains rules and sort indicators by stable field instead of the old coordinate', () => {
  const model = sample(); model.tables[0].autoFilter.columns = { 3: { kind: 'values', selectedItems: [20] } }
  const next = resources({ rowColOperation: { operationType: 'delete', rowColType: 'column', index: 2, count: 1 } }, model)
  assert.deepEqual(next.tables[0].columns.map(column => column.id), ['double', 'note'])
  assert.deepEqual(next.tables[0].autoFilter.columns[2], model.tables[0].autoFilter.columns[3])
  assert.deepEqual(next.tables[0].sortInfo, model.tables[0].sortInfo); assert.deepEqual(body(next.sheets[0]), body(model.sheets[0]))
  const last = resources({ rowColOperation: { operationType: 'delete', rowColType: 'column', index: 3, count: 1 } }, model)
  assert.deepEqual(last.tables[0].sortInfo.criteria, []); assert.deepEqual(last.tables[0].autoFilter.columns, {})
})

test('showHeader changes the real data boundary and visible heading controls without removing rows or conditions', () => {
  const model = sample(), next = resources({ options: { showHeader: false }, filterButtons: { showAutoFilter: false, columns: { double: false } } }, model), table = next.tables[0]
  assert.deepEqual(sheetTableDataRows(table), { startRow: 2, endRow: 4 }); assert.equal(sheetTableHeaderFilterVisible(table, 2), false)
  assert.deepEqual(table.autoFilter.filteredRows, [2, 4]); assert.deepEqual(table.autoFilter.columns, model.tables[0].autoFilter.columns)
  assert.deepEqual(next.sheets[0].cells, model.sheets[0].cells)
  const restored = resources({ options: { showHeader: true }, filterButtons: { showAutoFilter: true, columns: { double: false } } }, next)
  assert.equal(sheetTableHeaderFilterVisible(restored.tables[0], 2), true); assert.equal(sheetTableHeaderFilterVisible(restored.tables[0], 3), false)
  assert.deepEqual(restored.tables[0].autoFilter.filteredRows, [4])
})

test('sortInfo is a relative stable-field indicator with none/explicit undefined clearing and never reorders values', () => {
  const model = sample(), next = prepare({ sortInfo: { columnIndex: 2, sortState: 'asc' } }, model)
  assert.deepEqual(next.tables[0].sortInfo.criteria, [{ columnId: 'note', direction: 'ascending' }]); assert.deepEqual(next.sheets[0].cells, model.sheets[0].cells)
  for (const sortInfo of [undefined, null, { columnIndex: 0, sortState: 'none' }]) assert.deepEqual(prepare({ sortInfo }, next).tables[0].sortInfo.criteria, [])
  assert.deepEqual(prepare({ name: 'Revenue' }, model).tables[0].sortInfo, model.tables[0].sortInfo)
  assert.notEqual(workbookCommandParamsSignature({ ...target, name: 'Revenue' }), workbookCommandParamsSignature({ ...target, name: 'Revenue', sortInfo: undefined }))
  assert.throws(() => prepare({ sortInfo: { columnIndex: 3, sortState: 'asc' } }))
})

test('six fixed themes derive actual header, stripe, physical-last-row and boundary styles without cell materialization', () => {
  assert.equal(SHEET_TABLE_BUILTIN_THEME_NAMES.length, 6)
  for (const theme of SHEET_TABLE_BUILTIN_THEME_NAMES) {
    const model = prepare({ theme }), table = model.tables[0], sheet = model.sheets[0], definition = SHEET_TABLE_BUILTIN_THEMES[theme], before = cloneModel(sheet.cells)
    assert.equal(resolveSheetTableStyle(sheet, 2, 3, model).fill, definition.headerRowStyle.fill)
    assert.equal(resolveSheetTableStyle(sheet, 3, 3, model).fill, definition.firstRowStyle.fill)
    assert.equal(resolveSheetTableStyle(sheet, 4, 3, model).fill, definition.secondRowStyle.fill)
    assert.equal(resolveSheetTableStyle(sheet, 5, 3, model).fill, definition.lastRowStyle.fill)
    assert.equal(resolveSheetTableStyle(sheet, 3, 2, model).border.left.style, 'thin')
    assert.equal(resolveSheetTableStyle(sheet, 0, 0, model), undefined)
    table.showHeaderRow = false; assert.equal(resolveSheetTableStyle(sheet, 2, 3, model).fill, definition.firstRowStyle.fill)
    table.showRowStripes = false; assert.equal(resolveSheetTableStyle(sheet, 3, 3, model).fill, undefined)
    assert.deepEqual(sheet.cells, before)
  }
})

test('custom definitions and native same-name sources survive other edits and explicit registered theme selection replaces them', () => {
  const model = sample(), table = model.tables[0]
  table.styleDefinition = { name: table.styleName, headerRowStyle: { fill: '#123456' } }
  table.nativeStyleSource = { styleXml: '<tableStyle name="table-default-0"/>', differentialFormatsXml: [] }
  assert.equal(resolveSheetTableStyle(model.sheets[0], 2, 3, model).fill, '#123456')
  const renamed = prepare({ name: 'Revenue' }, model); assert.deepEqual(renamed.tables[0].nativeStyleSource, table.nativeStyleSource)
  delete table.styleDefinition; assert.equal(resolveSheetTableStyle(model.sheets[0], 2, 3, model), undefined)
  const changed = prepare({ theme: 'table-default-0' }, model); assert.equal(changed.tables[0].nativeStyleSource, undefined)
  assert.equal(resolveSheetTableStyle(changed.sheets[0], 2, 3, changed).fill, '#6280F9')
  table.styleName = 'NativeUnknown'; const kept = prepare({ theme: 'NativeUnknown' }, model)
  assert.deepEqual(kept.tables[0].nativeStyleSource, table.nativeStyleSource)
  model.rangeThemes = { Custom: { name: 'Custom', headerRowStyle: { fill: '#abcdef' } } }
  assert.equal(resolveSheetTableStyle(model.sheets[0], 2, 3, prepare({ theme: 'Custom' }, model)).fill, '#abcdef')
  assert.throws(() => prepare({ theme: 'Unregistered' }, model))
})

test('direct formatting remains authoritative when a different table theme is chosen', () => {
  const model = sample(); model.sheets[0].cells['3:3'].authoredStyle = { fill: '#112233', font: { bold: true } }
  const next = prepare({ theme: 'table-default-5' }, model), sheet = next.sheets[0]
  const style = resolveSheetCellStyle(sheet, 3, 3, sheet.cells['3:3'], next)
  assert.equal(style.fill, '#112233'); assert.equal(style.font.bold, true)
})

test('shrinking and renaming in one config invalidates removed references and retains surviving explicit and implicit columns', () => {
  const model = sample(), sheet = model.sheets[0]
  sheet.cells['3:3'].formula = '=[@Input]+SUM(Orders[Note])+SUM(Orders[Double])+"Orders[Note]"'
  const next = resources({ name: 'Revenue', updateRange: { newRange: { ...range, endCol: 3 } } }, model)
  assert.equal(next.sheets[0].cells['3:3'].formula, '=[@Input]+SUM(#REF!)+SUM(Revenue[Double])+"Orders[Note]"')
  assert.equal(next.sheets[0].cells['9:2'].value, 'tail'); assert.equal(model.tables[0].name, 'Orders')
})

let server, api
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  api = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
})
afterAll(async () => { await server?.close() })
function host(model = sample()) {
  const studio = new api.OfficeStudio({ workbook: model }), book = api.FOffice.newAPI(studio).getActiveWorkbook(), sheet = book.getActiveSheet(), table = sheet.getTableById('orders')
  return { studio, book, sheet, table, model: () => studio.getWorkbookModel(model.id), history: () => {
    const state = studio.editor.history.units[model.id]; return { undo: state.undo.length, redo: state.redo.length }
  } }
}

test('combined config commits once and save/reopen, undo and redo retain metadata plus actual generated headers', () => {
  const state = host()
  try {
    const before = cloneModel(state.model()), depth = state.history()
    state.table.setConfig({ name: 'Revenue', theme: 'table-default-4', options: { showHeader: true }, filterButtons: { columns: { double: false } },
      updateRange: { newRange: { ...range, endCol: 5 } }, sortInfo: { columnIndex: 1, sortState: 'asc' } })
    const after = cloneModel(state.model()); assert.equal(state.history().undo, depth.undo + 1)
    assert.equal(after.tables[0].name, 'Revenue'); assert.equal(after.tables[0].columns.length, 4); assert.equal(after.sheets[0].cells['2:5'].value, after.tables[0].columns[3].name)
    const reopened = state.studio.createWorkbook({ ...state.book.save(), id: 'config-reopened' }, false)
    assert.deepEqual(reopened.tables, after.tables); assert.deepEqual(reopened.sheets[0].cells, after.sheets[0].cells)
    state.book.undo(); assertWorkbookContent(state.model(), before)
    state.book.redo(); assertWorkbookContent(state.model(), after)
  } finally { state.studio.dispose() }
})

test('fixed Worksheet configuration methods use the same command registration and missing targets return false', async () => {
  const state = host()
  try {
    let depth = state.history().undo
    assert.equal(await state.sheet.setTableName('orders', 'Revenue'), true); assert.equal(state.history().undo, ++depth)
    assert.equal(await state.sheet.setTableRange('orders', { startRow: 2, endRow: 6, startColumn: 2, endColumn: 4 }), true); assert.equal(state.history().undo, ++depth)
    assert.equal(state.sheet.setTableFilterButtons('orders', { showAutoFilter: false }), true); assert.equal(state.history().undo, ++depth)
    assert.equal(state.table.getName(), 'Revenue'); assert.equal(state.table.getStyleName(), 'table-default-0'); assert.equal(state.table.isShowHeader(), true)
    const beforeInvalid = cloneModel(state.model()); assert.throws(() => state.table.setRange({ ...range, startColumn: 1 })); assert.deepEqual(state.model(), beforeInvalid)
    assert.equal(await state.sheet.setTableName('missing', 'Missing'), false); assert.equal(await state.sheet.removeTable('missing'), false)
    assert.equal(await state.sheet.removeTable('orders'), true); assert.equal(state.history().undo, ++depth)
    assert.equal(state.sheet.getTableById('orders'), null)
  } finally { state.studio.dispose() }
})

test('mixed rename and CSE calculated configuration binds the final name and publishes exactly one history item', () => {
  const state = host()
  try {
    const depth = state.history().undo
    state.table.setConfig({ name: 'Revenue', options: { showHeader: true }, calculatedColumn: { columnId: 'double', formula: '[@Input]+SUM(Orders[Input])', formulaIsArray: true } })
    const model = state.model(), cell = model.sheets[0].cells['3:3']
    assert.equal(state.history().undo, depth + 1); assert.equal(cell.formula, '=Revenue[[#This Row],[Input]]+SUM(Revenue[Input])')
    assert.deepEqual(cell.metadata.nativeFormula, { type: 'array', formula: cell.formula }); assert.equal(cell.metadata.tableCalculatedColumn.formula, cell.formula)
    assert.equal(model.tables[0].columns[1].formula, '=[@Input]+SUM(Revenue[Input])'); assert.equal(model.sheets[0].cells['5:3'].value, 60)
  } finally { state.studio.dispose() }
})

test('calculated-only config retains precise editable-column scope while a mixed table config requires the whole table', () => {
  const model = sample(); model.sheets[0].rangeProtectionRules = lock([{ startRow: 3, endRow: 4, startCol: 2, endCol: 2 }])
  const state = host(model)
  try {
    assert.doesNotThrow(() => state.table.setColumnFormula('double', '=5'))
    assert.equal(state.model().sheets[0].cells['3:3'].formula, '=5')
    const before = cloneModel(state.model()), depth = state.history()
    assert.throws(() => state.table.setConfig({ name: 'Revenue', calculatedColumn: { columnId: 'double', formula: '=6' } }), /保护/)
    assert.deepEqual(state.model(), before); assert.deepEqual(state.history(), depth)
    assert.throws(() => state.table.setColumnFormula('input', '=1'), /保护/)
  } finally { state.studio.dispose() }
})

test('renaming and deletion reject protected formula dependents on another worksheet before history publication', () => {
  for (const action of ['rename', 'delete']) {
    const model = sample(), report = createBlankSheet('Report'); report.id = 'report'; model.sheets.push(report)
    report.cells['0:0'] = { ...createCell(0, 0, null), formula: '=SUM(Orders[Input])' }
    report.rangeProtectionRules = lock([{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }])
    const state = host(model)
    try {
      const before = cloneModel(state.model()), depth = state.history()
      assert.throws(() => action === 'rename' ? state.table.setName('Revenue') : state.table.remove(), /保护/)
      assert.deepEqual(state.model(), before); assert.deepEqual(state.history(), depth)
    } finally { state.studio.dispose() }
  }
})

test('stale content/history/user and BeforeCommand injection of own undefined sortInfo are atomic rejections', () => {
  const state = host()
  try {
    const before = cloneModel(state.model()), depth = state.history()
    for (const context of [{ expectedRevision: state.studio.getWorkbookRevision(target.unitId) + 1 },
      { expectedHistoryGeneration: state.studio.editor.history.captureSavepoint(target.unitId).generation + 1 }, { expectedUserId: 'another' }]) {
      assert.throws(() => state.table.setName('Revenue', context)); assert.deepEqual(state.model(), before)
    }
    const listener = state.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === SHEET_TABLE_CONFIG_COMMAND) event.params.sortInfo = undefined })
    try { assert.throws(() => state.table.setName('Revenue'), /参数|改变|更改/) } finally { listener.dispose() }
    assert.deepEqual(state.model(), before); assert.deepEqual(state.history(), depth)
  } finally { state.studio.dispose() }
})

test('mixed calculated settings obey STOP validation before any table metadata or undo state is committed', () => {
  const model = sample(); model.sheets[0].dataValidations = [{ id: 'stop', type: 'custom', formula1: '=FALSE()', allowBlank: false,
    showErrorMessage: true, errorStyle: 'stop', error: '禁止配置写入', ranges: [{ startRow: 3, endRow: 4, startCol: 3, endCol: 3 }] }]
  const state = host(model)
  try {
    const before = cloneModel(state.model()), depth = state.history()
    assert.throws(() => state.table.setConfig({ name: 'Revenue', calculatedColumn: { columnId: 'double', formula: '=1' } }), /禁止配置|验证/)
    assert.deepEqual(state.model(), before); assert.deepEqual(state.history(), depth)
  } finally { state.studio.dispose() }
})

test('table deletion retains cell contents, removes table filtering/styles, invalidates references and undo restores the definition once', () => {
  const model = sample(); model.sheets[0].cells['0:0'] = { ...createCell(0, 0, null), formula: '=SUM(Orders[Input])+"Orders[Input]"' }
  const state = host(model)
  try {
    const before = cloneModel(state.model()), depth = state.history(), values = body(before.sheets[0])
    assert.equal(state.table.remove(), true)
    const removed = cloneModel(state.model()); assert.equal(state.history().undo, depth.undo + 1); assert.deepEqual(removed.tables, [])
    assert.deepEqual(body(removed.sheets[0]), values); assert.equal(removed.sheets[0].cells['0:0'].formula, '=SUM(#REF!)+"Orders[Input]"')
    assert.equal(resolveSheetTableStyle(removed.sheets[0], 2, 3, removed), undefined)
    state.book.undo(); assertWorkbookContent(state.model(), before); state.book.redo(); assert.deepEqual(state.model(), removed)
  } finally { state.studio.dispose() }
})

test('rename and delete notify changed formula owners after commit without reporting a physical sheet structure edit', () => {
  const model = sample(), report = createBlankSheet('Report'); report.id = 'report'; model.sheets.push(report)
  report.cells['0:0'] = { ...createCell(0, 0, null), formula: '=SUM(Orders[Input])' }
  const state = host(model), values = [], structure = []
  const changed = state.studio.events.addEvent('SheetValueChanged', event => {
    if (event.sheetId === report.id) values.push({ event, formula: state.model().sheets.find(sheet => sheet.id === report.id).cells['0:0'].formula })
  })
  const shifted = state.studio.events.addEvent('SheetStructureChanged', event => structure.push(event))
  try {
    state.table.setName('Revenue'); state.table.remove()
    assert.deepEqual(values.map(value => value.formula), ['=SUM(Revenue[Input])', '=SUM(#REF!)'])
    assert.ok(values.every(({ event }) => event.ranges.some(range => range.startRow <= 0 && range.endRow >= 0 && range.startColumn <= 0 && range.endColumn >= 0)))
    assert.deepEqual(structure, [])
  } finally { changed.dispose(); shifted.dispose(); state.studio.dispose() }
})

test('public column source and chosen catalog style survive internal save/reopen without aliasing original objects', () => {
  const model = sample(); model.rangeThemes = { Custom: { name: 'Custom', wholeStyle: { fill: '#abcdef' } } }
  const state = host(model)
  try {
    state.table.setConfig({ theme: 'Custom', rowColOperation: { operationType: 'insert', rowColType: 'column', index: 4, count: 1,
      columnsJson: [{ id: 'tax', displayName: 'Tax', dataType: 'number', meta: { unit: 'CNY' }, style: { n: { pattern: '0.00' } } }] } })
    const saved = state.book.save(), reopened = state.studio.createWorkbook({ ...saved, id: 'public-source-reopened' }, false)
    assert.deepEqual(reopened.tables[0].columns[2].publicSource, { dataType: 'number', meta: { unit: 'CNY' }, style: { n: { pattern: '0.00' } } })
    assert.equal(resolveSheetTableStyle(reopened.sheets[0], 3, 3, reopened).fill, '#abcdef')
    reopened.tables[0].columns[2].publicSource.meta.unit = 'EUR'; assert.equal(saved.tables[0].columns[2].publicSource.meta.unit, 'CNY')
  } finally { state.studio.dispose() }
})
