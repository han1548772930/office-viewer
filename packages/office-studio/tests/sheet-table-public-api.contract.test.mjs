import { assertWorkbookContent } from './fixtures/assert-model-snapshot.mjs'
import { nodeComputeWorkerOptions } from './fixtures/node-compute-worker.mjs'
import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { createBlankSheet, createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { createSheetTableCommandCandidate, SHEET_TABLE_COMMANDS } from '../src/features/sheet-tables/sheet-table-create.ts'
import { normalizeSheetTableCreateOptions } from '../src/features/sheet-tables/sheet-table-creation-options.ts'
import { isSheetTablePublicName, normalizeSheetTablePublicColumn, sheetTableInfo, TableColumnFilterTypeEnum, TableConditionTypeEnum,
  TableDateCompareTypeEnum, TableNumberCompareTypeEnum, TableStringCompareTypeEnum } from '../src/features/sheet-tables/sheet-table-public-api.ts'
import { sheetTableDataRows } from '../src/features/sheet-tables/sheet-table-filter.ts'
import { resolveSheetTableStyle } from '../src/features/sheet-tables/sheet-table-style.ts'

// Drafts only. Runtime tests/dev/type/build/Office/performance are deferred.
const unitId = 'table-public', sheetId = 'data', range = { startRow: 2, endRow: 5, startColumn: 2, endColumn: 4 }
function sample() {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  workbook.id = unitId; workbook.activeSheetId = sheet.id = sheetId; sheet.name = 'Data'; sheet.rowCount = 14; sheet.columnCount = 10
  for (const [offset, values] of [['Input', 'Double', 'Note'], [10, 20, 'first'], [20, 40, 'second'], ['TOTAL', 60, 'summary']].entries()) {
    for (const [column, value] of values.entries()) sheet.cells[`${offset + 2}:${column + 2}`] = createCell(offset + 2, column + 2, value)
  }
  return workbook
}
const labels = { tablePrefix: 'Table', columnPrefix: 'Column' }
function prepare(options, workbook = sample(), extra = {}) {
  return createSheetTableCommandCandidate(workbook, sheetId, { unitId, subUnitId: sheetId, name: 'Orders', id: 'orders', range, options, ...extra }, labels)
}
const configured = { tableStyleId: 'table-default-4', showHeader: true, showFooter: true, showAutoFilter: false,
  columns: [{ id: 'units', displayName: 'Units', dataType: 'number', meta: { currency: 'CNY' }, style: { n: { pattern: '0.00' } }, totalsRowLabel: 'Total' },
    { id: 'cost', displayName: 'Cost', formula: '[@Units]*3', formulaIsArray: true, showFilterButton: false, totalsRowFunction: 'sum' }],
  filters: [{ filterType: 'manual', values: ['10'] }] }

test('all five fixed enum groups expose the documented runtime values without numeric reverse mappings', () => {
  assert.deepEqual(Object.values(TableColumnFilterTypeEnum), ['manual', 'condition', 'color', 'record'])
  assert.equal(TableConditionTypeEnum.Logic, 'logic'); assert.equal(TableNumberCompareTypeEnum.GreaterThanOrEqual, 'greaterThanOrEqual')
  assert.equal(TableStringCompareTypeEnum.StartsWith, 'startsWith'); assert.equal(TableDateCompareTypeEnum.Quarter, 'quarter')
  assert.equal(TableDateCompareTypeEnum.M12, 'm12'); assert.equal(TableDateCompareTypeEnum.Q4, 'q4')
  for (const value of [TableColumnFilterTypeEnum, TableConditionTypeEnum, TableDateCompareTypeEnum, TableNumberCompareTypeEnum, TableStringCompareTypeEnum]) assert.ok(Object.isFrozen(value))
})

test('one shared column normalizer admits full fixed metadata and rejects sparse/non-JSON source losses', () => {
  const source = configured.columns[0], column = normalizeSheetTablePublicColumn(source)
  assert.deepEqual(column.meta, source.meta); assert.deepEqual(column.style, source.style)
  column.meta.currency = 'EUR'; assert.equal(source.meta.currency, 'CNY')
  for (const raw of [{ ...source, extra: true }, { ...source, dataType: 'unknown' }, { ...source, formula: '=' }, { ...source, formulaIsArray: 1 },
    { ...source, meta: { value: Infinity } }, { ...source, id: '\ud800' }]) assert.throws(() => normalizeSheetTablePublicColumn(raw))
})

test('creation options canonicalize Date filters before candidate serialization and preserve undefined/sparse filter holes', () => {
  const date = new Date(2026, 10, 29, 12, 30), options = normalizeSheetTableCreateOptions({ filters: [undefined, { filterType: 'condition',
    filterInfo: { conditionType: 'date', compareType: 'after', expectedValue: date } }] }, 3)
  assert.equal(options.filters[0], null); assert.equal(options.filters[1].filterInfo.expectedValue, '2026-11-29T12:30:00.000')
  const filters = []; filters.length = 2; filters[1] = { filterType: 'manual', values: ['10'] }
  assert.equal(normalizeSheetTableCreateOptions({ filters }, 3).filters[0], null)
})

test('invalid options, conflicting footer aliases, over-wide arrays and non-index extra array properties reject', () => {
  const columns = [{ id: 'x', displayName: 'X' }]; columns.extra = true
  for (const options of [{ showHeader: 1 }, { showFooter: true, hasTotalRow: false }, { tableStyleId: '\ud800' }, { unknown: true },
    { columns }, { columns: new Array(1) }, { columns: Array.from({ length: 4 }, (_, i) => ({ id: String(i), displayName: String(i) })) },
    { filters: Array.from({ length: 4 }) }, { filters: [{ filterType: 'unknown' }] }]) assert.throws(() => normalizeSheetTableCreateOptions(options, 3))
})

test('default creation uses a real fixed palette, materializes unique actual headers and keeps worksheet filters independent', () => {
  const model = sample(); model.sheets[0].cells['2:3'].value = 'Input'; delete model.sheets[0].cells['2:4']
  model.sheets[0].autoFilter = { range: { startRow: 7, endRow: 9, startCol: 0, endCol: 1 }, columns: {}, filteredRows: [] }
  const before = cloneModel(model), next = prepare(undefined, model), table = next.tables[0]
  assert.equal(table.styleName, 'table-default-0'); assert.equal(resolveSheetTableStyle(next.sheets[0], 2, 2, next).fill, '#6280F9')
  assert.deepEqual(table.columns.map(column => column.name), ['Input', 'Input_2', 'Column 3'])
  assert.equal(next.sheets[0].cells['2:3'].value, 'Input_2'); assert.equal(next.sheets[0].cells['2:4'].value, 'Column 3')
  assert.deepEqual(next.sheets[0].autoFilter, before.sheets[0].autoFilter); assert.deepEqual(model, before)
})

test('complete options bind stable IDs, actual captions, data/footer boundaries, calculated arrays, totals and filters in one candidate', () => {
  const model = sample(), before = cloneModel(model), next = prepare(configured, model), table = next.tables[0], sheet = next.sheets[0]
  assert.equal(table.styleName, 'table-default-4'); assert.equal(table.showAutoFilter, false); assert.deepEqual(sheetTableDataRows(table), { startRow: 3, endRow: 4 })
  assert.deepEqual(table.columns.slice(0, 2).map(column => column.id), ['units', 'cost']); assert.equal(table.columns[1].formula, '=[@Units]*3')
  assert.equal(table.columns[1].showFilterButton, false); assert.deepEqual(table.columns[0].publicSource, { dataType: 'number', meta: { currency: 'CNY' }, style: { n: { pattern: '0.00' } } })
  assert.equal(sheet.cells['2:2'].value, 'Units'); assert.equal(sheet.cells['2:3'].value, 'Cost')
  assert.equal(sheet.cells['3:3'].formula, '=Orders[[#This Row],[Units]]*3'); assert.equal(sheet.cells['4:3'].metadata.nativeFormula.type, 'array')
  assert.equal(sheet.cells['5:2'].value, 'Total'); assert.equal(sheet.cells['5:3'].formula, '=SUBTOTAL(109,Orders[Cost])')
  assert.deepEqual(table.autoFilter.filteredRows, [4]); assert.deepEqual(model, before)
})

test('headerless one-row tables retain their first row as data, and hasTotalRow is an explicit footer alias', () => {
  const model = sample(), one = prepare({ showHeader: false }, model, { range: { startRow: 3, endRow: 3, startColumn: 2, endColumn: 4 } })
  assert.deepEqual(sheetTableDataRows(one.tables[0]), { startRow: 3, endRow: 3 }); assert.equal(one.sheets[0].cells['3:2'].value, 10)
  assert.equal(prepare({ hasTotalRow: true }).tables[0].showTotalsRow, true)
  assert.throws(() => prepare({ showHeader: true, showFooter: true }, model, { range: { startRow: 2, endRow: 2, startColumn: 2, endColumn: 4 } }))
})

test('public columns reject globally colliding identities, duplicate captions, unknown themes and overlapping pivot/merge output', () => {
  const model = prepare(undefined), before = cloneModel(model)
  for (const options of [{ columns: [{ id: model.tables[0].columns[0].id, displayName: 'New' }] },
    { columns: [{ id: 'a', displayName: 'Same' }, { id: 'b', displayName: 'same' }] }, { tableStyleId: 'Unregistered' }]) {
    assert.throws(() => prepare(options, model, { id: 'other', name: 'Other', range: { startRow: 8, endRow: 10, startColumn: 2, endColumn: 4 } }))
    assert.deepEqual(model, before)
  }
  const pivot = sample(); pivot.pivotTables = [{ id: 'pivot', anchor: { subUnitId: sheetId, row: 2, column: 2 }, outputRange: { startRow: 2, endRow: 3, startCol: 2, endCol: 4 } }]
  assert.throws(() => prepare(undefined, pivot), /透视/)
  const merged = sample(); merged.sheets[0].mergedRanges = [{ startRow: 3, endRow: 3, startCol: 2, endCol: 3 }]
  assert.throws(() => prepare(undefined, merged), /merged/)
  assert.throws(() => prepare(undefined, sample(), { range: { ...range, startCol: 1 } }), /别名/)
})

test('automatic command names avoid worksheet, global and every worksheet-local defined name', () => {
  const model = sample(), peer = createBlankSheet('Table1'); peer.id = 'peer'; model.sheets.push(peer)
  model.metadata = { definedNames: [{ name: 'Table2', refersTo: '=1' }] }; peer.metadata = { localDefinedNames: [{ name: 'Table3', refersTo: '=1' }] }
  assert.equal(prepare(undefined, model, { name: 'bad name' }).tables[0].name, 'Table4')
  for (const name of ['Data', 'data', 'A1', 'ZZZ999999999', 'R1C1', 'R', 'C', 'bad name']) assert.equal(isSheetTablePublicName(model, name), false)
  assert.equal(isSheetTablePublicName(model, 'Orders'), true)
})

test('fixed table info returns detached public ranges, stable field JSON, flags and defaults', () => {
  const model = prepare(configured), info = sheetTableInfo(model.tables[0], unitId)
  assert.deepEqual(info.range, range); assert.equal(info.unitId, unitId); assert.equal(info.subUnitId, sheetId); assert.equal(info.showAutoFilter, false)
  assert.equal(info.columns[0].dataType, 'number'); assert.equal(info.columns[2].formula, ''); assert.equal(info.columns[2].showFilterButton, true)
  assert.deepEqual(info.meta, {}); info.columns[0].meta.currency = 'EUR'; info.range.endRow = 99
  assert.equal(model.tables[0].columns[0].publicSource.meta.currency, 'CNY'); assert.equal(model.tables[0].range.endRow, 5)
})

test('large initial calculated columns fail the content/history materialization budget before allocating a partial candidate', () => {
  const model = sample(); model.sheets[0].rowCount = 1_048_576; const before = cloneModel(model)
  assert.throws(() => prepare({ columns: [{ id: 'calc', displayName: 'Calc', formula: '=1+1' }] }, model,
    { range: { startRow: 0, endRow: 500_000, startColumn: 0, endColumn: 0 } }), /TABLE_CREATE_MEMORY_LIMIT/)
  assert.deepEqual(model, before)
})

let server, api, formulaRecalculationOptions
beforeAll(async () => { formulaRecalculationOptions = await nodeComputeWorkerOptions();
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  api = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
})
afterAll(async () => { await server?.close() })
function host(workbook = sample()) {
  const studio = new api.OfficeStudio({ workbook, formulaRecalculationOptions }), root = api.FOffice.newAPI(studio), book = root.getActiveWorkbook(), sheet = book.getActiveSheet()
  return { root, studio, book, sheet, model: () => studio.getWorkbookModel(unitId), depth: () => {
    const state = studio.editor.history.units[unitId]; return { undo: state.undo.length, redo: state.redo.length }
  } }
}

test('root Enum exposes all fixed table filter groups without requiring caller literal strings', () => {
  const state = host()
  try {
    assert.equal(state.root.Enum.TableColumnFilterTypeEnum.condition, 'condition'); assert.equal(state.root.Enum.TableConditionTypeEnum.Number, 'number')
    assert.equal(state.root.Enum.TableNumberCompareTypeEnum.GreaterThan, 'greaterThan'); assert.equal(state.root.Enum.TableStringCompareTypeEnum.Contains, 'contains')
    assert.equal(state.root.Enum.TableDateCompareTypeEnum.YearToDate, 'yearToDate')
  } finally { state.studio.dispose() }
})

test('Workbook/Worksheet public creation commits headers, formulas, filters and style once, with complete internal reopening and undo/redo', async () => {
  const state = host()
  try {
    const before = cloneModel(state.model()), depth = state.depth()
    assert.equal(await state.book.addTable(sheetId, 'Orders', range, 'orders', configured), 'orders'); await state.book.waitForCalculation()
    const after = cloneModel(state.model()); assert.equal(state.depth().undo, depth.undo + 1)
    assert.equal(after.sheets[0].cells['3:3'].value, 30); assert.equal(after.sheets[0].cells['5:3'].value, 30)
    assert.equal(state.book.getTableInfo('orders').columns[0].id, 'units')
    const reopened = state.studio.createWorkbook({ ...state.book.save(), id: 'table-public-reopened' }, false)
    assert.deepEqual(reopened.tables, after.tables); assert.deepEqual(reopened.sheets[0].cells, after.sheets[0].cells)
    state.book.undo(); assertWorkbookContent(state.model(), before); state.book.redo(); assertWorkbookContent(state.model(), after)
  } finally { state.studio.dispose() }
})

test('invalid Facade names fail before dispatch, while a command duplicate name yields the actual newly allocated ID', async () => {
  const state = host(), commands = [], listener = state.studio.events.addEvent('BeforeCommandExecute', event => commands.push(event.id))
  try {
    const depth = state.depth(); assert.equal(state.sheet.addTable('bad name', range), false); assert.equal(await state.book.addTable(sheetId, 'Data', range), undefined)
    assert.deepEqual(commands, []); assert.deepEqual(state.depth(), depth)
    assert.equal(await state.book.addTable(sheetId, 'Orders', range, 'orders'), 'orders')
    const createdCommands = commands.length; assert.equal(state.sheet.setTableName('orders', 'bad name'), false); assert.equal(commands.length, createdCommands)
    const actual = await state.book.addTable(sheetId, 'Orders', { startRow: 8, endRow: 10, startColumn: 2, endColumn: 4 })
    assert.notEqual(actual, 'orders'); assert.equal(state.book.getTableInfo(actual).name, 'Table2')
  } finally { listener.dispose(); state.studio.dispose() }
})

test('info/list/by-name/by-cell use fixed DTO returns and the separate handle keeps local fluent methods', async () => {
  const state = host()
  try {
    await state.sheet.addTable('Orders', range, 'orders')
    const depth = state.depth(), info = state.book.getTableInfo('orders')
    assert.deepEqual(state.book.getTableList(), [info]); assert.deepEqual(state.book.getTableInfoByName('Orders'), info)
    assert.equal(state.book.getTableInfoByName('orders'), undefined); assert.deepEqual(state.sheet.getSubTableInfos(), [info])
    assert.deepEqual(state.sheet.getTableByCell(3, 3), info); assert.equal(state.sheet.getTableByCell(0, 0), undefined)
    assert.equal(state.sheet.getTableHandleByCell(3, 3).getId(), 'orders'); assert.equal(state.sheet.getTableHandleByCell(0, 0), null)
    info.columns[0].displayName = 'Detached'; assert.equal(state.book.getTableInfo('orders').columns[0].displayName, 'Input'); assert.deepEqual(state.depth(), depth)
  } finally { state.studio.dispose() }
})

test('fixed setTableFilter/resetFilter and Workbook clear/undefined retain another table filter and direct button configuration', async () => {
  const state = host()
  try {
    await state.sheet.addTable('Orders', range, 'orders', { showFooter: true, showAutoFilter: false, columns: [{ id: 'input', displayName: 'Input', showFilterButton: false }] })
    const depth = state.depth().undo
    await state.book.setTableFilter('orders', 0, { filterType: state.root.Enum.TableColumnFilterTypeEnum.condition,
      filterInfo: { conditionType: state.root.Enum.TableConditionTypeEnum.Number, compareType: state.root.Enum.TableNumberCompareTypeEnum.GreaterThan, expectedValue: 10 } })
    assert.deepEqual(state.model().tables[0].autoFilter.filteredRows, [3]); assert.equal(state.model().tables[0].showAutoFilter, false)
    await state.sheet.setTableFilter('orders', 1, { filterType: 'manual', values: ['40'] })
    await state.sheet.resetFilter('orders', 0); assert.deepEqual(state.model().tables[0].autoFilter.filteredRows, [3])
    assert.equal(state.model().tables[0].columns[0].showFilterButton, false)
    await state.book.setTableFilter('orders', 1, undefined); assert.deepEqual(state.model().tables[0].autoFilter.filteredRows, [])
    assert.equal(state.depth().undo, depth + 4); assert.equal(await state.book.setTableFilter('missing', 0, undefined), false)
  } finally { state.studio.dispose() }
})

test('Workbook removal uses the fixed table deletion transaction and missing targets return false', async () => {
  const state = host()
  try {
    await state.sheet.addTable('Orders', range, 'orders'); const before = cloneModel(state.model()), depth = state.depth()
    assert.equal(await state.book.removeTable('missing'), false); assert.equal(await state.book.removeTable('orders'), true)
    assert.deepEqual(state.model().tables, []); assert.equal(state.depth().undo, depth.undo + 1)
    state.book.undo(); assertWorkbookContent(state.model(), before)
  } finally { state.studio.dispose() }
})

test('initial formula/header writes obey STOP validation and source protection before adding any table resource', async () => {
  for (const kind of ['validation', 'protection']) {
    const model = sample(), sheet = model.sheets[0]
    if (kind === 'validation') sheet.dataValidations = [{ id: 'stop', type: 'custom', formula1: '=FALSE()', allowBlank: false, showErrorMessage: true, errorStyle: 'stop',
      ranges: [{ startRow: 3, endRow: 4, startCol: 3, endCol: 3 }] }]
    else sheet.rangeProtectionRules = [{ id: 'locked', permissionId: 'locked', ownerUserId: 'owner', allowedUserIds: [], viewState: 'othersCanView', editState: 'onlyMe',
      ranges: [{ startRow: 2, endRow: 5, startCol: 2, endCol: 4 }] }]
    const state = host(model)
    try {
      const before = cloneModel(state.model()), depth = state.depth()
      await assert.rejects(Promise.resolve(state.sheet.addTable('Orders', range, 'orders', configured)), /验证|保护|权限/)
      assert.deepEqual(state.model(), before); assert.deepEqual(state.depth(), depth)
    } finally { state.studio.dispose() }
  }
})

test('BeforeCommand options mutation and stale history/user reject raw creation without a partial header or formula write', async () => {
  const state = host()
  try {
    const before = cloneModel(state.model()), depth = state.depth()
    const listener = state.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === SHEET_TABLE_COMMANDS.add) event.params.options.showFooter = false })
    try { await assert.rejects(Promise.resolve(state.sheet.addTable('Orders', range, 'orders', cloneModel(configured))), /参数|改变|更改/) } finally { listener.dispose() }
    for (const context of [{ expectedHistoryGeneration: state.studio.editor.history.captureSavepoint(unitId).generation + 1 }, { expectedUserId: 'another' }]) {
      assert.throws(() => state.studio.executeCommandSync(SHEET_TABLE_COMMANDS.add, { unitId, sheetId, id: 'orders', name: 'Orders', range, options: configured, ...context }))
    }
    assert.deepEqual(state.model(), before); assert.deepEqual(state.depth(), depth)
  } finally { state.studio.dispose() }
})

test('read-only info APIs respect table View permissions without adding any history entries', async () => {
  const state = host()
  try {
    await state.sheet.addTable('Orders', range, 'orders')
    state.studio.getWorkbookModel(unitId).sheets[0].rangeProtectionRules = [{ id: 'private', permissionId: 'private', ownerUserId: 'owner', allowedUserIds: [],
      viewState: 'noOneElseCanView', editState: 'onlyMe', ranges: [{ startRow: 2, endRow: 5, startCol: 2, endCol: 4 }] }]
    const depth = state.depth()
    for (const read of [() => state.book.getTableInfo('orders'), () => state.book.getTableList(), () => state.sheet.getSubTableInfos(), () => state.sheet.getTableByCell(3, 3)]) assert.throws(read, /查看|权限|保护/)
    assert.deepEqual(state.depth(), depth)
  } finally { state.studio.dispose() }
})
