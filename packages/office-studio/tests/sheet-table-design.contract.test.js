import { assertWorkbookContent } from './fixtures/assert-model-snapshot.js'
import { nodeComputeWorkerOptions } from './fixtures/node-compute-worker.js'
import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { createBlankSheet, createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { SHEET_TABLE_DESIGN_COMMAND, planSheetTableDesignCommand, sheetTableDesignInput, sheetTableDesignPrimary } from '../src/features/sheet-tables/sheet-table-design.ts'
import { SheetTableRowMergeConfirmationError } from '../src/features/sheet-tables/sheet-table-rows.ts'
import { resolveSheetTableStyle, sheetTableColumnOptionStyle } from '../src/features/sheet-tables/sheet-table-style.ts'
import { SHEET_TABLE_TOTALS_FUNCTIONS, fillSheetTableTotalsRow } from '../src/features/sheet-tables/sheet-table-totals.ts'

// Deferred drafts only: no tests/type/build/WASM/dev/browser/Office/benchmarks run in implementation.
const target = { unitId: 'table-design', sheetId: 'data', tableId: 'orders' }
const range = { startRow: 2, endRow: 4, startCol: 2, endCol: 4 }
function sample(totals = false) {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  workbook.id = target.unitId; workbook.activeSheetId = sheet.id = target.sheetId; sheet.name = 'Data'; sheet.rowCount = 16; sheet.columnCount = 10
  for (const [offset, values] of [['Amount', 'Double', 'Note'], [10, 20, 'first'], [20, 40, 'second']].entries()) {
    for (const [column, value] of values.entries()) sheet.cells[`${offset + 2}:${column + 2}`] = createCell(offset + 2, column + 2, value)
  }
  sheet.cells['5:2'] = createCell(5, 2, 'near tail'); sheet.cells['5:5'] = createCell(5, 5, 'outside band'); sheet.cells['9:2'] = createCell(9, 2, 'far tail')
  workbook.tables = [{ id: 'orders', name: 'Orders', sheetId: sheet.id, range: { ...range }, columns: [{ id: 'amount', name: 'Amount' },
    { id: 'double', name: 'Double', formula: '=[@Amount]*2' }, { id: 'note', name: 'Note' }], showHeaderRow: true, showTotalsRow: false,
    styleName: 'table-default-0', showAutoFilter: true, meta: { owner: { team: 'finance' } },
    autoFilter: { range: { ...range }, columns: {}, filteredRows: [] } }]
  return totals ? planSheetTableDesignCommand(workbook, { ...target, showTotalsRow: true, totalsColumns: [{ columnId: 'double', function: 'sum' }] }, 'local-user').workbook : workbook
}
const plan = (fields, workbook = sample()) => planSheetTableDesignCommand(workbook, { ...target, ...fields }, 'local-user')

test('independent design DTO normalizes combined settings and total functions without changing fixed set-table-config fields', () => {
  assert.equal(SHEET_TABLE_DESIGN_COMMAND, 'sheet.command.set-table-design')
  const input = sheetTableDesignInput({ ...target, showTotalsRow: true, showFirstColumn: false, settings: { options: { showHeader: false },
    filterButtons: { showAutoFilter: false }, calculatedColumn: { columnId: 'double', formula: ' 1+1 ' } },
    totalsColumns: [{ columnId: 'double', function: 'custom', formula: ' SUM(Orders[Amount]) ' }] })
  assert.equal(input.settings.calculatedColumn.formula, '=1+1'); assert.equal(input.totalsColumns[0].formula, '=SUM(Orders[Amount])')
  assert.equal(input.showFirstColumn, false); assert.equal(SHEET_TABLE_TOTALS_FUNCTIONS.length, 10)
})

test('unknown fields, bad flag types, empty custom formulas, duplicate fields and mixed total label/formula choices reject', () => {
  for (const input of [{}, { unknown: true }, { showTotalsRow: 1 }, { settings: { theme: 'table-default-1' } }, { totalsColumns: new Array(1) },
    { totalsColumns: [{ columnId: 'double', function: 'custom', formula: '' }] }, { totalsColumns: [{ columnId: 'double', function: 'sum', formula: '=1' }] },
    { totalsColumns: [{ columnId: 'double', function: 'sum', label: 'text' }] }, { totalsColumns: [{ columnId: 'double', function: 'unknown' }] },
    { totalsColumns: [{ columnId: 'double', function: 'sum' }, { columnId: 'double', function: 'none' }] }]) assert.throws(() => sheetTableDesignInput({ ...target, ...input }))
})

test('showing totals inserts the real column band, preserves data and shifts both adjacent and distant tail while outside columns stay put', () => {
  const workbook = sample(), before = structuredClone(workbook), result = plan({ showTotalsRow: true, totalsColumns: [{ columnId: 'double', function: 'sum' }] }, workbook)
  const table = result.workbook.tables[0], sheet = result.workbook.sheets[0]
  assert.equal(table.range.endRow, 5); assert.equal(table.showTotalsRow, true); assert.equal(result.edits.length, 1)
  assert.equal(sheet.cells['3:2'].value, 10); assert.equal(sheet.cells['4:2'].value, 20)
  assert.equal(sheet.cells['5:2'].value, null); assert.equal(sheet.cells['5:3'].formula, '=SUBTOTAL(109,Orders[Double])')
  assert.equal(sheet.cells['5:4'].formula, null); assert.equal(sheet.cells['6:2'].value, 'near tail'); assert.equal(sheet.cells['10:2'].value, 'far tail')
  assert.equal(sheet.cells['5:5'].value, 'outside band'); assert.equal(sheet.cells['5:3'].metadata?.tableCalculatedColumn, undefined)
  assert.deepEqual(table.meta, workbook.tables[0].meta); assert.deepEqual(workbook, before)
})

test('hiding totals physically removes only the footer band and restores saved aggregate settings on a later show', () => {
  const shown = sample(true), before = structuredClone(shown), hidden = plan({ showTotalsRow: false }, shown).workbook
  assert.equal(hidden.tables[0].range.endRow, 4); assert.equal(hidden.tables[0].showTotalsRow, false)
  assert.equal(hidden.sheets[0].cells['5:2'].value, 'near tail'); assert.equal(hidden.sheets[0].cells['9:2'].value, 'far tail')
  assert.equal(hidden.tables[0].columns[1].totalsRowFunction, 'sum'); assert.deepEqual(shown, before)
  const again = plan({ showTotalsRow: true }, hidden).workbook
  assert.equal(again.sheets[0].cells['5:3'].formula, '=SUBTOTAL(109,Orders[Double])'); assert.equal(again.sheets[0].cells['6:2'].value, 'near tail')
})

test('headerless totals-only tables keep a minimum blank data row via insertion then deletion rather than reclassifying old totals as data', () => {
  const workbook = sample(), sheet = workbook.sheets[0], table = workbook.tables[0]
  table.range = { startRow: 2, endRow: 2, startCol: 2, endCol: 2 }; table.columns = [{ id: 'amount', name: 'Amount', totalsRowLabel: 'Total' }]
  table.showHeaderRow = false; table.showTotalsRow = true; table.autoFilter = null; sheet.cells['2:2'].value = 'Total'
  const result = plan({ showTotalsRow: false }, workbook)
  assert.equal(result.edits.length, 2); assert.equal(result.workbook.tables[0].showTotalsRow, false)
  assert.deepEqual(result.workbook.tables[0].range, table.range); assert.equal(result.workbook.sheets[0].cells['2:2']?.value ?? null, null)
})

test('header/filter/calculated settings and totals geometry prepare together against the final real data boundary', () => {
  const result = plan({ showTotalsRow: true, showRowStripes: false, settings: { options: { showHeader: false }, filterButtons: { showAutoFilter: false, columns: { double: false } },
    calculatedColumn: { columnId: 'double', formula: '=1+1', formulaIsArray: true } }, totalsColumns: [{ columnId: 'double', function: 'countNums' }] })
  const table = result.workbook.tables[0], sheet = result.workbook.sheets[0]
  assert.equal(table.showHeaderRow, false); assert.equal(table.showAutoFilter, false); assert.equal(table.columns[1].showFilterButton, false)
  for (const row of [2, 3, 4]) assert.equal(sheet.cells[`${row}:3`].formula, '=1+1')
  assert.equal(sheet.cells['5:3'].formula, '=SUBTOTAL(102,Orders[Double])'); assert.equal(sheet.cells['5:3'].metadata?.tableCalculatedColumn, undefined)
})

test('all eight built-in aggregates use real SUBTOTAL function codes and custom labels/formulas clear stale native metadata fields', () => {
  const codes = { average: 101, countNums: 102, count: 103, max: 104, min: 105, stdDev: 107, sum: 109, var: 110 }
  for (const [func, code] of Object.entries(codes)) {
    const result = plan({ totalsColumns: [{ columnId: 'double', function: func }] }, sample(true)).workbook
    assert.equal(result.sheets[0].cells['5:3'].formula, `=SUBTOTAL(${code},Orders[Double])`)
    assert.equal(result.tables[0].columns[1].totalsRowFormula, null); assert.equal(result.tables[0].columns[1].totalsRowLabel, null)
  }
  const custom = plan({ totalsColumns: [{ columnId: 'double', function: 'custom', formula: 'SUM(Orders[Amount])+1' }] }, sample(true)).workbook
  assert.equal(custom.sheets[0].cells['5:3'].formula, '=SUM(Orders[Amount])+1')
  const label = plan({ totalsColumns: [{ columnId: 'double', function: 'none', label: '=text' }] }, custom).workbook
  assert.equal(label.sheets[0].cells['5:3'].value, '=text'); assert.equal(label.sheets[0].cells['5:3'].formula, null)
})

test('column stripe fallback is only for missing sections, including an explicit-null blocker', () => {
  const workbook = sample(), table = workbook.tables[0], sheet = workbook.sheets[0]
  table.styleDefinition = { name: 'Custom', firstRowStyle: { fill: '#112233' }, secondRowStyle: { fill: '#445566' } }; table.showRowStripes = false; table.showColumnStripes = true
  assert.equal(resolveSheetTableStyle(sheet, 3, 2, workbook).fill, '#445566'); assert.equal(resolveSheetTableStyle(sheet, 3, 3, workbook).fill, '#112233')
  table.styleDefinition.firstColumnStyle = null; assert.equal(resolveSheetTableStyle(sheet, 3, 3, workbook).fill, undefined)
  table.styleDefinition.secondColumnStyle = { fill: '#abcdef' }; assert.equal(resolveSheetTableStyle(sheet, 3, 2, workbook).fill, '#abcdef')
})

test('first/last column choices preserve borders, retain absent semantics, add default bold and honor an explicit theme false', () => {
  const section = { fill: '#112233', font: { bold: false, color: '#abcdef' }, border: { left: { style: 'thin', color: '#010203' } } }
  assert.deepEqual(sheetTableColumnOptionStyle(section, undefined), section)
  assert.deepEqual(sheetTableColumnOptionStyle(section, false), { border: section.border })
  assert.equal(sheetTableColumnOptionStyle(section, true).font.bold, false); assert.equal(sheetTableColumnOptionStyle(undefined, true).font.bold, true)
  const workbook = sample(); workbook.tables[0].styleDefinition = { name: 'Custom', headerColumnStyle: section, lastColumnStyle: { fill: '#fedcba', border: { right: { style: 'thin' } } } }
  workbook.tables[0].showFirstColumn = false; workbook.tables[0].showLastColumn = true
  assert.equal(resolveSheetTableStyle(workbook.sheets[0], 3, 2, workbook).fill, undefined)
  assert.equal(resolveSheetTableStyle(workbook.sheets[0], 3, 2, workbook).border.left.style, 'thin')
  assert.equal(resolveSheetTableStyle(workbook.sheets[0], 3, 4, workbook).font.bold, true)
})

test('single-cell custom totals CSE keeps its cache/source, can edit its formula and survives hide/show through authoritative column state', () => {
  const workbook = sample(true), table = workbook.tables[0], cell = workbook.sheets[0].cells['5:3'], formula = '=SUM(Orders[Amount])'
  table.columns[1].totalsRowFunction = 'custom'; table.columns[1].totalsRowFormula = formula
  cell.formula = formula; cell.value = 30; cell.cachedDataType = 'number'; cell.display = '30'; cell.metadata = { nativeFormula: { type: 'array', formula } }
  const before = structuredClone(workbook), same = plan({ totalsColumns: [{ columnId: 'double', function: 'custom', formula }] }, workbook).workbook.sheets[0].cells['5:3']
  assert.equal(same.value, 30); assert.equal(same.display, '30'); assert.deepEqual(same.metadata.nativeFormula, cell.metadata.nativeFormula)
  const hidden = plan({ showTotalsRow: false }, workbook).workbook
  assert.equal(hidden.tables[0].columns[1].totalsRowFormula, formula); assert.equal(hidden.tables[0].columns[1].totalsRowFormulaIsArray, true)
  const again = plan({ showTotalsRow: true }, hidden).workbook
  assert.deepEqual(again.sheets[0].cells['5:3'].metadata.nativeFormula, { type: 'array', formula })
  const changed = plan({ totalsColumns: [{ columnId: 'double', function: 'custom', formula: '=1+1' }] }, workbook).workbook.sheets[0].cells['5:3']
  assert.deepEqual(changed.metadata.nativeFormula, { type: 'array', formula: '=1+1' }); assert.deepEqual(workbook, before)
  const replaced = plan({ totalsColumns: [{ columnId: 'double', function: 'sum' }] }, workbook).workbook.sheets[0].cells['5:3']
  assert.equal(replaced.metadata?.nativeFormula, undefined)
})

test('wider or unresolved arrays reject visibility changes before source deletion', () => {
  for (const source of [{ unresolvedNativeFormula: { type: 'array', formula: '=SUM(Orders[Amount])', reference: 'D6:E6' } },
    { nativeFormula: { type: 'array', formula: '=SUM(Orders[Amount])', reference: 'D6:E6' } }]) {
    const workbook = sample(true), cell = workbook.sheets[0].cells['5:3']; cell.formula = '=SUM(Orders[Amount])'; cell.metadata = source
    const before = structuredClone(workbook)
    assert.throws(() => plan({ showTotalsRow: false }, workbook), error => error.code === 'TABLE_TOTALS_SOURCE_REQUIRED')
    assert.deepEqual(workbook, before)
  }
})

test('typed scalar, rich text, independent direct styles and owned footer resources survive hide/show without text coercion', () => {
  for (const source of [{ formula: null, value: 42 }, { formula: null, value: false }, { richText: [{ text: 'styled', style: { bold: true } }] },
    { authoredStyle: { fill: '#123456' } }, { hyperlink: 'https://example.test/total' }, { metadata: { ownedExtension: { source: 'author' } } },
    { metadata: { chartDependencyDateSource: { date1904: true, value: 1 } } },
    { metadata: { chartDependencyFormulaSource: { formula: '=1', date1904: true, dateResult: true } } }]) {
    const workbook = sample(true); Object.assign(workbook.sheets[0].cells['5:3'], source); const before = structuredClone(workbook)
    const hidden = plan({ showTotalsRow: false }, workbook).workbook, restored = plan({ showTotalsRow: true }, hidden).workbook.sheets[0].cells['5:3']
    for (const key of Object.keys(source)) assert.deepEqual(restored[key], before.sheets[0].cells['5:3'][key])
    assert.deepEqual(workbook, before)
  }
})

test('owned finalization replaces temporary calculated data with valid totals before the shared planner runs STOP validation', () => {
  const workbook = sample(), sheet = workbook.sheets[0]
  sheet.dataValidations = [{ id: 'header-to-footer', type: 'custom', formula1: '=NOT(ISFORMULA(C1))', allowBlank: true, showErrorMessage: true,
    errorStyle: 'stop', ranges: [{ startRow: 0, endRow: 11, startCol: 2, endCol: 4 }] }]
  // A rectangle covering the old table grows through row insertion and sees the
  // final footer, whose label is valid although a generated =1+1 would fail.
  workbook.tables[0].columns[0].formula = '=1+1'
  const shown = plan({ showTotalsRow: true, totalsColumns: [{ columnId: 'amount', function: 'none', label: 'Grand total' }] }, workbook).workbook
  assert.equal(shown.sheets[0].cells['5:2'].formula, null); assert.equal(shown.sheets[0].cells['5:2'].value, 'Grand total')
})

test('unprojected native styles reject new style/geometry changes while fixed header/filter settings preserve their raw source', () => {
  const workbook = sample(); workbook.tables[0].nativeStyleSource = { styleXml: '<tableStyle name="Native"/>', differentialFormatsXml: [] }
  const before = structuredClone(workbook)
  assert.throws(() => plan({ showFirstColumn: true }, workbook), error => error.code === 'TABLE_DESIGN_STYLE_REQUIRED')
  assert.throws(() => plan({ showTotalsRow: true }, workbook), error => error.code === 'TABLE_DESIGN_STYLE_REQUIRED')
  assert.deepEqual(plan({ settings: { filterButtons: { showAutoFilter: false } } }, workbook).workbook.tables[0].nativeStyleSource, workbook.tables[0].nativeStyleSource)
  assert.deepEqual(workbook, before)
})

test('partial merges require explicit dismantling and a rejected preparation leaves both table and merge cells untouched', () => {
  const workbook = sample(); workbook.sheets[0].mergedRanges = [{ startRow: 7, endRow: 7, startCol: 1, endCol: 2 }]; const before = structuredClone(workbook)
  assert.throws(() => plan({ showTotalsRow: true }, workbook), error => error instanceof SheetTableRowMergeConfirmationError)
  assert.deepEqual(workbook, before)
  assert.deepEqual(plan({ showTotalsRow: true, dismantlePartialMerges: true }, workbook).workbook.sheets[0].mergedRanges, [])
})

test('the shared totals writer updates only requested stable fields and escapes punctuation in structured column names', () => {
  const workbook = sample(true), table = workbook.tables[0], original = cloneModel(workbook.sheets[0].cells['5:3'])
  table.columns[0].name = "A]#@'"; table.columns[0].totalsRowFunction = 'sum'; table.columns[0].totalsRowLabel = null
  fillSheetTableTotalsRow(workbook, table, new Set(['amount']))
  assert.equal(workbook.sheets[0].cells['5:2'].formula, "=SUBTOTAL(109,Orders[A']'#'@''])")
  assert.deepEqual(workbook.sheets[0].cells['5:3'], original)
})

test('a removed totals primary clamps within the retained table and outside primaries keep their coordinates', () => {
  const before = sample(true).tables[0], after = { ...before, showTotalsRow: false, range }
  assert.deepEqual(sheetTableDesignPrimary(before, after, { row: 5, column: 3 }), { row: 4, column: 3 })
  assert.deepEqual(sheetTableDesignPrimary(before, after, { row: 9, column: 3 }), { row: 9, column: 3 })
})

let server, api, formulaRecalculationOptions
beforeAll(async () => { formulaRecalculationOptions = await nodeComputeWorkerOptions(); server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' }); api = await server.ssrLoadModule('/packages/office-studio/src/index.ts') })
afterAll(async () => { await server?.close() })
function host(model = sample()) {
  const studio = new api.OfficeStudio({ workbook: model, formulaRecalculationOptions }), book = api.FOffice.newAPI(studio).getActiveWorkbook(), sheet = book.getActiveSheet()
  return { studio, book, sheet, table: sheet.getTableById('orders'), model: () => studio.getWorkbookModel(target.unitId), depth: () => {
    const history = studio.editor.history.units[target.unitId]; return { undo: history.undo.length, redo: history.redo.length }
  } }
}

test('style flags, real totals, scalar aggregation and calculated settings commit together, then save/reopen and one undo restore the complete document', async () => {
  const state = host()
  try {
    const before = cloneModel(state.model()), depth = state.depth()
    state.table.setDesign({ showTotalsRow: true, showFirstColumn: true, showRowStripes: false, showColumnStripes: true,
      totalsColumns: [{ columnId: 'double', function: 'sum' }], settings: { calculatedColumn: { columnId: 'double', formula: '[@Amount]*3' } } })
    await state.book.waitForCalculation()
    const after = cloneModel(state.model()); assert.equal(state.depth().undo, depth.undo + 1)
    assert.equal(after.sheets[0].cells['5:3'].value, 90); assert.equal(after.sheets[0].cells['6:2'].value, 'near tail')
    assert.equal(resolveSheetTableStyle(after.sheets[0], 3, 2, after).font.bold, true)
    const reopened = state.studio.createWorkbook({ ...state.book.save(), id: 'design-reopened' }, false)
    assert.deepEqual(reopened.tables, after.tables); assert.deepEqual(reopened.sheets[0].cells, after.sheets[0].cells)
    state.book.undo(); assertWorkbookContent(state.model(), before); state.book.redo(); assertWorkbookContent(state.model(), after)
  } finally { state.studio.dispose() }
})

test('hiding selected totals changes primary once, stores the selection in history and preserves observer replacement selections', () => {
  const state = host(sample(true))
  try {
    state.sheet.getRange('D6').activate(); state.table.setTotalsRowVisible(false)
    assert.deepEqual(state.studio.getSelectionState(target.unitId, target.sheetId).primary, { row: 4, column: 3 })
    state.book.undo(); assert.deepEqual(state.studio.getSelectionState(target.unitId, target.sheetId).primary, { row: 5, column: 3 })
    const listener = state.studio.events.addEvent('SheetValueChanged', () => state.sheet.getRange('A1').activate())
    try { state.table.setTotalsRowVisible(false); assert.deepEqual(state.studio.getSelectionState(target.unitId, target.sheetId).primary, { row: 0, column: 0 }) }
    finally { listener.dispose() }
  } finally { state.studio.dispose() }
})

test('explicit same-formula and changed-formula array false clears the actual footer marker and one undo restores it', () => {
  const model = sample(true), formula = '=SUM(Orders[Amount])', column = model.tables[0].columns[1], cell = model.sheets[0].cells['5:3']
  column.totalsRowFunction = 'custom'; column.totalsRowFormula = formula; column.totalsRowFormulaIsArray = true
  cell.formula = formula; cell.metadata = { nativeFormula: { type: 'array', formula } }
  const state = host(model)
  try {
    const before = cloneModel(state.model()), depth = state.depth()
    state.table.setTotalsRowColumn({ columnId: 'double', function: 'custom', formula, formulaIsArray: false })
    assert.equal(state.model().tables[0].columns[1].totalsRowFormulaIsArray, false); assert.equal(state.model().sheets[0].cells['5:3'].metadata?.nativeFormula, undefined)
    assert.equal(state.depth().undo, depth.undo + 1); state.book.undo(); assertWorkbookContent(state.model(), before)
    state.table.setTotalsRowColumn({ columnId: 'double', function: 'custom', formula: '=1+1', formulaIsArray: false })
    assert.equal(state.model().sheets[0].cells['5:3'].formula, '=1+1'); assert.equal(state.model().sheets[0].cells['5:3'].metadata?.nativeFormula, undefined)
  } finally { state.studio.dispose() }
})

test('tail protection, dependent formulas and combined STOP validation reject before metadata, row movement or history is published', () => {
  for (const kind of ['tail', 'validation']) {
    const model = sample(), sheet = model.sheets[0]
    if (kind === 'tail') sheet.rangeProtectionRules = [{ id: 'locked', permissionId: 'locked', ownerUserId: 'owner', allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView',
      ranges: [{ startRow: 6, endRow: 10, startCol: 2, endCol: 2 }] }]
    else sheet.dataValidations = [{ id: 'stop', type: 'custom', formula1: '=FALSE()', errorStyle: 'stop', showErrorMessage: true, allowBlank: false,
      ranges: [{ startRow: 3, endRow: 4, startCol: 3, endCol: 3 }] }]
    const state = host(model)
    try {
      const before = cloneModel(state.model()), depth = state.depth()
      assert.throws(() => state.table.setDesign({ showTotalsRow: true, settings: { calculatedColumn: { columnId: 'double', formula: '=1+1' } } }), /保护|权限|验证/)
      assert.deepEqual(state.model(), before); assert.deepEqual(state.depth(), depth)
    } finally { state.studio.dispose() }
  }
})

test('BeforeCommand freezes design flags, raw totals choices, selection and history/user identity', () => {
  const state = host()
  try {
    const before = cloneModel(state.model()), depth = state.depth()
    const listener = state.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === SHEET_TABLE_DESIGN_COMMAND) event.params.showFirstColumn = true })
    try { assert.throws(() => state.table.setTotalsRowVisible(true), /改变|更改|参数/) } finally { listener.dispose() }
    for (const context of [{ expectedRevision: state.studio.getWorkbookRevision(target.unitId) + 1 }, { expectedUserId: 'other' },
      { expectedHistoryGeneration: state.studio.editor.history.captureSavepoint(target.unitId).generation + 1 }]) assert.throws(() => state.table.setTotalsRowVisible(true, context))
    assert.deepEqual(state.model(), before); assert.deepEqual(state.depth(), depth)
  } finally { state.studio.dispose() }
})

test('only real row shifts publish structure events; style and per-column total changes share value notifications and one history each', () => {
  const state = host(), structures = [], values = []
  const a = state.studio.events.addEvent('SheetStructureChanged', event => structures.push(event)), b = state.studio.events.addEvent('SheetValueChanged', event => values.push(event))
  try {
    const depth = state.depth().undo
    state.table.setFirstColumnEmphasis(true); assert.equal(structures.length, 0)
    state.table.setTotalsRowVisible(true); assert.equal(structures.length, 1)
    state.table.setTotalsRowColumn({ columnId: 'double', function: 'sum' }); assert.equal(structures.length, 1)
    state.table.setTotalsRowVisible(false); assert.equal(structures.length, 2)
    assert.ok(values.length >= 4); assert.equal(state.depth().undo, depth + 4)
  } finally { a.dispose(); b.dispose(); state.studio.dispose() }
})
