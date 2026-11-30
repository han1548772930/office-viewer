import { assertWorkbookContent } from './fixtures/assert-model-snapshot.mjs'
import assert from 'node:assert/strict'
import { beforeAll, afterAll, test } from 'vitest'
import { createServer } from 'vite'
import { effectScope } from 'vue'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { applySheetTableWriteExpansion, planSheetTableTabNavigation } from '../src/features/sheet-tables/sheet-table-auto-expand.ts'
import { fillSheetTableCalculatedColumns } from '../src/features/sheet-tables/sheet-table-calculated-columns.ts'
import { SheetTableRowMergeConfirmationError } from '../src/features/sheet-tables/sheet-table-rows.ts'
import { useSheetTableInputConfirmation } from '../src/components/spreadsheet/use-sheet-table-input-confirmation.ts'
import { workbookCommandGuard } from '../src/api/workbook-command-guards.ts'

// Deferred contracts; no test/dev/type/build/Office execution in this implementation phase.
const target = { unitId: 'auto-table', sheetId: 'data' }, range = { startRow: 2, endRow: 4, startCol: 2, endCol: 4 }
function sample(totals = false) {
  const book = createBlankWorkbook(), sheet = book.sheets[0]
  book.id = target.unitId; book.activeSheetId = sheet.id = 'data'; sheet.name = 'Data'; book.calculationMode = 'manual'
  sheet.rowCount = 12; sheet.columnCount = 10
  for (const [row, values] of [['Input', 'Double', 'Note'], [10, 20, 'first'], [20, 40, 'second']].entries()) for (const [col, value] of values.entries()) sheet.cells[`${row + 2}:${col + 2}`] = createCell(row + 2, col + 2, value)
  if (totals) for (const [col, value] of ['TOTAL', 60, 'summary'].entries()) sheet.cells[`5:${col + 2}`] = createCell(5, col + 2, value)
  sheet.cells['9:2'] = createCell(9, 2, 'tail'); sheet.cells['9:1'] = createCell(9, 1, 'left')
  book.tables = [{ id: 'orders', name: 'Orders', sheetId: sheet.id, range: { ...range, endRow: totals ? 5 : 4 },
    columns: [{ id: 'input', name: 'Input', officeColumnId: 10 }, { id: 'double', name: 'Double', officeColumnId: 20, formula: '=C4*2', formulaIsArray: true }, { id: 'note', name: 'Note', officeColumnId: 30 }],
    showHeaderRow: true, showTotalsRow: totals, showAutoFilter: true, styleName: 'table-default-0',
    autoFilter: { range: { ...range }, columns: { 2: { kind: 'values', selectedItems: [10] } }, filteredRows: [4] } }]
  return book
}
const cellRange = (row, col) => ({ startRow: row, endRow: row, startCol: col, endCol: col })
const selected = (row, col) => ({ primary: { row, column: col }, ranges: [{ startRow: row, endRow: row, startColumn: col, endColumn: col }] })
function input(original, row, col, value, source = 'input', ranges = [cellRange(row, col)], writtenCells) {
  const candidate = cloneModel(original); candidate.sheets[0].cells[`${row}:${col}`] = createCell(row, col, value)
  const result = applySheetTableWriteExpansion(candidate, original, { sheetId: 'data', source, ranges, ...(writtenCells ? { writtenCells } : {}) })
  return { candidate, result }
}

test('typed content immediately below any table data column expands one row and fills only unwritten calculated cells', () => {
  const original = sample(), before = cloneModel(original), { candidate, result } = input(original, 5, 4, 'new')
  assert.equal(candidate.tables[0].range.endRow, 5); assert.deepEqual(result.tableIds, ['orders'])
  assert.deepEqual(result.addedRanges, [{ startRow: 5, endRow: 5, startCol: 2, endCol: 4 }])
  const formula = candidate.sheets[0].cells['5:3']
  assert.equal(formula.formula, '=C6*2'); assert.deepEqual(formula.metadata.nativeFormula, { type: 'array', formula: '=C6*2' })
  assert.equal(candidate.sheets[0].cells['5:4'].value, 'new'); assert.equal(candidate.sheets[0].cells['9:2'].value, 'tail')
  assert.deepEqual(original, before)
})

test('explicitly written calculated-column values and existing external formulas or values never get replaced by automatic fill', () => {
  const original = sample(); original.sheets[0].cells['5:3'] = { ...createCell(5, 3, null), formula: '=99' }
  let next = input(original, 5, 2, 30).candidate
  assert.equal(next.sheets[0].cells['5:3'].formula, '=99')
  next = input(sample(), 5, 3, 123).candidate; assert.equal(next.sheets[0].cells['5:3'].value, 123); assert.equal(next.sheets[0].cells['5:3'].formula, null)
})

test('empty writes, diagonal/gapped cells, upper/left boundaries and totals-row external entries do not expand a table', () => {
  for (const [book, row, col, value] of [[sample(), 5, 2, ''], [sample(), 6, 2, 'gap'], [sample(), 5, 5, 'diagonal'],
    [sample(), 1, 2, 'above'], [sample(), 3, 1, 'left'], [sample(true), 6, 2, 'below totals']]) {
    const { candidate, result } = input(book, row, col, value)
    assert.deepEqual(candidate.tables, book.tables); assert.deepEqual(result, { tableIds: [], addedRanges: [], calculatedRanges: [] })
  }
  assert.equal(input(sample(), 5, 2, 0).candidate.tables[0].range.endRow, 5)
  assert.equal(input(sample(), 5, 2, false).candidate.tables[0].range.endRow, 5)
})

test('typing in the adjacent right column adds stable/native identities and actual unique header captions without moving data', () => {
  const original = sample(); original.sheets[0].cells['2:5'] = createCell(2, 5, 'Tax')
  const { candidate, result } = input(original, 3, 5, 15), column = candidate.tables[0].columns[3]
  assert.equal(candidate.tables[0].range.endCol, 5); assert.equal(column.name, 'Tax'); assert.equal(column.officeColumnId, 31)
  assert.notEqual(column.id, 'input'); assert.deepEqual(candidate.tables[0].columns.slice(0, 3), original.tables[0].columns)
  assert.deepEqual(result.addedRanges, [{ startRow: 2, endRow: 4, startCol: 5, endCol: 5 }]); assert.equal(candidate.sheets[0].cells['3:5'].value, 15)
  const heading = input(sample(), 2, 5, 'Input').candidate
  assert.equal(heading.tables[0].columns[3].name, 'Input_2'); assert.equal(heading.sheets[0].cells['2:5'].value, 'Input_2')
})

test('formula entry into a newly added empty data column establishes the first-data-row template and fills peers', () => {
  const original = sample(), candidate = cloneModel(original)
  candidate.sheets[0].cells['4:5'] = { ...createCell(4, 5, null), formula: '=C5+1', dataType: 'formula' }
  applySheetTableWriteExpansion(candidate, original, { sheetId: 'data', source: 'input', ranges: [cellRange(4, 5)] })
  assert.equal(candidate.tables[0].columns[3].formula, '=C4+1'); assert.equal(candidate.sheets[0].cells['3:5'].formula, '=C4+1')
  assert.equal(candidate.sheets[0].cells['4:5'].formula, '=C5+1'); assert.equal(candidate.sheets[0].cells['4:5'].metadata?.tableCalculatedColumn, undefined)
  const occupied = sample(); occupied.sheets[0].cells['3:5'] = createCell(3, 5, 123)
  const full = cloneModel(occupied); full.sheets[0].cells['4:5'] = { ...createCell(4, 5, null), formula: '=C5+1' }
  applySheetTableWriteExpansion(full, occupied, { sheetId: 'data', source: 'input', ranges: [cellRange(4, 5)] })
  assert.equal(full.tables[0].columns[3].formula, undefined); assert.equal(full.sheets[0].cells['3:5'].value, 123)
})

test('explicit paste footprints freeze empty values and grow multiple rows from the leftmost cell below the table', () => {
  const original = sample(), candidate = cloneModel(original), pasted = { startRow: 5, endRow: 7, startCol: 2, endCol: 3 }, written = []
  for (let row = 5; row <= 7; row++) for (let column = 2; column <= 3; column++) {
    candidate.sheets[0].cells[`${row}:${column}`] = createCell(row, column, column === 2 ? row * 10 : null); written.push({ row, column })
  }
  const result = applySheetTableWriteExpansion(candidate, original, { sheetId: 'data', source: 'paste', ranges: [pasted], writtenCells: written })
  assert.equal(candidate.tables[0].range.endRow, 7); assert.deepEqual(result.calculatedRanges, [])
  for (const row of [5, 6, 7]) assert.equal(candidate.sheets[0].cells[`${row}:3`].formula, null)
  assert.equal(candidate.sheets[0].cells['9:2'].value, 'tail')
})

test('narrow paste fills missing calculated peers while offset/overwide below paste requires an explicit range resize', () => {
  const original = sample(), candidate = cloneModel(original)
  for (const row of [5, 6]) candidate.sheets[0].cells[`${row}:2`] = createCell(row, 2, row)
  const result = applySheetTableWriteExpansion(candidate, original, { sheetId: 'data', source: 'paste', ranges: [{ startRow: 5, endRow: 6, startCol: 2, endCol: 2 }] })
  assert.equal(candidate.sheets[0].cells['5:3'].formula, '=C6*2'); assert.equal(candidate.sheets[0].cells['6:3'].formula, '=C7*2')
  assert.deepEqual(result.calculatedRanges, [{ startRow: 5, endRow: 6, startCol: 3, endCol: 3 }])
  for (const pasted of [{ startRow: 5, endRow: 6, startCol: 3, endCol: 4 }, { startRow: 5, endRow: 6, startCol: 2, endCol: 5 }]) {
    const state = input(original, 5, pasted.startCol, 1, 'paste', [pasted]); assert.deepEqual(state.candidate.tables, original.tables)
  }
})

test('pasting adjacent columns expands their width but keeps content outside the original row band independent', () => {
  const original = sample(), candidate = cloneModel(original), pasted = { startRow: 2, endRow: 4, startCol: 5, endCol: 6 }
  candidate.sheets[0].cells['2:5'] = createCell(2, 5, 'Tax'); candidate.sheets[0].cells['2:6'] = createCell(2, 6, 'Extra')
  candidate.sheets[0].cells['3:5'] = createCell(3, 5, 5)
  const result = applySheetTableWriteExpansion(candidate, original, { sheetId: 'data', source: 'paste', ranges: [pasted] })
  assert.equal(candidate.tables[0].range.endCol, 6); assert.deepEqual(candidate.tables[0].columns.slice(3).map(column => column.name), ['Tax', 'Extra'])
  assert.deepEqual(result.calculatedRanges, [])
  const outside = input(original, 4, 5, 1, 'paste', [{ ...pasted, startRow: 4, endRow: 5 }]); assert.deepEqual(outside.candidate.tables, original.tables)
})

test('automatic heading hydration refuses formulas and changes to non-selected original content', () => {
  for (const cell of [{ ...createCell(2, 5, null), formula: '=1' }, createCell(2, 5, 'Input')]) {
    const original = sample(); original.sheets[0].cells['2:5'] = cell
    assert.throws(() => input(original, 3, 5, 10), /标题/)
  }
  const numeric = sample(); numeric.sheets[0].cells['2:5'] = createCell(2, 5, 123)
  const expanded = input(numeric, 3, 5, 10).candidate
  assert.equal(expanded.sheets[0].cells['2:5'].value, 123); assert.equal(expanded.tables[0].columns[3].name, '123')
  const rich = sample(); rich.sheets[0].cells['2:5'] = { ...createCell(2, 5, null), richText: [{ text: 'Tax', style: { bold: true } }] }
  assert.deepEqual(input(rich, 3, 5, 10).candidate.sheets[0].cells['2:5'], rich.sheets[0].cells['2:5'])
})

test('writes owned by another table and candidates already structurally changed never get adopted heuristically', () => {
  const original = sample(), peer = cloneModel(original.tables[0]); peer.id = 'peer'; peer.name = 'Peer'; peer.range = { ...range, startRow: 5, endRow: 7 }; peer.autoFilter = null; original.tables.push(peer)
  const next = input(original, 5, 2, 'peer value'); assert.equal(next.candidate.tables[0].range.endRow, 4)
  const candidate = cloneModel(original); candidate.tables[0].range.endRow = 5; candidate.sheets[0].cells['5:2'] = createCell(5, 2, 'changed')
  assert.deepEqual(applySheetTableWriteExpansion(candidate, original, { sheetId: 'data', source: 'input', ranges: [cellRange(5, 2)] }).tableIds, [])
})

test('overlapping pivot output and merged ranges reject automatic growth without changing the original workbook', () => {
  for (const kind of ['pivot', 'merge']) {
    const original = sample()
    if (kind === 'pivot') original.pivotTables = [{ id: 'pivot', anchor: { subUnitId: 'data', row: 5, col: 3 }, outputRange: { startRow: 5, endRow: 6, startCol: 3, endCol: 4 } }]
    else original.sheets[0].mergedRanges = [{ startRow: 5, endRow: 5, startCol: 3, endCol: 4 }]
    const before = cloneModel(original); assert.throws(() => input(original, 5, 2, 1), /重叠|合并/); assert.deepEqual(original, before)
  }
})

test('write expansion requires explicit source, a detached same-document candidate and valid complete coordinates', () => {
  const original = sample()
  assert.throws(() => applySheetTableWriteExpansion(original, original, { sheetId: 'data', source: 'input', ranges: [cellRange(5, 2)] }))
  for (const input of [{ source: 'format', ranges: [] }, { source: 'input', ranges: [{ startRow: 5, endRow: 6, startCol: 2, endCol: 2 }] },
    { source: 'paste', ranges: [cellRange(5, 2)], writtenCells: [{ row: 5, column: 3 }] }, { source: 'input', ranges: [cellRange(1_048_576, 2)] }]) {
    assert.throws(() => applySheetTableWriteExpansion(cloneModel(original), original, { sheetId: 'data', ...input }))
  }
})

test('optional calculated fill predicate reuses exact formula/marker semantics and default calls continue to fill every data cell', () => {
  const book = sample(), table = book.tables[0], sheet = book.sheets[0]
  fillSheetTableCalculatedColumns(sheet, table, 3, 4, row => row === 4)
  assert.equal(sheet.cells['3:3'].formula, null); assert.equal(sheet.cells['4:3'].formula, '=C5*2')
  fillSheetTableCalculatedColumns(sheet, table, 3, 4); assert.equal(sheet.cells['3:3'].formula, '=C4*2')
})

test('table Tab traverses visible columns and rows while Shift Tab reverses without altering the model', () => {
  const book = sample(); book.tables[0].autoFilter = null; const before = cloneModel(book)
  assert.deepEqual(planSheetTableTabNavigation(book, 'data', selected(3, 2)), { tableId: 'orders', nextCell: { row: 3, column: 3 } })
  assert.deepEqual(planSheetTableTabNavigation(book, 'data', selected(3, 4)), { tableId: 'orders', nextCell: { row: 4, column: 2 } })
  assert.deepEqual(planSheetTableTabNavigation(book, 'data', selected(4, 2), { shift: true }), { tableId: 'orders', nextCell: { row: 3, column: 4 } })
  assert.equal(planSheetTableTabNavigation(book, 'data', selected(3, 2), { shift: true }), undefined); assert.deepEqual(book, before)
  book.sheets[0].hiddenColumns = [3]; assert.equal(planSheetTableTabNavigation(book, 'data', selected(3, 2)).nextCell.column, 4)
})

test('table exhaustion returns only an append description before totals and rejects multi-cell/header/external selections', () => {
  const book = sample(true); book.tables[0].autoFilter = null
  assert.deepEqual(planSheetTableTabNavigation(book, 'data', selected(4, 4)), { tableId: 'orders', nextCell: { row: 5, column: 2 }, append: { index: 5, count: 1 } })
  for (const selection of [selected(2, 4), selected(5, 4), selected(8, 4), { ...selected(4, 4), ranges: [range] },
    { ...selected(4, 4), ranges: [selected(4, 4).ranges[0], selected(3, 2).ranges[0]] }]) assert.equal(planSheetTableTabNavigation(book, 'data', selection), undefined)
  const edge = sample(); edge.tables[0].range.endRow = 1_048_575; edge.tables[0].autoFilter = null; edge.sheets[0].rowCount = 1_048_576
  assert.throws(() => planSheetTableTabNavigation(edge, 'data', selected(1_048_575, 4)), /上限/)
})

test('table Tab skips independent filter/manual/outline hide reasons using the existing sparse axes', () => {
  const book = sample(); book.tables[0].range.endRow = 7; book.tables[0].autoFilter.filteredRows = [4]
  book.sheets[0].hiddenRows = [5]; book.sheets[0].outline = { groups: [{ id: 'hidden', axis: 'row', start: 6, end: 6, level: 1, collapsed: true }] }
  assert.deepEqual(planSheetTableTabNavigation(book, 'data', selected(3, 4)), { tableId: 'orders', nextCell: { row: 7, column: 2 } })
  assert.deepEqual(planSheetTableTabNavigation(book, 'data', selected(7, 2), { shift: true }), { tableId: 'orders', nextCell: { row: 3, column: 4 } })
})

let server, api
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  api = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
})
afterAll(async () => { await server?.close() })
function host(model = sample()) {
  const studio = new api.OfficeStudio({ workbook: model }), book = api.FOffice.newAPI(studio).getActiveWorkbook(), sheet = book.getActiveSheet()
  return { studio, book, sheet, model: () => studio.getWorkbookModel(model.id), history: () => {
    const state = studio.editor.history.units[model.id]; return { undo: state.undo.length, redo: state.redo.length }
  } }
}
const edit = (state, row, column, input, options = {}) => state.studio.executeCommandSync('sheet.command.commit-cell-input', { ...target, row, column, input, ...options })

test('real input expansion, generated formulas and table filter visibility share one undo and internal save/reopen state', () => {
  const state = host()
  try {
    const before = cloneModel(state.model()), depth = state.history()
    const result = state.sheet.getRange('C6').setInputText('30'); assert.equal(result.accepted, true)
    const after = cloneModel(state.model()); assert.equal(after.tables[0].range.endRow, 5); assert.equal(after.sheets[0].cells['5:3'].formula, '=C6*2')
    assert.ok(after.tables[0].autoFilter.filteredRows.includes(5)); assert.equal(state.history().undo, depth.undo + 1)
    const reopened = state.studio.createWorkbook({ ...state.book.save(), id: 'auto-reopened' }, false)
    assert.deepEqual(reopened.tables, after.tables); assert.deepEqual(reopened.sheets[0].cells, after.sheets[0].cells)
    state.book.undo(); assertWorkbookContent(state.model(), before); state.book.redo(); assertWorkbookContent(state.model(), after)
  } finally { state.studio.dispose() }
})

test('explicit scalar APIs keep their existing geometry while editor-text input opts into automatic expansion', () => {
  const state = host()
  try {
    state.sheet.getRange('C6').setValue(30); assert.equal(state.model().tables[0].range.endRow, 4)
    state.sheet.getRange('E6').setInputText('entered'); assert.equal(state.model().tables[0].range.endRow, 5)
    assert.equal(state.model().sheets[0].cells['5:2'].value, 30)
  } finally { state.studio.dispose() }
})

test('editing the last data cell and Tab append commit input, totals/tail movement, generated formulas and selection once', () => {
  const model = sample(true); model.tables[0].autoFilter = null
  const state = host(model)
  try {
    state.sheet.getRange('E5').activate(); const before = cloneModel(state.model()), depth = state.history()
    const result = edit(state, 4, 4, 'edited', { navigation: 'tab' }), after = cloneModel(state.model())
    assert.equal(result.accepted, true); assert.deepEqual(result.selection, { row: 5, column: 2 }); assert.equal(state.history().undo, depth.undo + 1)
    assert.equal(after.sheets[0].cells['4:4'].value, 'edited'); assert.equal(after.sheets[0].cells['6:2'].value, 'TOTAL')
    assert.equal(after.sheets[0].cells['10:2'].value, 'tail'); assert.equal(after.sheets[0].cells['9:1'].value, 'left')
    assert.equal(after.sheets[0].cells['5:3'].formula, '=C6*2'); assert.deepEqual(state.studio.getSelectionState(target.unitId, 'data').primary, result.selection)
    state.book.undo(); assertWorkbookContent(state.model(), before); assert.deepEqual(state.studio.getSelectionState(target.unitId, 'data').primary, { row: 4, column: 4 })
    state.book.redo(); assertWorkbookContent(state.model(), after)
  } finally { state.studio.dispose() }
})

test('unchanged last-cell Tab appends once and Shift Tab without input uses no content history', () => {
  const model = sample(); model.tables[0].autoFilter = null; const state = host(model)
  try {
    state.sheet.getRange('E5').activate(); const depth = state.history().undo
    const result = edit(state, 4, 4, 'second', { navigation: 'tab' }); assert.equal(result.changed, true)
    assert.equal(state.history().undo, depth + 1); assert.equal(state.model().tables[0].range.endRow, 5)
    const moved = edit(state, 5, 2, '', { navigation: 'shift-tab' }); assert.deepEqual(moved.selection, { row: 4, column: 4 })
    assert.equal(state.history().undo, depth + 1)
  } finally { state.studio.dispose() }
})

test('paste contents and auto-grown tables are one transaction and a pure formatting paste cannot grow a table', async () => {
  const state = host()
  try {
    const before = cloneModel(state.model()), depth = state.history()
    const result = await state.studio.executeCommand('sheet.command.paste', { ...target, range: cellRange(5, 2), text: '30\n40' })
    assert.equal(result.accepted, true); const after = cloneModel(state.model()); assert.equal(after.tables[0].range.endRow, 6)
    assert.equal(after.sheets[0].cells['5:3'].formula, '=C6*2'); assert.equal(state.history().undo, depth.undo + 1)
    state.book.undo(); assertWorkbookContent(state.model(), before)
    await state.studio.executeCommand('sheet.command.copy', { ...target, range: cellRange(3, 2) })
    await state.studio.executeCommand('sheet.command.paste-formats', { ...target, range: cellRange(5, 2) })
    assert.equal(state.model().tables[0].range.endRow, 4)
  } finally { state.studio.dispose() }
})

test('expansion checks the full new table footprint and generated calculated cells for protection and STOP validation', () => {
  for (const kind of ['permission', 'validation']) {
    const model = sample()
    if (kind === 'permission') model.sheets[0].rangeProtectionRules = [{ id: 'peer', permissionId: 'peer', ownerUserId: 'owner', allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView', ranges: [cellRange(5, 3)] }]
    else model.sheets[0].dataValidations = [{ id: 'stop', type: 'custom', formula1: '=FALSE()', allowBlank: false, showErrorMessage: true, errorStyle: 'stop', ranges: [cellRange(5, 3)] }]
    const state = host(model)
    try {
      const before = cloneModel(state.model()), depth = state.history()
      let rejected = false; try { rejected = edit(state, 5, 2, '30').accepted === false } catch { rejected = true }
      assert.equal(rejected, true); assert.deepEqual(state.model(), before); assert.deepEqual(state.history(), depth)
    } finally { state.studio.dispose() }
  }
})

test('Tab split-merge preparation is atomic and confirmed retry composes input and row append once', () => {
  const model = sample(true); model.tables[0].autoFilter = null; model.sheets[0].mergedRanges = [{ startRow: 9, endRow: 9, startCol: 1, endCol: 2 }]
  const state = host(model)
  try {
    state.sheet.getRange('E5').activate(); const before = cloneModel(state.model()), depth = state.history()
    assert.throws(() => edit(state, 4, 4, 'edited', { navigation: 'tab' }), error => error.name === 'SheetTableRowMergeConfirmationError')
    assert.deepEqual(state.model(), before); assert.deepEqual(state.history(), depth)
    const result = edit(state, 4, 4, 'edited', { navigation: 'tab', dismantleMerges: true })
    assert.equal(result.accepted, true); assert.equal(state.history().undo, depth.undo + 1); assert.deepEqual(state.model().sheets[0].mergedRanges, [])
    state.book.undo(); assertWorkbookContent(state.model(), before)
  } finally { state.studio.dispose() }
})

test('BeforeCommand cannot redirect input navigation and post-commit observer selection takes precedence over old result', () => {
  const model = sample(); model.tables[0].autoFilter = null; const state = host(model)
  try {
    state.sheet.getRange('E5').activate(); const before = cloneModel(state.model()), depth = state.history()
    const beforeListener = state.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === 'sheet.command.commit-cell-input') event.params.navigation = 'shift-tab' })
    try { assert.throws(() => edit(state, 4, 4, 'edited', { navigation: 'tab' })) } finally { beforeListener.dispose() }
    assert.deepEqual(state.model(), before); assert.deepEqual(state.history(), depth)
    const afterListener = state.studio.events.addEvent('SheetValueChanged', event => { if (event.workbookId === target.unitId) state.sheet.getRange('A1').activate() })
    try {
      const result = edit(state, 4, 4, 'edited', { navigation: 'tab' }); assert.equal(result.accepted, true); assert.equal(result.selection, undefined)
      assert.deepEqual(state.studio.getSelectionState(target.unitId, 'data').primary, { row: 0, column: 0 })
    } finally { afterListener.dispose() }
  } finally { state.studio.dispose() }
})

function confirmationHost() {
  const state = { studio: undefined, unitId: 'u', sheetId: 's', userId: 'user', active: true, blocked: false, draftSignature: 'draft' }
  let revision = 0, history = 1, selection = selected(4, 4), focused = 0, retries = 0; const errors = [], model = { activeSheetId: 's' }
  const studio = { currentUserId: 'user', activeWorkbookId: 'u', editor: { state: { activeKind: 'workbook' }, history: { captureSavepoint: () => ({ generation: history }) } },
    getWorkbookRevision: () => revision, getWorkbookModel: () => model, getSelectionState: () => selection }
  state.studio = studio
  const scope = effectScope(); const ui = scope.run(() => useSheetTableInputConfirmation({ state: () => state, restoreFocus: () => focused++, notify: message => errors.push(message) }))
  const request = () => ui.request(new SheetTableRowMergeConfirmationError([cellRange(9, 2)]), { unitId: 'u', sheetId: 's', row: 4, column: 4, input: 'draft', navigation: 'tab' }, params => {
    workbookCommandGuard(params)(); assert.equal(params.dismantleMerges, true); assert.equal(params.input, 'draft'); retries++
  })
  return { state, studio, scope, ui, request, errors, focused: () => focused, retries: () => retries, revision: () => revision++, history: () => history++, selection: () => { selection = selected(0, 0) } }
}

test('Ant confirmation owner cancellation preserves the exact draft and restores focus only after closure', () => {
  const h = confirmationHost()
  try {
    assert.equal(h.request(), true); assert.equal(h.ui.pending.value.count, 1)
    h.ui.cancel(); assert.equal(h.retries(), 0); assert.equal(h.state.draftSignature, 'draft'); assert.equal(h.focused(), 0)
    h.ui.closed(); assert.equal(h.focused(), 1)
    h.request(); h.ui.confirm(); assert.equal(h.retries(), 1); assert.equal(h.ui.pending.value, undefined)
  } finally { h.scope.stop() }
})

test('confirmation retry refuses stale revision, generation, user, selection or draft and never commits through an old owner', () => {
  for (const change of [h => h.revision(), h => h.history(), h => h.selection(), h => { h.state.draftSignature = 'new' },
    h => { h.studio.currentUserId = 'other' }, h => { h.state.active = false }]) {
    const h = confirmationHost()
    try { h.request(); change(h); h.ui.confirm(); assert.equal(h.retries(), 0); assert.equal(h.errors.length, 1) }
    finally { h.scope.stop() }
  }
})

test('standalone confirmation captures the view owner, local content generation and selection without an API history', () => {
  for (const stale of [false, true]) {
    const scope = effectScope(), errors = [], state = { sheetId: 's', userId: 'local-user', active: true, blocked: false,
      draftSignature: 'draft', contentOwner: {}, contentVersion: 1, selectionSignature: 'E5' }
    let retries = 0
    const ui = scope.run(() => useSheetTableInputConfirmation({ state: () => state, restoreFocus() {}, notify: message => errors.push(message) }))
    try {
      assert.equal(ui.request(new SheetTableRowMergeConfirmationError([cellRange(9, 2)]), { unitId: 'standalone-input', sheetId: 's',
        row: 4, column: 4, input: 'draft', navigation: 'tab' }, params => { workbookCommandGuard(params)(); retries++ }), true)
      if (stale) state.contentVersion++
      ui.confirm(); assert.equal(retries, stale ? 0 : 1); assert.equal(errors.length, stale ? 1 : 0)
    } finally { scope.stop() }
  }
})
