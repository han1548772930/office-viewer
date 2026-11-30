import { assertWorkbookContent } from './fixtures/assert-model-snapshot.mjs'
import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { createBlankSheet, createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { resolveSheetCellStyle } from '../src/features/sheet-workbench/sheet-style-inheritance.ts'
import { parseSheetHyperlinkTarget } from '../src/features/sheet-workbench/sheet-hyperlink.ts'

// Next implementation batch drafts; do not execute until unified verification.
const unitId = 'totals-source', sheetId = 'data', totalsRow = 5
function sample() {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  workbook.id = unitId; workbook.activeSheetId = sheet.id = sheetId; sheet.name = 'Data'; sheet.rowCount = 16; sheet.columnCount = 10
  for (const [offset, values] of [['Input', 'Double', 'Note'], [10, 20, 'first'], [20, 40, 'second'], ['Total', 60, null]].entries()) {
    for (const [column, value] of values.entries()) sheet.cells[`${offset + 2}:${column + 2}`] = createCell(offset + 2, column + 2, value)
  }
  sheet.cells['9:2'] = createCell(9, 2, 'tail')
  workbook.tables = [{ id: 'orders', name: 'Orders', sheetId, range: { startRow: 2, endRow: totalsRow, startCol: 2, endCol: 4 },
    showHeaderRow: true, showTotalsRow: true, showAutoFilter: true, styleName: 'table-default-0',
    columns: [{ id: 'input', name: 'Input' }, { id: 'double', name: 'Double' }, { id: 'note', name: 'Note' }] }]
  return workbook
}
let server, api
beforeAll(async () => { server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' }); api = await server.ssrLoadModule('/packages/office-studio/src/index.ts') })
afterAll(async () => { await server?.close() })
function host(workbook = sample()) {
  const studio = new api.OfficeStudio({ workbook }), book = api.FOffice.newAPI(studio).getActiveWorkbook(), sheet = book.getActiveSheet()
  return { studio, book, sheet, table: sheet.getTableById('orders'), model: () => studio.getWorkbookModel(unitId), depth: () => {
    const state = studio.editor.history.units[unitId]; return { undo: state.undo.length, redo: state.redo.length }
  } }
}
const footer = state => state.model().sheets.find(sheet => sheet.id === sheetId).cells[`${state.model().tables[0].range.endRow}:3`]

test('manual numeric, boolean, null and equals-prefixed text totals preserve their exact cell types through hide/show', () => {
  for (const value of [42, false, null, '=literal']) {
    const workbook = sample(); workbook.sheets[0].cells['5:3'] = { ...createCell(5, 3, value), dataType: typeof value === 'number' ? 'number' : typeof value === 'boolean' ? 'boolean' : 'force_string' }
    const state = host(workbook)
    try {
      const before = cloneModel(footer(state)), depth = state.depth().undo
      state.table.setTotalsRowVisible(false)
      assert.equal(state.model().tables[0].totalsRowSource.version, 1)
      assert.equal(state.model().tables[0].totalsRowSource.columns.double.cell.value, value)
      state.table.setTotalsRowVisible(true)
      assert.equal(footer(state).value, value); assert.equal(footer(state).dataType, before.dataType); assert.equal(footer(state).formula, null)
      assert.equal(state.model().tables[0].totalsRowSource, undefined); assert.equal(state.depth().undo, depth + 2)
    } finally { state.studio.dispose() }
  }
})

test('rich text, hyperlink, authored style references and reset properties remain author content rather than a styled string cache', () => {
  const workbook = sample(), cell = workbook.sheets[0].cells['5:3']
  workbook.styles = { Named: { font: { bold: true, italic: true }, fill: '#eeeeee' } }
  Object.assign(cell, { value: null, richText: [{ text: 'Total', style: { color: '#123456', bold: true } }, { text: ' amount', style: { italic: true } }],
    hyperlink: 'https://example.test/total', authoredStyleReference: 'Named', clearedStyleProperties: ['font.italic'],
    authoredStyle: { fill: '#abcdef', border: { top: { style: 'double', color: '#123456' } } }, themeStyle: { font: { underline: true } },
    metadata: { authorExtension: { owner: 'team' } } })
  const state = host(workbook)
  try {
    const before = cloneModel(footer(state)), beforeStyle = resolveSheetCellStyle(state.model().sheets[0], 5, 3, before, state.model())
    state.table.setTotalsRowVisible(false); state.table.setTotalsRowVisible(true)
    const restored = footer(state)
    for (const key of ['richText', 'hyperlink', 'authoredStyleReference', 'clearedStyleProperties', 'authoredStyle', 'themeStyle', 'metadata']) assert.deepEqual(restored[key], before[key])
    assert.deepEqual(resolveSheetCellStyle(state.model().sheets[0], 5, 3, restored, state.model()), beforeStyle)
  } finally { state.studio.dispose() }
})

test('single-cell CSE attributes and current import calendar markers stay attached to their proven source expression', () => {
  const workbook = sample(), cell = workbook.sheets[0].cells['5:3'], formula = '=SUM(Orders[Input])'
  Object.assign(cell, { formula, value: 30, dataType: 'formula', cachedDataType: 'number', metadata: {
    nativeFormula: { type: 'array', formula, attributes: { aca: '1' } },
    chartDependencyFormulaSource: { version: 1, formula, date1904: true, dateResult: false },
  } })
  const state = host(workbook)
  try {
    const metadata = cloneModel(footer(state).metadata)
    state.table.setTotalsRowVisible(false); state.table.setTotalsRowVisible(true)
    assert.equal(footer(state).formula, formula); assert.deepEqual(footer(state).metadata.nativeFormula, metadata.nativeFormula)
    assert.deepEqual(footer(state).metadata.chartDependencyFormulaSource, metadata.chartDependencyFormulaSource)
  } finally { state.studio.dispose() }
})

test('a manually array-authored builtin SUBTOTAL becomes an explicit custom expression so native CSE has a real formula owner', () => {
  const workbook = sample(), column = workbook.tables[0].columns[1], cell = workbook.sheets[0].cells['5:3'], formula = '=SUBTOTAL(109,Orders[Double])'
  column.totalsRowFunction = 'sum'; column.totalsRowFormula = null; cell.formula = formula
  cell.metadata = { nativeFormula: { type: 'array', formula } }
  const state = host(workbook)
  try {
    state.table.setTotalsRowVisible(false)
    const hidden = state.model().tables[0].columns[1]
    assert.equal(hidden.totalsRowFunction, 'custom'); assert.equal(hidden.totalsRowFormula, formula); assert.equal(hidden.totalsRowFormulaIsArray, true)
    state.table.setTotalsRowVisible(true); assert.equal(footer(state).formula, formula); assert.equal(footer(state).metadata.nativeFormula.type, 'array')
  } finally { state.studio.dispose() }
})

test('an unrelated table rename while totals are hidden rewrites both the single formula authority and valid retained provenance', () => {
  const workbook = sample(), peerSheet = createBlankSheet('Peer'); peerSheet.id = 'peer'; workbook.sheets.push(peerSheet)
  workbook.tables.push({ ...cloneModel(workbook.tables[0]), id: 'peer-table', name: 'PeerTable', sheetId: 'peer' })
  const cell = workbook.sheets[0].cells['5:3'], formula = '=SUM(PeerTable[Input])'
  cell.formula = formula; cell.metadata = { nativeFormula: { type: 'array', formula }, chartDependencyFormulaSource: { version: 1, formula, date1904: true, dateResult: false } }
  const state = host(workbook)
  try {
    state.table.setTotalsRowVisible(false)
    state.book.getSheetBySheetId('peer').getTableById('peer-table').setName('RenamedTable')
    state.table.setTotalsRowVisible(true)
    assert.equal(footer(state).formula, '=SUM(RenamedTable[Input])')
    assert.equal(footer(state).metadata.nativeFormula.formula, footer(state).formula)
    assert.equal(footer(state).metadata.chartDependencyFormulaSource.formula, footer(state).formula)
  } finally { state.studio.dispose() }
})

test('ordinary controlled worksheet rename updates hidden formula/hyperlink and sparklines without copying stale sheet aliases', () => {
  const workbook = sample(), peer = createBlankSheet('Peer'); peer.id = 'peer'; workbook.sheets.push(peer)
  const cell = workbook.sheets[0].cells['5:3']; cell.formula = '=SUM(Peer!A1:A2)'; cell.hyperlink = '#Peer!A1'
  cell.sparkline = { type: 'line', sourceRange: 'Peer!A1:A2', color: '#123456' }
  const state = host(workbook)
  try {
    state.table.setTotalsRowVisible(false); state.book.getSheetBySheetId('peer').setName('Renamed'); state.table.setTotalsRowVisible(true)
    assert.ok(footer(state).formula.includes('Renamed')); assert.ok(footer(state).sparkline.sourceRange.includes('Renamed'))
    assert.equal(parseSheetHyperlinkTarget(footer(state).hyperlink, state.model()).sheetId, 'peer')
  } finally { state.studio.dispose() }
})

test('explicit custom edits while hidden keep the current column formula authoritative and release old import/native intent', () => {
  const workbook = sample(), cell = workbook.sheets[0].cells['5:3'], original = '=SUM(Orders[Input])'
  cell.formula = original; cell.metadata = { nativeFormula: { type: 'array', formula: original }, chartDependencyFormulaSource: { version: 1, formula: original, date1904: true, dateResult: false } }
  const state = host(workbook)
  try {
    state.table.setTotalsRowVisible(false)
    state.table.setTotalsRowColumn({ columnId: 'double', function: 'custom', formula: '=1+1', formulaIsArray: false })
    state.table.setTotalsRowVisible(true)
    assert.equal(footer(state).formula, '=1+1'); assert.equal(footer(state).metadata?.nativeFormula, undefined)
    assert.equal(footer(state).metadata?.chartDependencyFormulaSource, undefined)
  } finally { state.studio.dispose() }
})

test('deleting one hidden-footer column discards its source by stable identity and restores surviving data to current columns', () => {
  const workbook = sample(); workbook.sheets[0].cells['5:3'].value = false; workbook.sheets[0].cells['5:4'].value = 17
  const state = host(workbook)
  try {
    state.table.setTotalsRowVisible(false); state.table.removeColumnsAt(3, 1)
    assert.equal(Object.hasOwn(state.model().tables[0].totalsRowSource.columns, 'double'), false)
    state.table.setTotalsRowVisible(true)
    assert.equal(state.model().tables[0].columns[1].id, 'note'); assert.equal(footer(state).value, 17)
  } finally { state.studio.dispose() }
})

test('hidden footer sparkline implicit columns keep their real table owner when a referenced stable field is deleted', () => {
  const workbook = sample(); workbook.sheets[0].cells['5:4'].sparkline = { type: 'line', sourceRange: '[Double]', color: '#123456' }
  const state = host(workbook)
  try {
    state.table.setTotalsRowVisible(false); state.table.removeColumnsAt(3, 1); state.table.setTotalsRowVisible(true)
    assert.equal(state.model().sheets[0].cells['5:3'].sparkline.sourceRange, '#REF!')
  } finally { state.studio.dispose() }
})

test('inserting a hidden-footer column adds no guessed source and relocates original author cells by stable ID', () => {
  const workbook = sample(); workbook.sheets[0].cells['5:3'].value = false
  const state = host(workbook)
  try {
    state.table.setTotalsRowVisible(false); state.table.insertColumnsAt(3, 1)
    const table = state.model().tables[0], newId = table.columns[1].id
    assert.equal(Object.hasOwn(table.totalsRowSource.columns, newId), false)
    state.table.setTotalsRowVisible(true)
    assert.equal(state.model().sheets[0].cells['5:3']?.value ?? null, null); assert.equal(state.model().sheets[0].cells['5:4'].value, false)
  } finally { state.studio.dispose() }
})

test('hidden author source is durable in internal save/reopen and stays inside the same hide/show history records', () => {
  const state = host()
  try {
    const before = cloneModel(state.model()), depth = state.depth().undo
    state.table.setTotalsRowVisible(false); const hidden = cloneModel(state.model())
    const reopened = state.studio.createWorkbook({ ...state.book.save(), id: 'totals-source-reopened' }, false)
    assert.deepEqual(reopened.tables[0].totalsRowSource, hidden.tables[0].totalsRowSource)
    state.book.undo(); assertWorkbookContent(state.model(), before); state.book.redo(); assertWorkbookContent(state.model(), hidden)
    state.table.setTotalsRowVisible(true); assert.equal(footer(state).value, 60); assert.equal(state.depth().undo, depth + 2)
  } finally { state.studio.dispose() }
})

test('duplicating a worksheet with hidden footer remaps source keys to copied stable columns and keeps independent authored cells', () => {
  const state = host()
  try {
    state.table.setTotalsRowVisible(false); const copy = state.book.duplicateSheet(state.sheet), copied = copy.getTables()[0], source = state.model().tables.find(table => table.id === copied.id)
    assert.deepEqual(Object.keys(source.totalsRowSource.columns).sort(), source.columns.map(column => column.id).sort())
    copied.setTotalsRowVisible(true); const row = state.model().sheets.find(sheet => sheet.id === copy.id).cells['5:3']
    assert.equal(row.value, 60); assert.equal(state.model().tables.find(table => table.id === 'orders').showTotalsRow, false)
  } finally { state.studio.dispose() }
})

test('hide/show at the Office last row keeps a legal final footer while never admitting an out-of-grid virtual cell', () => {
  const workbook = sample(), table = workbook.tables[0], sheet = workbook.sheets[0]
  const last = 1_048_575
  table.range = { startRow: last - 2, endRow: last, startCol: 2, endCol: 4 }; sheet.rowCount = last + 1; sheet.cells = {}
  sheet.cells[`${last - 2}:2`] = createCell(last - 2, 2, 'Input'); sheet.cells[`${last - 1}:2`] = createCell(last - 1, 2, 10)
  sheet.cells[`${last}:3`] = createCell(last, 3, false)
  const state = host(workbook)
  try {
    state.table.setTotalsRowVisible(false)
    const hidden = state.model().tables[0]
    assert.equal(hidden.range.endRow, last - 1); assert.equal(hidden.totalsRowSource.columns.double.cell.row, last)
    assert.ok(Object.values(state.model().sheets[0].cells).every(cell => cell.row <= last))
    state.table.setTotalsRowVisible(true)
    assert.equal(state.model().tables[0].range.endRow, last); assert.equal(state.model().sheets[0].cells[`${last}:3`].value, false)
    assert.equal(state.model().tables[0].totalsRowSource, undefined)
  } finally { state.studio.dispose() }
})

test('failed hidden-source byte admission preserves the original footer and history before physical row deletion', () => {
  const workbook = sample(); workbook.sheets[0].cells['5:3'].metadata = { authorSource: 'x'.repeat(1024 * 1024 + 1) }
  const state = host(workbook)
  try {
    const before = cloneModel(state.model()), depth = state.depth()
    assert.throws(() => state.table.setTotalsRowVisible(false), /预算|字节|MiB|LIMIT/)
    assert.deepEqual(state.model(), before); assert.deepEqual(state.depth(), depth)
  } finally { state.studio.dispose() }
})

test('named style dependencies remain live while hidden and can hydrate an otherwise absent catalog during internal reopening', () => {
  const workbook = sample(); workbook.styles = { Named: { fill: '#abcdef', font: { bold: true } } }
  workbook.sheets[0].cells['5:3'].authoredStyleReference = 'Named'
  const state = host(workbook)
  try {
    state.table.setTotalsRowVisible(false)
    assert.deepEqual(state.model().tables[0].totalsRowSource.columns.double.styles.Named, workbook.styles.Named)
    const saved = state.book.save(); delete saved.styles
    const reopened = state.studio.createWorkbook({ ...saved, id: 'source-with-named-style' }, false)
    assert.deepEqual(reopened.styles.Named, workbook.styles.Named)
    // An intentional live catalog edit wins over the retained dependency copy.
    state.studio.commitWorkbook(unitId, 'Edit named style', model => { model.styles.Named.fill = '#112233' }, { preserveStyleInheritance: true })
    state.table.setTotalsRowVisible(true)
    assert.equal(footer(state).authoredStyleReference, 'Named')
    assert.equal(resolveSheetCellStyle(state.model().sheets[0], 5, 3, footer(state), state.model()).fill, '#112233')
  } finally { state.studio.dispose() }
})

test('inline cell media remains owned by the hidden footer and restores with its original resource rather than a blank cell', () => {
  const workbook = sample(), encoded = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+X00YAAAAASUVORK5CYII='
  workbook.sheets[0].cells['5:3'].image = { id: 'footer-image', altText: 'Footer badge', title: 'Badge', resource: {
    id: 'badge', name: 'Badge', mimeType: 'image/png', source: `data:image/png;base64,${encoded}`, width: 1, height: 1,
    byteLength: Buffer.from(encoded, 'base64').byteLength,
  } }
  const state = host(workbook)
  try {
    const image = cloneModel(footer(state).image)
    state.table.setTotalsRowVisible(false); state.table.setTotalsRowVisible(true)
    assert.deepEqual(footer(state).image, image)
  } finally { state.studio.dispose() }
})

test('an externally supplied hidden source with unresolved multi-cell intent cannot bypass the show-side array guard', () => {
  const workbook = sample(), table = workbook.tables[0], formula = '=SUM(Orders[Input])'
  table.showTotalsRow = false; table.range.endRow = 4; table.columns[1].totalsRowFunction = 'custom'; table.columns[1].totalsRowFormula = formula
  table.totalsRowSource = { version: 1, columns: { double: { columnFormula: formula, formulaIsArray: false,
    cell: { ...createCell(5, 3, null), formula, metadata: { unresolvedNativeFormula: { type: 'array', formula, reference: 'D6:E6' } } },
  } } }
  const state = host(workbook)
  try {
    const before = cloneModel(state.model()), depth = state.depth()
    assert.throws(() => state.table.setTotalsRowVisible(true), error => error.code === 'TABLE_TOTALS_SOURCE_REQUIRED')
    assert.deepEqual(state.model(), before); assert.deepEqual(state.depth(), depth)
  } finally { state.studio.dispose() }
})
