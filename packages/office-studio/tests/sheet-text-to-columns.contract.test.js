import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { createBlankSheet, createCell } from '../src/domain/model.ts'
import { setSheetCellStyleProperties } from '../src/features/sheet-workbench/sheet-style-inheritance.ts'
import { SheetSplitDelimiterType as D, planSheetTextToColumns, applySheetTextToColumns,
  sheetTextToColumnsCellText, sheetTextToColumnsOverwriteCount, normalizeSheetTextToColumnsOptions } from '../src/features/sheet-workbench/sheet-text-to-columns.ts'
import { sheetTextToColumnsCommandInput, SHEET_TEXT_TO_COLUMNS_COMMAND as command } from '../src/api/sheet-text-to-columns-commands.ts'

// Deferred implementation-phase contracts. These declarations have not run.
let server, sdk
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  sdk = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
}, 60_000)
afterAll(async () => { await server?.close() })
const area = (startRow, startCol, endRow = startRow, endCol = startCol) => ({ startRow, startCol, endRow, endCol })
function sample(entries = [], extra = {}) {
  const sheet = { ...createBlankSheet('Text'), rowCount: 20, columnCount: 6, ...extra }
  for (const [row, col, value, patch = {}] of entries) sheet.cells[`${row}:${col}`] = { ...createCell(row, col, value), ...patch }
  return sheet
}
function runtime(t, source) {
  const model = sdk.createBlankWorkbook(); model.id = 'text-to-columns'; model.calculationMode = 'manual'
  if (source) { model.sheets = [structuredClone(source)]; model.activeSheetId = source.id }
  const studio = new sdk.OfficeStudio({ workbook: model, currentUserId: 'owner', permissionAdminUserId: 'owner' })
  t.onTestFinished(() => studio.dispose())
  const api = sdk.FOffice.newAPI(studio), book = api.getActiveWorkbook(), first = book.getActiveSheet()
  return { studio, api, book, first, depth: () => studio.editor.history.units[book.getId()]?.undo.length ?? 0 }
}

test('public delimiter masks preserve fixed numeric flags and auto detection counts rows with stable tie order', () => {
  assert.deepEqual([D.Tab, D.Comma, D.Semicolon, D.Space, D.Custom], [1, 2, 4, 8, 16])
  const sheet = sample([[0, 0, 'many\t\t\ttabs'], [1, 0, 'one,comma'], [2, 0, 'two,comma']])
  const plan = planSheetTextToColumns(sheet, area(0, 0, 2))
  assert.equal(plan.delimiter, D.Comma); assert.deepEqual(plan.rows[1].values, ['one', 'comma'])
  assert.equal(planSheetTextToColumns(sample([[0, 0, 'tab\tand,comma']]), area(0, 0)).delimiter, D.Tab)
  assert.equal(planSheetTextToColumns(sample([[0, 0, '  padded  ']]), area(0, 0)).delimiter, D.Tab)
})

test('combined and metacharacter custom delimiters preserve empty fields or collapse only contiguous delimiters', () => {
  const sheet = sample([[4, 2, 'a,;\tb'], [5, 2, 'a] ]b']])
  assert.deepEqual(planSheetTextToColumns(sheet, area(4, 2), { delimiter: D.Comma | D.Semicolon | D.Tab }).rows[0].values, ['a', '', '', 'b'])
  assert.deepEqual(planSheetTextToColumns(sheet, area(4, 2), { delimiter: D.Comma | D.Semicolon | D.Tab, treatMultipleDelimitersAsOne: true }).rows[0].values, ['a', 'b'])
  assert.deepEqual(planSheetTextToColumns(sheet, area(5, 2), { delimiter: D.Custom | D.Space, customDelimiter: ']' }).rows[0].values, ['a', '', '', 'b'])
  for (const customDelimiter of ['', 'ab', '🙂', undefined]) assert.throws(() => normalizeSheetTextToColumnsOptions({ delimiter: D.Custom, customDelimiter }))
  for (const delimiter of [-1, 32, .5, NaN, Infinity, '2']) assert.throws(() => normalizeSheetTextToColumnsOptions({ delimiter }))
})

test('public rich body text wins over cached scalar and only its final CRLF terminator is stripped', () => {
  const body = { body: { dataStream: 'rich,body\r\ninside\r\n' }, vendor: { keep: true } }
  const sheet = sample([[2, 1, 'cached', { metadata: { publicBody: body } }]])
  const before = structuredClone(sheet)
  assert.equal(sheetTextToColumnsCellText(sheet.cells['2:1']), 'rich,body\r\ninside')
  assert.deepEqual(planSheetTextToColumns(sheet, area(2, 1), { delimiter: D.Comma }).rows[0].values, ['rich', 'body\r\ninside'])
  assert.deepEqual(sheet, before)
  assert.equal(sheetTextToColumnsCellText(createCell(0, 0, 0)), undefined)
  assert.equal(sheetTextToColumnsCellText(createCell(0, 0, false)), undefined)
  assert.equal(sheetTextToColumnsCellText({ ...createCell(0, 0, 0), dataType: 'string' }), '0')
})

test('nonzero origins produce exactly their split width, preserve target style and remove stale body, formula and custom sources', () => {
  const source = createCell(4, 2, 'north,west,east'); source.formula = '=CONCAT("north,west,east")'
  source.richText = [{ text: 'north,west,east', bold: true }]
  source.metadata = { publicSharedFormulaId: 'old', publicCustomMetadata: { old: 1 }, nativeFormula: '=OLD()', source: { keep: 7 } }
  const target = createCell(4, 3, 'old'); target.style.fill = '#ffeecc'
  target.metadata = { publicTableValueNull: true, formulaImage: { stale: true }, publicCustomMetadata: { old: 2 } }
  const sheet = sample([], { columnCount: 4, columnWidths: { 3: 123 }, cells: { '4:2': source, '4:3': target } })
  const plan = planSheetTextToColumns(sheet, area(4, 2), { delimiter: D.Comma })
  assert.deepEqual(plan.destination, area(4, 2, 4, 4)); assert.equal(applySheetTextToColumns(sheet, plan), true)
  assert.deepEqual([sheet.cells['4:2'].value, sheet.cells['4:3'].value, sheet.cells['4:4'].value], ['north', 'west', 'east'])
  assert.equal(sheet.columnCount, 5); assert.deepEqual(sheet.columnWidths, { 3: 123 }); assert.equal(sheet.cells['4:5'], undefined)
  assert.equal(sheet.cells['4:2'].formula, null); assert.equal(sheet.cells['4:2'].richText, undefined)
  assert.deepEqual(sheet.cells['4:2'].metadata, { source: { keep: 7 } }); assert.equal(sheet.cells['4:3'].metadata, undefined)
  assert.equal(sheet.cells['4:3'].style.fill, '#ffeecc')
})

test('only text rows own output padding, skipping numeric and blank rows and untouched protected source cells', () => {
  const rich = [{ text: 'plain', bold: true }], sheet = sample([[4, 2, 'plain', { richText: rich, metadata: { publicCustomMetadata: { keep: 1 } } }],
    [5, 2, 7], [7, 2, 'x,y,z'], [4, 3, 'padding'], [5, 3, 'numeric neighbor'], [6, 3, 'blank neighbor'], [9, 3, 'outside']])
  sheet.rangeProtectionRules = [{ id: 'locked', permissionId: 'locked', ownerUserId: 'remote', allowedUserIds: [], editState: 'onlyMe',
    viewState: 'othersCanView', ranges: [area(4, 2), area(5, 3, 6, 4)] }]
  const first = structuredClone(sheet.cells['4:2']), numeric = structuredClone(sheet.cells['5:2'])
  const plan = planSheetTextToColumns(sheet, area(4, 2, 10), { delimiter: D.Comma })
  assert.deepEqual(plan.affected, [area(4, 3, 4, 4), area(7, 2, 7, 4)])
  assert.equal(sheetTextToColumnsOverwriteCount(sheet, plan), 1)
  assert.equal(plan.destination.endRow, 7); applySheetTextToColumns(sheet, plan)
  assert.deepEqual(sheet.cells['4:2'], first); assert.deepEqual(sheet.cells['5:2'], numeric)
  assert.equal(sheet.cells['4:3'].value, null); assert.equal(sheet.cells['5:3'].value, 'numeric neighbor')
  assert.equal(sheet.cells['6:3'].value, 'blank neighbor'); assert.equal(sheet.cells['9:3'].value, 'outside')
})

test('full-column queries stay sparse and authorize the complete source and actual output before publication', () => {
  const sheet = sample([[1_000_000, 3, 'a,b']], { rowCount: 1_048_576 }), reads = [], range = area(0, 3, 1_048_575)
  const plan = planSheetTextToColumns(sheet, range, { delimiter: D.Comma }, { assertReadable: target => reads.push(target) })
  assert.equal(plan.rows.length, 1); assert.equal(plan.outputCellCount, 2)
  assert.deepEqual(reads, [range, area(1_000_000, 3, 1_000_000, 4)])
  assert.equal(Object.keys(sheet.cells).length, 1)
  assert.equal(applySheetTextToColumns(sheet, plan), true); assert.equal(Object.keys(sheet.cells).length, 2)
})

test('merge, protected destination and partial spill failures leave every source and neighbor unchanged', () => {
  const sheet = sample([[0, 1, 'a,b'], [0, 2, 'neighbor']]), original = structuredClone(sheet)
  sheet.mergedRanges = [area(0, 2, 1, 2)]
  assert.throws(() => planSheetTextToColumns(sheet, area(0, 1), { delimiter: D.Comma }))
  assert.deepEqual(sheet.cells, original.cells); sheet.mergedRanges = []
  const plan = planSheetTextToColumns(sheet, area(0, 1), { delimiter: D.Comma })
  sheet.rangeProtectionRules = [{ id: 'locked', permissionId: 'locked', ownerUserId: 'remote', allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView', ranges: [area(0, 2)] }]
  assert.throws(() => applySheetTextToColumns(sheet, plan)); assert.deepEqual(sheet.cells, original.cells)
  sheet.rangeProtectionRules = []
  sheet.cells['0:0'] = { ...createCell(0, 0, 'owner'), formula: '=SEQUENCE(1,3)' }
  sheet.cells['0:2'].metadata = { formulaSpillOwner: { version: 1, sheetId: sheet.id, row: 0, column: 0, rowOffset: 0, columnOffset: 2 } }
  const before = structuredClone(sheet)
  assert.throws(() => applySheetTextToColumns(sheet, plan)); assert.deepEqual(sheet, before)
})

test('invalid width, cancellation and repeated delimiter budgets reject before any cell is changed', () => {
  const sheet = sample([[0, 16_383, 'a,b']]), before = structuredClone(sheet)
  assert.throws(() => planSheetTextToColumns(sheet, area(0, 16_383), { delimiter: D.Comma })); assert.deepEqual(sheet, before)
  assert.throws(() => planSheetTextToColumns(sheet, area(0, 0, 2, 1)))
  const controller = new AbortController(); controller.abort()
  assert.throws(() => planSheetTextToColumns(sheet, area(0, 16_383), {}, { signal: controller.signal }))
  const huge = sample([[0, 0, ','.repeat(1_000_000)]])
  assert.throws(() => planSheetTextToColumns(huge, area(0, 0), { delimiter: D.Comma })); assert.equal(huge.cells['0:0'].value.length, 1_000_000)
})

test('command DTO rejects executable fields without invoking their getters and validates range and identity aliases', () => {
  let calls = 0
  for (const input of [{ get range() { calls++; return area(0, 0) } }, { range: { ...area(0, 0), get startRow() { calls++; return 0 } } },
    { range: { ...area(0, 0), rangeType: { get nested() { calls++; return 1 } } } }]) assert.throws(() => sheetTextToColumnsCommandInput(input))
  assert.equal(calls, 0)
  assert.throws(() => sheetTextToColumnsCommandInput({ sheetId: 'first', subUnitId: 'second', range: area(0, 0) }))
  assert.throws(() => sheetTextToColumnsCommandInput({ range: { ...area(0, 0), startColumn: 1, endColumn: 1 } }))
  assert.deepEqual(sheetTextToColumnsCommandInput({ range: { startRow: 3, endRow: 4, startColumn: 2, endColumn: 2 }, delimiter: 2 }).range, area(3, 2, 4))
})

test('Facade and fixed command share one transaction, preserve undo/redo and reopen split strings', t => {
  const h = runtime(t, sample([[4, 2, 'a,,b'], [5, 2, 'c,d']]))
  assert.equal(h.api.Enum.SplitDelimiterType.Comma, D.Comma)
  h.first.getRange('C5:C6').splitTextToColumns(true, h.api.Enum.SplitDelimiterType.Comma)
  let result = h.studio.getWorkbookModel(h.book.getId())
  assert.equal(result.sheets[0].cells['4:2'].value, 'a'); assert.equal(result.sheets[0].cells['4:3'].value, 'b'); assert.equal(h.depth(), 1)
  h.book.undo(); assert.equal(h.studio.getWorkbookModel(h.book.getId()).sheets[0].cells['4:2'].value, 'a,,b')
  h.book.redo(); result = structuredClone(h.studio.getWorkbookModel(h.book.getId()))
  const reopened = h.api.createWorkbook({ ...result, id: 'split-reopened' })
  assert.equal(reopened.getActiveSheet().getRange('D5').getValue(), 'b')
})

test('same-column no-op, command cancellation and STOP validation do not publish partial outputs or extra history', t => {
  const h = runtime(t, sample([[0, 0, 'plain'], [1, 0, 42]])), range = h.first.getRange('A1:A2')
  range.splitTextToColumns(false, D.Comma); assert.equal(h.depth(), 0)
  h.first.getRange('A1').setValue('x,y')
  const depth = h.depth(), cancel = h.api.addEvent(h.api.Event.BeforeCommandExecute, event => { if (event.id === command) event.cancel = true })
  range.splitTextToColumns(false, D.Comma); assert.equal(h.depth(), depth); cancel.dispose()
  assert.equal(h.first.getRange('A1').getValue(), 'x,y')
  h.first.setDataValidation('B1', { type: 'whole', operator: 'between', formula1: '1', formula2: '2', allowBlank: false, errorStyle: 'stop' })
  const before = structuredClone(h.studio.getWorkbookModel(h.book.getId())), latest = h.depth()
  assert.throws(() => range.splitTextToColumns(false, D.Comma)); assert.deepEqual(h.studio.getWorkbookModel(h.book.getId()), before); assert.equal(h.depth(), latest)
})

test('qualified text supports escaped qualifiers, embedded separators and a no-delimiter rewrite', () => {
  const sheet = sample([[0, 0, '"北,京","a""b"'], [1, 0, '"only text"']])
  const plan = planSheetTextToColumns(sheet, area(0, 0), { delimiter: D.Comma, textQualifier: '"' })
  assert.deepEqual(plan.rows[0].values, ['北,京', 'a"b'])
  applySheetTextToColumns(sheet, plan)
  assert.equal(sheet.cells['0:1'].value, 'a"b')
  const single = planSheetTextToColumns(sheet, area(1, 0), { delimiter: 0, textQualifier: '"' })
  assert.equal(single.rows[0].rewriteSource, true); applySheetTextToColumns(sheet, single)
  assert.equal(sheet.cells['1:0'].value, 'only text')
})

test('ONLYOFFICE colon and custom delimiters combine without changing fixed enum values', () => {
  const sheet = sample([[0, 0, 'a:b|c,d;e\tf g']])
  const plan = planSheetTextToColumns(sheet, area(0, 0), { delimiter: 31, customDelimiter: '|', colonDelimiter: true })
  assert.deepEqual(plan.rows[0].values, ['a', 'b', 'c', 'd', 'e', 'f', 'g'])
  assert.throws(() => normalizeSheetTextToColumnsOptions({ delimiter: 32 }))
})

test('advanced numeric separators produce typed values while retaining malformed and precision-sensitive text', () => {
  const sheet = sample([[0, 0, '1.234,5;0;9007199254740993;1.23,4;=1+1;12,5%']])
  const plan = planSheetTextToColumns(sheet, area(0, 0), { delimiter: D.Semicolon, detectNumbers: true,
    decimalSeparator: ',', groupSeparator: '.' })
  applySheetTextToColumns(sheet, plan)
  assert.deepEqual(Array.from({ length: 6 }, (_, col) => sheet.cells[`0:${col}`].value),
    [1234.5, 0, '9007199254740993', '1.23,4', '=1+1', .125])
  assert.equal(sheet.cells['0:0'].dataType, 'number'); assert.equal(sheet.cells['0:1'].dataType, 'number')
  assert.equal(sheet.cells['0:2'].dataType, 'string'); assert.equal(sheet.cells['0:4'].formula, null)
  assert.equal(sheet.cells['0:5'].style.numberFormat, '0.00%')
  assert.equal(sheet.cells['0:5'].authoredStyle.numberFormat, '0.00%')
})

test('explicit space grouping and disabled grouping do not accept other separators', () => {
  for (const [groupSeparator, source, expected] of [[' ', '1 234,5', 1234.5], ['', '1 234,5', '1 234,5'],
    ['.', '1 234,5', '1 234,5'], ['\u00a0', '1\u00a0234,5', 1234.5]]) {
    const sheet = sample([[0, 0, source]])
    applySheetTextToColumns(sheet, planSheetTextToColumns(sheet, area(0, 0), { delimiter: 0,
      detectNumbers: true, decimalSeparator: ',', groupSeparator }))
    assert.equal(sheet.cells['0:0'].value, expected)
  }
})

test('literal splitting preserves numeric identifiers and advanced numeric import preserves author target formats', () => {
  const literal = sample([[0, 0, '00012;1.234,5']])
  applySheetTextToColumns(literal, planSheetTextToColumns(literal, area(0, 0), { delimiter: D.Semicolon }))
  assert.equal(literal.cells['0:0'].value, '00012'); assert.equal(literal.cells['0:1'].value, '1.234,5')
  const numeric = sample([[0, 0, '00012;1.234,5'], [0, 1, 'old']])
  setSheetCellStyleProperties(numeric.cells['0:1'], { numberFormat: '0.0000', fill: '#ffeecc' })
  applySheetTextToColumns(numeric, planSheetTextToColumns(numeric, area(0, 0), { delimiter: D.Semicolon,
    detectNumbers: true, decimalSeparator: ',', groupSeparator: '.' }))
  assert.equal(numeric.cells['0:0'].value, 12); assert.equal(numeric.cells['0:1'].value, 1234.5)
  assert.equal(numeric.cells['0:1'].style.numberFormat, '0.0000'); assert.equal(numeric.cells['0:1'].style.fill, '#ffeecc')
})

test('advanced separators reject ambiguous, executable or malformed command input', () => {
  for (const options of [{ detectNumbers: 'yes' }, { decimalSeparator: '' }, { groupSeparator: '..' },
    { decimalSeparator: ',', groupSeparator: ',' }, { decimalSeparator: '1' }, { groupSeparator: '\n' }]) {
    assert.throws(() => sheetTextToColumnsCommandInput({ range: area(0, 0), ...options }))
  }
  let calls = 0
  assert.throws(() => sheetTextToColumnsCommandInput({ range: area(0, 0), get decimalSeparator() { calls++; return ',' } }))
  assert.equal(calls, 0)
})

test('async Facade advanced import confirms overwrite, commits one history and saves numeric values', async t => {
  const h = runtime(t, sample([[0, 0, '1.234,5;0'], [0, 1, 'neighbor']])), range = h.first.getRange('A1')
  const settings = { delimiter: D.Semicolon, detectNumbers: true, decimalSeparator: ',', groupSeparator: '.' }
  await assert.rejects(() => range.splitTextToColumnsAsync(settings), error => error.code === 'SHEET_TEXT_TO_COLUMNS_OVERWRITE')
  assert.equal(h.depth(), 0); assert.equal(h.first.getRange('B1').getValue(), 'neighbor')
  await range.splitTextToColumnsAsync({ ...settings, allowOverwrite: true })
  assert.equal(h.first.getRange('A1').getValue(), 1234.5); assert.equal(h.first.getRange('B1').getValue(), 0); assert.equal(h.depth(), 1)
  h.book.undo(); assert.equal(h.first.getRange('A1').getValue(), '1.234,5;0'); assert.equal(h.first.getRange('B1').getValue(), 'neighbor')
  h.book.redo()
  const reopened = h.api.createWorkbook({ ...JSON.parse(JSON.stringify(h.book.save())), id: 'numeric-split-reopen' })
  assert.equal(reopened.getActiveSheet().getRange('A1').getValue(), 1234.5)
})
