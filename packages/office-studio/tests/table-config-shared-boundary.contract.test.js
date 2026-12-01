import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankSheet, createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { renameFormulaTableReferences } from '../src/features/formula/formula-table-rename.ts'
import { applyWorkbookTableConfigResources } from '../src/features/sheet-workbench/sheet-table-config-resources.ts'
import { allocateSheetTableColumns } from '../src/features/sheet-workbench/sheet-table-column-structure.ts'
import { normalizeSheetTableColumnPublicSource } from '../src/features/sheet-tables/sheet-table-column-source.ts'
import { workbookTableThemeExportContext } from '../src/features/sheet-tables/sheet-table-export-context.ts'
import { SHEET_TABLE_BUILTIN_THEMES, SHEET_TABLE_BUILTIN_THEME_NAMES } from '../src/features/sheet-tables/sheet-table-style.ts'
import { resolveSheetCellStyle } from '../src/features/sheet-workbench/sheet-style-inheritance.ts'
import { sheetViewCellAt, toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { workbookCommandParamsSignature } from '../src/api/workbook-command-guards.ts'
import { normalizeWorkbook } from '../src/parser/workbookNormalizer.ts'
import { initializeWorkbookCellStyles, refreshWorkbookCellStyles } from '../src/features/sheet-workbench/sheet-style-inheritance.ts'

// Source contracts only; all runtime execution remains deferred.
function fixture() {
  const book = createBlankWorkbook(); book.id = 'table-config-shared'; book.calculationMode = 'manual'
  const sheet = createBlankSheet('Data'), report = createBlankSheet('Report'); sheet.id = 'data'; report.id = 'report'
  book.sheets = [sheet, report]; book.activeSheetId = sheet.id
  const table = { id: 'orders', name: 'Orders', sheetId: sheet.id, range: { startRow: 1, startCol: 1, endRow: 4, endCol: 3 },
    columns: ['A', 'B', 'C'].map((name, index) => ({ id: `field-${name}`, name, officeColumnId: index + 1 })),
    showHeaderRow: true, showTotalsRow: false, styleName: 'table-default-0' }
  book.tables = [table]
  sheet.cells['2:1'] = createCell(2, 1, 10); sheet.cells['9:9'] = createCell(9, 9, 'outside')
  return { book, sheet, report, table }
}

test('table renaming and removal retain strings, field names, functions and foreign workbook names', () => {
  const expression = '=SUM(Orders [A])+Orders+Data!Orders[B]+[@Orders]+Orders(1)+"Orders[A]"+Other[Orders]+[B]!Orders[A]+[B]Orders[A]+\'[Book.xlsx]Data\'!Orders[A]'
  assert.equal(renameFormulaTableReferences(expression, 'orders', 'Revenue'),
    '=SUM(Revenue [A])+Revenue+Data!Revenue[B]+[@Orders]+Orders(1)+"Orders[A]"+Other[Orders]+[B]!Orders[A]+[B]Orders[A]+\'[Book.xlsx]Data\'!Orders[A]')
  assert.equal(renameFormulaTableReferences('=SUM(Orders[A])+Orders+[@A]', 'Orders', undefined, () => true, true), '=SUM(#REF!)+#REF!+#REF!')
})

test('renaming updates every modeled formula owner and matching source while a scoped name and import strings retain their identity', () => {
  const { book, sheet, report, table } = fixture()
  sheet.cells['2:1'].formula = '=SUM(Orders[B])'
  sheet.cells['2:1'].metadata = { nativeFormula: { type: 'array', formula: sheet.cells['2:1'].formula } }
  report.cells['0:0'] = createCell(0, 0, null); report.cells['0:0'].formula = '=Orders+SUM(Orders[A])+"Orders[A]"'
  report.metadata = { localDefinedNames: [{ name: 'Orders', refersTo: '=5' }], chartDependencyImport: { formulaAliases: { sheets: {}, names: {}, tables: { original: 'Orders' } } } }
  book.metadata = { definedNames: [{ name: 'Total', refersTo: '=SUM(Orders[C])', formulaOrRefString: '=SUM(Orders[C])' }] }
  table.columns[0].formula = '=SUM(Orders[B])'; table.columns[0].totalsRowFormula = '=SUM(Orders[A])'
  sheet.conditionalFormats = [{ id: 'cf', type: 'expression', formula1: '=Orders[B]>0', ranges: [{ ...table.range }], priority: 1, stopIfTrue: false, style: { fill: '#abcdef' } }]
  sheet.dataValidations = [{ id: 'list', type: 'list', formula1: 'Orders[B],Allowed', allowBlank: true, ranges: [{ ...table.range }] }]
  const before = cloneModel(book), candidate = cloneModel(book); candidate.tables[0].name = 'Revenue'
  applyWorkbookTableConfigResources(candidate, book, table.id)
  assert.equal(candidate.sheets[0].cells['2:1'].formula, '=SUM(Revenue[B])')
  assert.equal(candidate.sheets[0].cells['2:1'].metadata.nativeFormula.formula, '=SUM(Revenue[B])')
  assert.equal(candidate.sheets[1].cells['0:0'].formula, '=Orders+SUM(Revenue[A])+"Orders[A]"')
  assert.equal(candidate.metadata.definedNames[0].refersTo, '=SUM(Revenue[C])')
  assert.equal(candidate.metadata.definedNames[0].formulaOrRefString, '=SUM(Revenue[C])')
  assert.equal(candidate.tables[0].columns[0].formula, '=SUM(Revenue[B])')
  assert.equal(candidate.tables[0].columns[0].totalsRowFormula, '=SUM(Revenue[A])')
  assert.equal(candidate.sheets[0].conditionalFormats[0].formula1, '=Revenue[B]>0')
  assert.equal(candidate.sheets[0].dataValidations[0].formula1, 'Orders[B],Allowed')
  assert.equal(candidate.sheets[1].metadata.chartDependencyImport.formulaAliases.tables.original, 'Revenue')
  assert.deepEqual(book, before)
})

test('metadata column contraction removes only deleted identities, invalidates their references and clears disconnected source caches without moving cells', () => {
  const { book, sheet, table } = fixture(); sheet.cells['2:1'].formula = '=[@B]+SUM(Orders[C])'
  book.slicerCaches = ['B', 'C'].map(name => ({ id: `cache-${name}`, unitId: book.id, type: 'slicer',
    source: { kind: 'table', subUnitId: sheet.id, tableId: table.id, columnId: `field-${name}` }, revision: 0 }))
  const before = cloneModel(book), candidate = cloneModel(book); candidate.tables[0].columns.splice(1, 1); candidate.tables[0].range.endCol--
  applyWorkbookTableConfigResources(candidate, book, table.id)
  assert.equal(candidate.sheets[0].cells['2:1'].formula, '=#REF!+SUM(Orders[C])')
  assert.deepEqual(candidate.slicerCaches.map(cache => cache.id), ['cache-C'])
  assert.deepEqual(candidate.sheets[0].cells['9:9'], before.sheets[0].cells['9:9'])
  assert.deepEqual(candidate.tables[0].columns.map(column => column.id), ['field-A', 'field-C'])
  assert.deepEqual(book, before)
})

test('deleting a table keeps actual values, invalidates its implicit and explicit expressions and leaves static source geometry intact', () => {
  const { book, sheet, table } = fixture(); sheet.cells['2:1'].formula = '=[@A]+SUM(Orders)'
  book.charts = [{ id: 'static', sheetId: sheet.id, type: 'bar', source: { range: { ...table.range }, orientation: 'columns' }, revision: 0 }]
  const before = cloneModel(book), candidate = cloneModel(book); candidate.tables = []
  applyWorkbookTableConfigResources(candidate, book, table.id)
  assert.equal(candidate.sheets[0].cells['2:1'].value, 10); assert.equal(candidate.sheets[0].cells['2:1'].formula, '=#REF!+SUM(#REF!)')
  assert.deepEqual(candidate.charts, before.charts); assert.deepEqual(book, before)
})

test('metadata allocation stays independent of the XFD edge and reserves every retained native identity', () => {
  const { table } = fixture(); table.range.startCol = 16381; table.range.endCol = 16383
  table.officeSource = { partName: 'xl/tables/table1.xml', xml: '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><tableColumns><tableColumn id="99" name="Gone"/></tableColumns></table>' }
  const before = cloneModel(table), added = allocateSheetTableColumns(table, 2)
  assert.deepEqual(added.map(column => column.officeColumnId), [100, 101]); assert.equal(new Set(added.map(column => column.id)).size, 2)
  assert.deepEqual(table, before)
})

test('all six themes reach sparse model and detached Canvas cells while direct formatting remains authoritative', () => {
  for (const name of SHEET_TABLE_BUILTIN_THEME_NAMES) {
    const { book, sheet, table } = fixture(); table.styleName = name
    const theme = SHEET_TABLE_BUILTIN_THEMES[name], count = Object.keys(sheet.cells).length
    assert.equal(resolveSheetCellStyle(sheet, 1, 2, undefined, book).fill, theme.headerRowStyle.fill)
    assert.equal(resolveSheetCellStyle(sheet, 3, 2, undefined, book).fill, theme.secondRowStyle.fill)
    assert.equal(resolveSheetCellStyle(sheet, 4, 2, undefined, book).fill, theme.lastRowStyle.fill)
    sheet.cells['2:1'].authoredStyle = { fill: '#123456', font: { bold: true } }
    assert.equal(resolveSheetCellStyle(sheet, 2, 1, sheet.cells['2:1'], book).fill, '#123456')
    assert.equal(resolveSheetCellStyle(sheet, 2, 1, sheet.cells['2:1'], book).font.bold, true)
    const view = toExcelWorkbookView(book).sheets[0]
    assert.equal(sheetViewCellAt(view, 3, 2).background, theme.secondRowStyle.fill)
    view.tables[0].columns[0].name = 'detached'; assert.equal(table.columns[0].name, 'A')
    assert.equal(Object.keys(sheet.cells).length, count)
  }
})

test('export resolves a detached custom catalog definition and never substitutes a builtin for retained native sources', () => {
  const { book, table } = fixture(); book.rangeThemes = { Custom: { name: 'Custom', headerRowStyle: { fill: '#654321' } } }; table.styleName = 'Custom'
  const before = cloneModel(book), candidate = workbookTableThemeExportContext(book)
  assert.equal(candidate.tables[0].styleDefinition.headerRowStyle.fill, '#654321')
  candidate.tables[0].styleDefinition.headerRowStyle.fill = '#000000'; assert.deepEqual(book, before)
  table.styleName = 'table-default-0'; table.nativeStyleSource = { styleXml: '<tableStyle/>', differentialFormatsXml: [] }
  assert.equal(workbookTableThemeExportContext(book).tables[0].styleDefinition, undefined)
})

test('public column sources preserve detached JSON and reject lossful Unicode, sparse arrays and values that Rust cannot admit', () => {
  const source = { dataType: 'list', meta: { labels: ['East', '😀'] }, style: { sourceStyle: { bg: '#fff' } } }
  const normalized = normalizeSheetTableColumnPublicSource(source); normalized.meta.labels.push('West')
  assert.deepEqual(source.meta.labels, ['East', '😀'])
  const cycle = {}; cycle.self = cycle
  for (const meta of [{ x: undefined }, { x: Infinity }, { x: '\ud800' }, { '\udfff': 1 }, { x: new Date() }, { x: cycle }, { x: Array(2) }]) {
    assert.throws(() => normalizeSheetTableColumnPublicSource({ ...source, meta }))
  }
  assert.throws(() => normalizeSheetTableColumnPublicSource({ ...source, dataType: 'unknown' }))
})

test('command guards distinguish omitted and explicitly undefined mutations, nested values, sparse arrays and dates', () => {
  const base = { unitId: 'u', tableId: 't', name: 'Revenue' }
  assert.notEqual(workbookCommandParamsSignature(base), workbookCommandParamsSignature({ ...base, sortInfo: undefined }))
  assert.notEqual(workbookCommandParamsSignature({ data: {} }), workbookCommandParamsSignature({ data: { x: undefined } }))
  assert.notEqual(workbookCommandParamsSignature([undefined]), workbookCommandParamsSignature(Array(1)))
  assert.notEqual(workbookCommandParamsSignature(new Date(0)), workbookCommandParamsSignature(new Date(1)))
  assert.equal(workbookCommandParamsSignature({ a: 1, b: 2 }), workbookCommandParamsSignature({ b: 2, a: 1 }))
})

test('native XF ownership leaves default cell formatting below table themes and retains explicit direct groups', () => {
  const raw = { fileName: 'style.xlsx', format: 'xlsx', parserVersion: 'draft', payload: { data: {
    defaultFont: { family: 'Calibri', size: 12, color: '#000000' },
    sheets: [{ name: 'Data', cells: [
      { row: 1, col: 1, value: 'A', style: { font: { name: 'Calibri', sizePt: 12, color: '#000000' } }, directStyleProperties: [] },
      { row: 2, col: 1, value: 12, style: { fill: '#ddccaa', font: { name: 'Arial', sizePt: 14, bold: true } }, directStyleProperties: ['font', 'fill'] },
      { row: 4, col: 2, value: null, style: { fill: '#old-cache' }, directStyleProperties: ['fill'], authoredStyle: {} },
    ] }], tables: [{ id: 'orders', name: 'Orders', sheetIndex: 0,
      range: { startRow: 1, startCol: 1, endRow: 4, endCol: 3 }, columns: ['A', 'B', 'C'].map(name => ({ id: name, name })),
      showHeaderRow: true, showTotalsRow: false, styleName: 'table-default-0', styleDefinition: SHEET_TABLE_BUILTIN_THEMES['table-default-0'] }],
  } } }
  const book = normalizeWorkbook(raw), sheet = book.sheets[0]
  initializeWorkbookCellStyles(book)
  const header = resolveSheetCellStyle(sheet, 1, 1, sheet.cells['1:1'], book)
  assert.equal(header.fill, '#6280F9'); assert.equal(header.font.color, '#FFFFFF'); assert.equal(header.font.family, 'Calibri')
  const direct = resolveSheetCellStyle(sheet, 2, 1, sheet.cells['2:1'], book)
  assert.equal(direct.fill, '#ddccaa'); assert.equal(direct.font.family, 'Arial'); assert.equal(direct.font.bold, true)
  assert.equal(resolveSheetCellStyle(sheet, 4, 2, sheet.cells['4:2'], book).fill, '#DCE4FF')
})

test('Office snapshots export base and direct styles while the document retains its current theme presentation', () => {
  const { book, sheet } = fixture(); sheet.cells['4:2'] = createCell(4, 2, 42)
  refreshWorkbookCellStyles(book, undefined, false)
  assert.equal(sheet.cells['4:2'].style.fill, '#DCE4FF')
  const before = cloneModel(book), candidate = workbookTableThemeExportContext(book)
  assert.equal(candidate.sheets[0].cells['4:2'].style.fill, null)
  assert.deepEqual(candidate.sheets[0].cells['4:2'].authoredStyle, {})
  assert.deepEqual(book, before)
})

test('an upper section can explicitly disable inherited wrapping without retaining a conflicting strategy', () => {
  const { book, sheet, table } = fixture()
  table.styleDefinition = { name: table.styleName, wholeStyle: { wrapStrategy: 'wrap' }, headerRowStyle: { wrap: false } }
  const header = resolveSheetCellStyle(sheet, 1, 1, undefined, book), data = resolveSheetCellStyle(sheet, 2, 1, undefined, book)
  assert.equal(header.wrap, false); assert.equal(header.wrapStrategy, 'overflow')
  assert.equal(data.wrap, true); assert.equal(data.wrapStrategy, 'wrap')
})

test('native table dependencies survive normalization as detached theme XML and indexed colors', () => {
  const source = { styleXml: '<tableStyle/>', differentialFormatsXml: ['<dxf/>'], themeXml: '<a:theme/>', indexedColors: ['123abc', 'FF654321'] }
  const raw = { fileName: 'native.xlsx', format: 'xlsx', parserVersion: 'draft', payload: { data: {
    sheets: [{ name: 'Data', cells: [] }], tables: [{ id: 'orders', name: 'Orders', sheetIndex: 0,
      range: { startRow: 0, startCol: 0, endRow: 2, endCol: 0 }, columns: [{ id: 'input', name: 'Input' }],
      showHeaderRow: true, showTotalsRow: false, styleName: 'Custom', nativeStyleSource: source }],
  } } }
  const normalized = normalizeWorkbook(raw), retained = normalized.tables[0].nativeStyleSource
  assert.deepEqual(retained, source); retained.indexedColors[0] = 'FFFFFF'; retained.differentialFormatsXml.push('<dxf/>')
  assert.equal(source.indexedColors[0], '123abc'); assert.equal(source.differentialFormatsXml.length, 1)
  assert.equal(workbookTableThemeExportContext(normalized).tables[0].nativeStyleSource.themeXml, '<a:theme/>')
})

test('native table palette normalization rejects sparse, malformed and oversized dependencies', () => {
  for (const indexedColors of [Array(1), ['#123456'], ['FF00GG00'], ['12345'], Array(257).fill('FF123456')]) {
    const raw = { fileName: 'native.xlsx', format: 'xlsx', parserVersion: 'draft', payload: { data: {
      sheets: [{ name: 'Data', cells: [] }], tables: [{ id: 'orders', name: 'Orders', sheetIndex: 0,
        range: { startRow: 0, startCol: 0, endRow: 2, endCol: 0 }, columns: [{ id: 'input', name: 'Input' }],
        showHeaderRow: true, showTotalsRow: false, styleName: 'Custom',
        nativeStyleSource: { styleXml: '<tableStyle/>', differentialFormatsXml: [], indexedColors } }],
    } } }
    assert.throws(() => normalizeWorkbook(raw), /TABLE_THEME/)
  }
})
