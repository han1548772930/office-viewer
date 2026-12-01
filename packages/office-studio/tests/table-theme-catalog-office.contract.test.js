import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { workbookTableThemeExportContext } from '../src/features/sheet-tables/sheet-table-export-context.ts'
import { normalizeWorkbook } from '../src/parser/workbookNormalizer.ts'
import { normalizeWorkbookNativeTableTheme, normalizeWorkbookNativeTableThemes, normalizeWorkbookTableThemes } from '../src/parser/workbookTableThemes.ts'
import { resolveSheetCellStyle } from '../src/features/sheet-workbench/sheet-style-inheritance.ts'

// Deferred source contracts, including genuine API/history integration. Run later.
const catalog = () => Object.fromEntries([
  ['table-custom-10', { name: 'table-custom-10', headerRowStyle: { fill: '#112233' }, firstRowStyle: { fill: '#ABCDEF' } }],
  ['table-custom-2', { name: 'table-custom-2', headerRowStyle: { fill: '#445566' }, metadata: { unused: true } }],
])
const native = () => ({ styleXml: '<tableStyle/>', differentialFormatsXml: ['<dxf/>'], themeXml: '<a:theme/>', indexedColors: ['123abc'] })
function table(id, startRow = 0) {
  return { id, name: id, sheetIndex: 0, range: { startRow, endRow: startRow + 3, startCol: 0, endCol: 1 },
    columns: [{ id: 'input', name: 'Input' }, { id: 'double', name: 'Double' }], showHeaderRow: true, showTotalsRow: false, styleName: 'table-custom-10' }
}
function envelope() {
  return { format: 'xlsx', fileName: 'catalog.xlsx', parserVersion: 'draft', payload: { data: {
    sheets: [{ name: 'Data', cells: [{ row: 1, col: 0, value: 10 }] }], tables: [table('Orders'), table('Peer', 6)],
    rangeThemes: catalog(), rangeThemeOrder: ['table-custom-10', 'table-custom-2'],
  } } }
}

test('derived export bindings distinguish shared catalog use from equal independent inline definitions', () => {
  const book = createBlankWorkbook(); book.id = 'catalog-export'; book.rangeThemes = catalog()
  book.tables = [table('Orders'), { ...table('Inline', 6), styleDefinition: cloneModel(book.rangeThemes['table-custom-10']) }]
  for (const item of book.tables) { item.sheetId = book.sheets[0].id; delete item.sheetIndex }
  const before = cloneModel(book), output = workbookTableThemeExportContext(book)
  assert.deepEqual(output.rangeThemeOrder, ['table-custom-10', 'table-custom-2'])
  assert.equal(output.tables[0].styleCatalogName, 'table-custom-10'); assert.equal(output.tables[1].styleCatalogName, undefined)
  output.tables[0].styleDefinition.headerRowStyle.fill = '#FFFFFF'; assert.deepEqual(book, before)
})

test('normalization restores explicit catalog order and detached definitions, including unused themes', () => {
  const source = envelope(), value = normalizeWorkbook(source)
  assert.deepEqual(Object.keys(value.rangeThemes), ['table-custom-10', 'table-custom-2'])
  assert.equal(value.rangeThemes['table-custom-2'].metadata.unused, true)
  value.rangeThemes['table-custom-10'].headerRowStyle.fill = '#FFFFFF'
  assert.equal(source.payload.data.rangeThemes['table-custom-10'].headerRowStyle.fill, '#112233')
})

test('a reopened table stays a live catalog consumer while independent native and inline sources keep ownership', () => {
  const raw = envelope(); raw.payload.data.tables.push({ ...table('Native', 12), nativeStyleSource: native() })
  raw.payload.data.tables.push({ ...table('Inline', 18), styleDefinition: { name: 'table-custom-10', headerRowStyle: { fill: '#654321' } } })
  const book = normalizeWorkbook(raw), sheet = book.sheets[0]
  book.rangeThemes['table-custom-10'].headerRowStyle.fill = '#AABBCC'
  assert.equal(resolveSheetCellStyle(sheet, 0, 0, undefined, book).fill, '#AABBCC')
  assert.equal(resolveSheetCellStyle(sheet, 6, 0, undefined, book).fill, '#AABBCC')
  assert.equal(resolveSheetCellStyle(sheet, 18, 0, undefined, book).fill, '#654321')
  assert.ok(book.tables[2].nativeStyleSource); assert.equal(book.tables[0].styleDefinition, undefined)
})

test('native unreferenced styles retain independent XML resources and consume the common source byte budget', () => {
  const source = native(), raw = envelope(); raw.payload.data.nativeTableThemes = { Independent: source }
  const value = normalizeWorkbook(raw); value.nativeTableThemes.Independent.indexedColors[0] = 'FFFFFF'
  value.nativeTableThemes.Independent.differentialFormatsXml.push('<dxf/>')
  assert.equal(source.indexedColors[0], '123abc'); assert.equal(source.differentialFormatsXml.length, 1)
  const budget = { bytes: 64 * 1024 * 1024 - 1 }
  assert.throws(() => normalizeWorkbookNativeTableTheme(source, budget), /TABLE_THEME_LIMIT/)
  assert.equal(budget.bytes, 64 * 1024 * 1024 - 1)
})

test('invalid catalog order, identity, sparse data and case-colliding native names reject without partial model output', () => {
  for (const order of [['table-custom-10'], ['table-custom-10', 'table-custom-10'], ['table-custom-10', 'missing'], Array(2)]) {
    assert.throws(() => normalizeWorkbookTableThemes(catalog(), order), /TABLE_THEME_CATALOG/)
  }
  const changed = catalog(); changed['table-custom-2'].name = 'Different'
  assert.throws(() => normalizeWorkbookTableThemes(changed, undefined), /TABLE_THEME_CATALOG/)
  assert.throws(() => normalizeWorkbookNativeTableThemes({ Mixed: native(), mixed: native() }, { bytes: 0 }), /TABLE_THEME_CATALOG/)
  assert.throws(() => normalizeWorkbookNativeTableTheme({ ...native(), differentialFormatsXml: Array(1) }, { bytes: 0 }), /TABLE_THEME/)
})

test('unused native resources survive full snapshot adoption and another detached Office export context', () => {
  const raw = envelope(); raw.payload.data.nativeTableThemes = { Independent: native() }
  const book = normalizeWorkbook(raw), before = structuredClone(book), output = workbookTableThemeExportContext(book)
  assert.deepEqual(output.nativeTableThemes, before.nativeTableThemes); assert.deepEqual(book, before)
  assert.equal(Object.keys(output.rangeThemes).length, 2)
})

let server, module
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  module = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
})
afterAll(async () => { await server?.close() })

test('a parser-normalized shared catalog can be edited through one command with complete undo redo and save reopen', t => {
  const model = normalizeWorkbook(envelope()), studio = new module.OfficeStudio({ workbook: model }); t.onTestFinished(() => studio.dispose())
  const api = module.FOffice.newAPI(studio), book = api.getActiveWorkbook(), before = studio.editor.history.units[book.getId()].undo.length
  studio.executeCommandSync(module.SHEET_TABLE_THEME_COMMANDS.add, { unitId: book.getId(), tableId: model.tables[0].id,
    themeStyleJson: { ...catalog()['table-custom-10'], headerRowStyle: { fill: '#AABBCC' } } })
  const check = color => {
    const current = studio.getWorkbookModel(book.getId()), sheet = current.sheets[0]
    assert.equal(resolveSheetCellStyle(sheet, 0, 0, sheet.cells['0:0'], current).fill, color)
    assert.equal(resolveSheetCellStyle(sheet, 6, 0, sheet.cells['6:0'], current).fill, color)
  }
  check('#AABBCC'); assert.equal(studio.editor.history.units[book.getId()].undo.length, before + 1)
  book.undo(); check('#112233'); book.redo(); check('#AABBCC')
  const reopened = api.createWorkbook({ ...book.save(), id: 'catalog-internal-reopened' })
  assert.deepEqual(Object.keys(reopened.save().rangeThemes), ['table-custom-10', 'table-custom-2'])
})

test('catalog-independent native resources stay unchanged when a selected shared theme is deleted and undone', t => {
  const raw = envelope(); raw.payload.data.nativeTableThemes = { 'table-custom-10': native() }
  const model = normalizeWorkbook(raw), studio = new module.OfficeStudio({ workbook: model }); t.onTestFinished(() => studio.dispose())
  const api = module.FOffice.newAPI(studio), book = api.getActiveWorkbook(), source = cloneModel(model.nativeTableThemes)
  studio.executeCommandSync(module.SHEET_TABLE_THEME_COMMANDS.remove, { unitId: book.getId(), tableId: model.tables[0].id, themeName: 'table-custom-10' })
  assert.equal(studio.getWorkbookModel(book.getId()).rangeThemes['table-custom-10'], undefined)
  assert.deepEqual(studio.getWorkbookModel(book.getId()).nativeTableThemes, source)
  book.undo(); assert.ok(studio.getWorkbookModel(book.getId()).rangeThemes['table-custom-10'])
  assert.deepEqual(studio.getWorkbookModel(book.getId()).nativeTableThemes, source)
})
