import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankSheet, createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { captureSheetClipboard, assertSheetClipboardSnapshot, createSheetClipboardPastePlan, applySheetClipboardPastePlan } from '../src/features/sheet-workbench/sheet-clipboard.ts'
import { sheetClipboardTableCopyContext } from '../src/features/sheet-workbench/sheet-clipboard-table-bindings.ts'
import { remapCopiedFormulaTableReferences } from '../src/features/formula/formula-table-copy.ts'
import { captureTableThemeDependencies, importTableThemeDependencies, remapCopiedTableTheme, assertCopiedTableThemes } from '../src/features/sheet-tables/sheet-table-copy-themes.ts'
import { sheetImageResourceFromDataUrl } from '../src/features/sheet-images/sheet-image-source.ts'
import { sheetImagePng } from './fixtures/sheet-image-fixture.mjs'

// Deferred contracts. No business code or assertions were executed this phase.
const range = (col = 0) => ({ startRow: 0, endRow: 3, startCol: col, endCol: col + 1 })
function fixture() {
  const book = createBlankWorkbook(); book.id = 'source'; book.calculationMode = 'manual'
  const sheet = book.sheets[0]; sheet.id = book.activeSheetId = 'source-data'; sheet.name = 'Data'; sheet.rowCount = 20; sheet.columnCount = 12
  for (let row = 0; row < 4; row++) for (let col = 0; col < 2; col++) sheet.cells[`${row}:${col}`] = createCell(row, col, row ? row * 10 : col ? 'Amount' : 'Item')
  const formula = '=SUM(Orders[Amount])+A2', cell = createCell(4, 1, 70); cell.formula = formula
  cell.authoredStyleReference = 'Named'; cell.metadata = { nativeFormula: { type: 'array', formula, attributes: { aca: '1' } } }
  const table = { id: 'orders', name: 'Orders', sheetId: sheet.id, range: range(), columns: [{ id: 'item', name: 'Item' },
    { id: 'amount', name: 'Amount', totalsRowFunction: 'custom', totalsRowFormula: formula, totalsRowFormulaIsArray: true }],
  showHeaderRow: true, showTotalsRow: false, styleName: 'table-custom-1', totalsRowSource: { version: 1,
    columns: { amount: { cell, columnFormula: formula, formulaIsArray: true, styles: { Named: { fill: '#112233' } } } } } }
  book.tables = [table]; book.styles = { Named: { fill: '#112233' } }
  book.rangeThemes = { 'table-custom-1': { name: 'table-custom-1', headerRowStyle: { fill: '#445566' }, lastRowStyle: null } }
  const copy = () => captureSheetClipboard(book, { unitId: book.id, sheetId: sheet.id, range: range() })
  const target = () => {
    const book = createBlankWorkbook(); book.id = 'target'; book.calculationMode = 'manual'
    book.sheets[0].id = book.activeSheetId = 'target-data'; book.sheets[0].name = 'Destination'
    return book
  }
  const paste = (model, clipboard, mode = 'all', col = 4) => createSheetClipboardPastePlan(model,
    { unitId: model.id, sheetId: model.activeSheetId, range: range(col) }, clipboard, mode, { userId: 'local-user' })
  return { book, sheet, table, cell, copy, target, paste }
}

test('captured bare table bindings use the real source scope after source closure and ignore target name shadowing', () => {
  const { book, copy, target } = fixture(), other = createBlankSheet('Other'); other.id = 'other'; book.sheets.push(other)
  other.metadata = { definedNames: [{ name: 'Orders', refersTo: '=42' }] }
  const snapshot = copy(), model = target(); model.metadata.definedNames = [{ name: 'Orders', refersTo: '=99' }]
  book.metadata.definedNames = [{ name: 'Orders', refersTo: '=100' }]
  const context = sheetClipboardTableCopyContext(snapshot, model, 'Destination'), names = new Map([['Orders', 'Orders_2']])
  assert.equal(remapCopiedFormulaTableReferences('=SUM(Orders)', names, context), '=SUM(Orders_2)')
  assert.equal(remapCopiedFormulaTableReferences('=Other!Orders', names, context), '=Other!Orders')
  assert.equal(remapCopiedFormulaTableReferences('=Data!Orders[Amount]', names, context), "='Destination'!Orders_2[Amount]")
})

test('a real source global definition shadows bare tokens while explicit structured selectors still copy', () => {
  const { book, copy, target } = fixture(); book.metadata.definedNames = [{ name: 'Orders', refersTo: '=42' }]
  const snapshot = copy(), context = sheetClipboardTableCopyContext(snapshot, target(), 'Destination')
  assert.equal(remapCopiedFormulaTableReferences('=Orders+SUM(Orders[Amount])', new Map([['Orders', 'Fresh']]), context), '=Orders+SUM(Fresh[Amount])')
})

test('scope admission rejects missing copied names, unknown sheets, duplicates and unrelated declarations', () => {
  const { copy } = fixture()
  for (const change of [scope => { scope.tables = [] }, scope => { scope.tables[0].shadowedSheetNames = ['Missing'] },
    scope => { scope.tables.push(cloneModel(scope.tables[0])) }, scope => { scope.tables[0].name = 'Unrelated' },
    scope => { scope.tables[0].globalShadowed = 'false' }]) {
    const snapshot = copy(); change(snapshot.source.tableFormulaScope); assert.throws(() => assertSheetClipboardSnapshot(snapshot))
  }
})

test('an older foreign snapshot refuses ambiguous bare rebinding but still copies explicit table selectors', () => {
  const { copy, target } = fixture(), snapshot = copy(); delete snapshot.source.tableFormulaScope
  const context = sheetClipboardTableCopyContext(snapshot, target(), 'Destination'), names = new Map([['Orders', 'Fresh']])
  assert.throws(() => remapCopiedFormulaTableReferences('=SUM(Orders)', names, context), /重新复制/)
  assert.equal(remapCopiedFormulaTableReferences('=SUM(Orders[Amount])', names, context), '=SUM(Fresh[Amount])')
})

test('the real same-workbook paste rekeys hidden CSE content, translates relative references and avoids defined-name collisions', () => {
  const { book, copy, paste } = fixture(); book.metadata.definedNames = [{ name: 'Orders_2', refersTo: '=1' }]
  const before = cloneModel(book), plan = paste(book, copy()); assert.equal(plan.result.accepted, true)
  const next = cloneModel(book); applySheetClipboardPastePlan(next, plan)
  const table = next.tables.find(table => table.id !== 'orders'), saved = table.totalsRowSource.columns[table.columns[1].id]
  assert.equal(table.name, 'Orders_3'); assert.equal(saved.cell.formula, '=SUM(Orders_3[Amount])+E2')
  assert.equal(saved.columnFormula, table.columns[1].totalsRowFormula); assert.equal(saved.cell.metadata.nativeFormula.formula, saved.cell.formula)
  assert.equal(saved.cell.metadata.nativeFormula.attributes.aca, '1'); assert.equal(saved.cell.id, '4:5')
  assert.equal(next.sheets[0].cells['4:5'], undefined); assert.notEqual(table.columns[1].id, 'amount'); assert.deepEqual(book, before)
})

test('foreign paste imports conflicting named styles and catalog themes through the publishable plan', () => {
  const { book, copy, target, paste } = fixture(), model = target(); model.styles = { Named: { fill: '#FFFFFF' } }
  model.rangeThemes = { 'table-custom-1': { name: 'table-custom-1', headerRowStyle: { fill: '#ABCDEF' } } }
  const before = cloneModel(model), plan = paste(model, copy()); assert.deepEqual(model, before)
  applySheetClipboardPastePlan(model, plan)
  const table = model.tables[0], saved = table.totalsRowSource.columns[table.columns[1].id]
  assert.notEqual(table.styleName, 'table-custom-1'); assert.equal(model.rangeThemes[table.styleName].headerRowStyle.fill, '#445566')
  assert.equal(model.rangeThemes['table-custom-1'].headerRowStyle.fill, '#ABCDEF')
  assert.notEqual(saved.cell.authoredStyleReference, 'Named'); assert.equal(model.styles[saved.cell.authoredStyleReference].fill, '#112233')
  assert.equal(model.styles.Named.fill, '#FFFFFF'); assert.equal(model.sheets[0].cells['4:5'], undefined)
  assert.equal(book.tables[0].styleName, 'table-custom-1')
})

test('formats-only paste does not import a table or its theme directory', () => {
  const { copy, target, paste } = fixture(), model = target(), plan = paste(model, copy(), 'formats')
  applySheetClipboardPastePlan(model, plan)
  assert.equal(model.tables?.length ?? 0, 0); assert.equal(model.rangeThemes, undefined)
})

test('foreign equal theme definitions remain independent and independent inline definitions do not acquire a catalog binding', () => {
  const { book, table } = fixture(), target = { rangeThemes: cloneModel(book.rangeThemes) }
  const bindings = importTableThemeDependencies(target, captureTableThemeDependencies(book, [table]), false)
  const next = cloneModel(table); remapCopiedTableTheme(next, bindings)
  assert.notEqual(next.styleName, table.styleName); target.rangeThemes[next.styleName].headerRowStyle.fill = '#000000'
  assert.equal(target.rangeThemes[table.styleName].headerRowStyle.fill, '#445566')
  const inline = { ...cloneModel(table), styleDefinition: cloneModel(book.rangeThemes[table.styleName]) }
  assert.deepEqual(Object.keys(captureTableThemeDependencies(book, [inline])), [])
  remapCopiedTableTheme(inline, bindings); assert.equal(inline.styleName, table.styleName)
})

test('an older foreign custom theme cannot silently bind a target homonym and planning leaves the target untouched', () => {
  const { copy, target, paste } = fixture(), snapshot = copy(), model = target(); delete snapshot.workbookResources.rangeThemes
  model.rangeThemes = { 'table-custom-1': { name: 'table-custom-1', headerRowStyle: { fill: '#FFFFFF' } } }
  const before = cloneModel(model); assert.throws(() => paste(model, snapshot), /TABLE_THEME_COPY_MISSING/); assert.deepEqual(model, before)
})

test('copied theme admission rejects mismatched names, non-JSON state and per-theme overflow', () => {
  assert.throws(() => assertCopiedTableThemes({ a: { name: 'b' } }))
  assert.throws(() => assertCopiedTableThemes({ a: { name: 'a', metadata: { number: Infinity } } }))
  assert.throws(() => assertCopiedTableThemes({ a: { name: 'a', metadata: { text: 'x'.repeat(1024 * 1024) } } }))
})

test('hidden typed rich and inline-media content survives a real copy without entering the physical grid', () => {
  const { book, table, cell, copy, target, paste } = fixture()
  table.columns[1].totalsRowFormula = null; table.columns[1].totalsRowFunction = 'none'; table.columns[1].totalsRowFormulaIsArray = false
  const saved = table.totalsRowSource.columns.amount; saved.columnFormula = null; saved.formulaIsArray = false
  cell.formula = null; cell.value = false; cell.display = 'FALSE'; cell.metadata = { author: { unknown: [1, '1', null] } }
  cell.richText = [{ text: 'kept 😀', bold: true }]; cell.image = { id: 'hidden-image', resource: sheetImageResourceFromDataUrl(sheetImagePng, 'hidden.png', 'hidden-media'), altText: 'kept', title: '' }
  const model = target(); applySheetClipboardPastePlan(model, paste(model, copy()))
  const next = model.tables[0], content = next.totalsRowSource.columns[next.columns[1].id].cell
  assert.equal(content.value, false); assert.equal(content.richText[0].text, 'kept 😀'); assert.equal(content.image.resource.source, cell.image.resource.source)
  assert.notEqual(content.image.id, cell.image.id); assert.deepEqual(content.metadata.author, cell.metadata.author)
  assert.equal(model.sheets[0].cells['4:5'], undefined); assert.equal(book.tables[0].totalsRowSource.columns.amount.cell.id, '4:1')
})

test('clipboard hidden author data rejects nonfinite scalars and accessors or JSON conversions before cloning can change them', () => {
  const { copy } = fixture()
  for (const kind of ['number', 'getter', 'toJSON']) {
    const snapshot = copy(), saved = snapshot.workbookResources.tables[0].totalsRowSource.columns.amount
    let calls = 0
    if (kind === 'number') saved.cell.value = Infinity
    if (kind === 'getter') Object.defineProperty(saved.cell.metadata, 'author', { enumerable: true, get() { calls++; return {} } })
    if (kind === 'toJSON') Object.defineProperty(saved.cell.metadata, 'toJSON', { value() { calls++; return {} } })
    assert.throws(() => assertSheetClipboardSnapshot(snapshot)); assert.equal(calls, 0)
  }
})
