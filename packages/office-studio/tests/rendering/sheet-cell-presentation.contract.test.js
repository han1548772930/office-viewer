import assert from 'node:assert/strict'
import { test } from 'vitest'
import { computed, reactive, ref } from 'vue'
import { OfficeStudio, FOffice } from '../../src/index.ts'
import { createSheetCellPresentationReader } from '../../src/components/spreadsheet/sheet-cell-presentation.ts'
import { sheetViewCellAt, toExcelWorkbookView } from '../../src/services/excelViewAdapter.ts'
import { composeSheetCellStyles } from '../../src/features/sheet-workbench/sheet-style-inheritance.ts'
import { SpreadsheetGeometry } from '../../src/rendering/spreadsheet/layout.ts'
import { createSpreadsheetScene } from '../../src/rendering/spreadsheet/scene.ts'

function fixture() {
  const sheet = reactive({ id: 'imported', name: 'Sheet1', rowCount: 1000, columnCount: 20,
    cells: { A1: { value: 'title', rawValue: 'title', authoredStyleReference: 'xlsx-1', authoredStyle: {} } },
    styles: { 'xlsx-1': { font: { size: 12, family: 'Microsoft YaHei' }, border: { bottom: { color: '#000000', style: 'thin' } } } },
    defaultStyle: { font: { size: 11 } }, rowStyles: {}, columnStyles: {}, rowStyleSpans: [], columnStyleSpans: [] })
  return { sheet, read: createSheetCellPresentationReader(() => sheet) }
}

test('scroll frames reuse effective cells without populating the sparse imported model', () => {
  const { sheet, read } = fixture(), original = JSON.stringify(sheet), first = read(0, 0), blank = read(300, 4)
  for (let frame = 0; frame < 90; frame++) { assert.equal(read(0, 0), first); assert.equal(read(300, 4), blank) }
  assert.deepEqual(first, sheetViewCellAt(sheet, 0, 0)); assert.deepEqual(blank, sheetViewCellAt(sheet, 300, 4))
  assert.equal(JSON.stringify(sheet), original)
})

test('nested edits, style catalog removal/rebind and cell deletion invalidate presentation', () => {
  const { sheet, read } = fixture(), unrelated = read(0, 1), original = read(0, 0)
  sheet.styles['xlsx-1'].font.size = 18
  assert.equal(read(0, 0).fontSize, 18); assert.notEqual(read(0, 0), original); assert.equal(read(0, 1), unrelated)
  sheet.cells.A1.value = 'changed'; sheet.cells.A1.rawValue = 'changed'
  assert.equal(read(0, 0).rawValue, 'changed')
  delete sheet.styles['xlsx-1']; assert.equal(read(0, 0).fontSize, 11)
  sheet.styles['xlsx-1'] = { font: { size: 24 } }; assert.equal(read(0, 0).fontSize, 24)
  delete sheet.cells.A1; assert.equal(read(0, 0).value, ''); assert.equal(read(0, 0).fontSize, 11)
})

test('empty cells track workbook, sheet, axis defaults and priority without stale formatting', () => {
  const { sheet, read } = fixture()
  const verify = () => assert.deepEqual(read(5, 3), sheetViewCellAt(sheet, 5, 3))
  verify(); sheet.workbookDefaultStyle = { font: { bold: true } }; verify(); assert.equal(read(5, 3).bold, true)
  sheet.defaultStyle.font.size = 15; verify(); assert.equal(read(5, 3).fontSize, 15)
  sheet.rowStyleSpans.push({ start: 3, end: 9, value: { fill: '#ff0000' } }); verify()
  sheet.columnStyles[3] = { fill: '#00ff00' }; verify(); assert.equal(read(5, 3).background, '#ff0000')
  sheet.rowStylePriority = false; verify(); assert.equal(read(5, 3).background, '#00ff00')
  sheet.columnStyles[3].fill = '#0000ff'; verify(); assert.equal(read(5, 3).background, '#0000ff')
  delete sheet.columnStyles[3]; verify(); assert.equal(read(5, 3).background, '#ff0000')
  sheet.columnStyles[3] = { fill: '#0000ff' }; verify(); assert.equal(read(5, 3).background, '#0000ff')
  sheet.rowStyles[5] = { font: { italic: true } }; verify(); assert.equal(read(5, 3).italic, true)
})

test('range and table presentation track custom theme catalog additions and removals', () => {
  const { sheet, read } = fixture()
  sheet.rangeThemes = {}
  sheet.rangeThemeRules = [{ themeName: 'author-range', range: { startRow: 0, endRow: 2, startCol: 0, endCol: 2 } }]
  sheet.tables = [{ sheetId: sheet.id, styleName: 'author-table', range: { startRow: 4, endRow: 6, startCol: 0, endCol: 2 } }]
  assert.equal(read(1, 1).background, null)
  assert.equal(read(5, 1).background, null)
  sheet.rangeThemes['author-range'] = { wholeStyle: { fill: '#ff0000' } }
  sheet.rangeThemes['author-table'] = { wholeStyle: { fill: '#00ff00' } }
  assert.equal(read(1, 1).background, '#ff0000')
  assert.equal(read(5, 1).background, '#00ff00')
  delete sheet.rangeThemes['author-range']
  delete sheet.rangeThemes['author-table']
  assert.equal(read(1, 1).background, null)
  assert.equal(read(5, 1).background, null)
})

test('cell styles and author data survive repeated scene paints at scroll, zoom, merge and freeze boundaries', () => {
  const { sheet, read } = fixture()
  sheet.merges = ['A1:D2']; sheet.freeze = { columns: 1, rows: 1, firstRow: 0, firstColumn: 0 }
  const geometry = new SpreadsheetGeometry(sheet), original = JSON.stringify(sheet)
  for (const zoom of [.5, 1, 1.15, 2]) for (const scrollTop of [0, 25, 300, 0]) {
    const viewport = { width: 700, height: 400, scrollLeft: 25, scrollTop, zoom }, options = { activeCell: 'A1', selectedCells: [] }
    assert.deepEqual(createSpreadsheetScene(geometry, viewport, { ...options, cellAt: read }), createSpreadsheetScene(geometry, viewport, options))
  }
  assert.equal(JSON.stringify(sheet), original)
})

test('cache stays bounded and replacement sheets cannot inherit stale cells with the same ID', () => {
  const { sheet } = fixture(), current = ref(sheet), read = createSheetCellPresentationReader(() => current.value, 2)
  const first = read(0, 0); read(1, 0); read(2, 0); assert.notEqual(read(0, 0), first)
  current.value = { ...sheet, cells: { A1: { value: 'replacement' } } }
  assert.equal(read(0, 0).value, 'replacement'); assert.equal(sheet.cells.A1.value, 'title')
})

test('real Facade editing, undo, redo and reopened workbook refresh the Canvas reader', () => {
  const studio = new OfficeStudio(), api = FOffice.newAPI(studio), book = api.getActiveWorkbook(), range = book.getActiveSheet().getRange('A1')
  const view = computed(() => toExcelWorkbookView(studio.editor.workbook.model)), read = createSheetCellPresentationReader(() => view.value.sheets[0])
  try {
    range.setValue('initial'); const before = read(0, 0)
    range.setValue('changed'); assert.equal(read(0, 0).value, 'changed')
    book.undo(); assert.deepEqual(read(0, 0), before)
    book.redo(); assert.equal(read(0, 0).value, 'changed')
    api.createWorkbook({ ...book.save(), id: 'reopened-cell-presentation' }); assert.equal(read(0, 0).value, 'changed')
  } finally { studio.dispose() }
})

test('style composition keeps null/false/zero semantics and detaches nested author properties', () => {
  const source = { font: { bold: true }, fill: '#ff0000', border: { bottom: { color: 'red' } }, protection: { locked: true }, metadata: { native: [1] } }
  const result = composeSheetCellStyles(source, { font: { bold: false }, fill: null, rotation: 0, wrap: false })
  assert.equal(result.font.bold, false); assert.equal(result.fill, null); assert.equal(result.rotation, 0); assert.equal(result.wrap, false)
  result.border.bottom.color = 'blue'; result.protection.locked = false; result.metadata.native.push(2)
  assert.equal(source.border.bottom.color, 'red'); assert.equal(source.protection.locked, true); assert.deepEqual(source.metadata.native, [1])
})
