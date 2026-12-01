import { OfficeStudio } from '../../src/api/office-studio.ts'
import { FOffice } from '../../src/api/facade.ts'
import { createBlankWorkbook, createCell } from '../../src/domain/model.ts'
import { cloneModel } from '../../src/domain/serialization.ts'
import { SHEET_TABLE_THEME_COMMANDS } from '../../src/features/sheet-tables/sheet-table-theme.ts'
import { resolveSheetCellStyle } from '../../src/features/sheet-workbench/sheet-style-inheritance.ts'
import { exportOfficeModel, resetOfficeWriter } from '../../src/services/exportService.ts'
import { parseOfficeFile, resetParser } from '../../src/services/wasmAdapter.ts'

// Deferred real Facade -> writer Worker/WASM -> XLSX -> parser -> Facade
// contracts. No mock parser, writer, exported XML, or product UI is installed.
const json = value => JSON.parse(JSON.stringify(value))
const source = () => ({
  styleXml: '<tableStyle xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="table-custom-10"><tableStyleElement type="wholeTable" dxfId="0"/></tableStyle>',
  differentialFormatsXml: ['<dxf xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><font><color rgb="FF998877"/></font></dxf>'],
})
function model(empty) {
  const book = createBlankWorkbook(); book.id = 'catalog-office'; book.name = 'Catalog Office IO'
  const sheet = book.sheets[0]; sheet.rowCount = 32; sheet.columnCount = 8
  book.rangeThemes = Object.fromEntries([
    ['table-custom-10', { name: 'table-custom-10', headerRowStyle: { fill: '#112233' }, firstRowStyle: { fill: '#ABCDEF' } }],
    ['table-custom-2', { name: 'table-custom-2', headerRowStyle: { fill: '#445566' }, metadata: { author: 'unused <&> 主题' } }],
  ])
  // The independent native style deliberately uses the catalog's author name.
  // Only proven native identity, rather than a matching name, may bind tables.
  book.nativeTableThemes = { 'table-custom-10': source() }
  book.tables = empty ? [] : ['Orders', 'Peer', 'Inline'].map((name, index) => {
    const startRow = index * 6
    for (const [row, col, value] of [[startRow, 0, 'Item'], [startRow, 1, 'Amount'], [startRow + 1, 0, name], [startRow + 1, 1, 10]]) {
      sheet.cells[`${row}:${col}`] = createCell(row, col, value)
    }
    return { id: name, name, sheetId: sheet.id, range: { startRow, endRow: startRow + 3, startCol: 0, endCol: 1 },
      columns: [{ id: `${name}-item`, name: 'Item' }, { id: `${name}-amount`, name: 'Amount' }],
      meta: { table: name, nested: [0, false, null, 'A <&> 😀'] },
      showHeaderRow: true, showTotalsRow: false, styleName: 'table-custom-10',
      ...(name === 'Orders' ? { showFirstColumn: true } : name === 'Peer' ? { showFirstColumn: false } : {}),
      ...(name === 'Inline' ? { styleDefinition: cloneModel(book.rangeThemes['table-custom-10']) } : {}) }
  })
  return book
}
function headers(studio, id) {
  const book = studio.getWorkbookModel(id), sheet = book.sheets[0]
  return (book.tables ?? []).map(table => resolveSheetCellStyle(sheet, table.range.startRow, table.range.startCol,
    sheet.cells[`${table.range.startRow}:${table.range.startCol}`], book).fill)
}
async function read(bytes, id) {
  const parsed = await parseOfficeFile(new File([bytes], `${id}.xlsx`), { unitId: id })
  if (parsed.kind !== 'workbook') throw new Error('The real parser did not return a workbook')
  return parsed
}
window.tableThemeCatalogOffice = {
  async copiedHiddenTotalsRoundtrip() {
    const original = new OfficeStudio({ workbook: model(false) }); let reopened
    try {
      const source = FOffice.newAPI(original).getActiveWorkbook(), sourceSheet = source.getActiveSheet(), handle = sourceSheet.getTableById('Orders')
      handle.setDesign({ showTotalsRow: true, totalsColumns: [{ columnId: 'Orders-amount', function: 'custom', formula: '=SUM(Orders[Amount])', formulaIsArray: true }] })
      sourceSheet.getRange('A5').setValue(42)
      const sourceModel = original.getWorkbookModel(source.getId()), sourceCell = sourceModel.sheets[0].cells['4:1']
      sourceModel.styles = { ...sourceModel.styles, HiddenNamed: { fill: '#445566' } }; sourceCell.authoredStyleReference = 'HiddenNamed'; sourceCell.authoredStyle = {}
      handle.setTotalsRowVisible(false)
      const copied = original.executeCommandSync('sheet.command.copy', { unitId: source.getId(), sheetId: sourceSheet.getSheetId(),
        range: { startRow: 0, endRow: 3, startCol: 0, endCol: 1 } })
      if (!copied.accepted) throw new Error('Real source copy was refused')
      const targetInput = model(true); targetInput.id = 'foreign-target'; targetInput.styles = { HiddenNamed: { fill: '#FFFFFF' } }
      targetInput.rangeThemes['table-custom-10'].headerRowStyle.fill = '#FFFFFF'
      const target = original.createWorkbook(targetInput), unitId = target.id, sheetId = target.sheets[0].id
      const targetBook = FOffice.newAPI(original).getActiveWorkbook(), history = original.editor.history.units[unitId].undo.length
      const pasted = original.executeCommandSync('sheet.command.paste', { unitId, sheetId, clipboardId: copied.clipboard.id,
        range: { startRow: 0, endRow: 3, startCol: 4, endCol: 5 } })
      if (!pasted.accepted) throw new Error('Real foreign table paste was refused')
      const all = json(targetBook.save())
      original.executeCommandSync('sheet.command.optional-paste', { unitId, sheetId, clipboardId: copied.clipboard.id, mode: 'formats' })
      const formats = json(targetBook.save())
      original.executeCommandSync('sheet.command.optional-paste', { unitId, sheetId, clipboardId: copied.clipboard.id, mode: 'all' })
      const redonePaste = json(targetBook.save()), historyDelta = original.editor.history.units[unitId].undo.length - history
      targetBook.undo(); const undone = json(targetBook.save()); targetBook.redo()
      const write = await exportOfficeModel('workbook', targetBook.save(), { modelRevision: original.getWorkbookRevision(unitId) })
      const parsed = await read(write.bytes, 'copied-hidden-totals')
      reopened = new OfficeStudio({ workbook: parsed.model }); const book = FOffice.newAPI(reopened).getActiveWorkbook(), first = json(book.save())
      const table = first.tables.find(table => table.name === 'Orders')
      book.getActiveSheet().getTableById(table.id).setTotalsRowVisible(true)
      const restored = json(book.save()), liveTable = restored.tables.find(current => current.id === table.id), point = `${liveTable.range.endRow}:5`
      const style = resolveSheetCellStyle(restored.sheets[0], liveTable.range.endRow, 5, restored.sheets[0].cells[point], restored)
      const again = await exportOfficeModel('workbook', book.save(), { modelRevision: reopened.getWorkbookRevision(book.getId()) })
      return { all, formats, redonePaste, undone, first, restored, after: json((await read(again.bytes, 'copied-hidden-restored')).model), style: json(style), historyDelta }
    } finally { reopened?.dispose(); original.dispose(); resetParser(); resetOfficeWriter() }
  },
  async hiddenTotalsRoundtrip() {
    const original = new OfficeStudio({ workbook: model(false) }); let reopened
    try {
      const book = FOffice.newAPI(original).getActiveWorkbook(), sheet = book.getActiveSheet(), handle = sheet.getTableById('Orders')
      handle.setDesign({ showTotalsRow: true, totalsColumns: [{ columnId: 'Orders-amount', function: 'custom', formula: '=SUM(Orders[Amount])', formulaIsArray: true }] })
      sheet.getRange('A5').setValue(42)
      const current = original.getWorkbookModel(book.getId()), footer = current.sheets[0].cells['4:1']
      current.styles = { ...current.styles, HiddenNamed: { fill: '#445566', font: { italic: true } } }
      footer.authoredStyleReference = 'HiddenNamed'; footer.authoredStyle = {}
      footer.metadata.nativeFormula.attributes = { aca: '1' }
      handle.setTotalsRowVisible(false)
      const hidden = json(book.save())
      const write = await exportOfficeModel('workbook', book.save(), { modelRevision: original.getWorkbookRevision(book.getId()) })
      const parsed = await read(write.bytes, 'hidden-totals-reopened')
      reopened = new OfficeStudio({ workbook: parsed.model }); const newBook = FOffice.newAPI(reopened).getActiveWorkbook()
      const first = json(newBook.save()), tableId = newBook.getTableInfoByName('Orders').id
      newBook.getActiveSheet().getTableById(tableId).setTotalsRowVisible(true)
      const restored = json(newBook.save()), table = restored.tables.find(table => table.id === tableId), point = `${table.range.endRow}:1`
      const style = resolveSheetCellStyle(restored.sheets[0], table.range.endRow, 1, restored.sheets[0].cells[point], restored)
      const writeAgain = await exportOfficeModel('workbook', newBook.save(), { modelRevision: reopened.getWorkbookRevision(newBook.getId()) })
      const again = await read(writeAgain.bytes, 'hidden-totals-restored')
      return { hidden, first, restored, after: json(again.model), style: json(style),
        write: { warnings: write.warnings, metrics: write.metrics }, parse: { diagnostics: parsed.diagnostics, task: parsed.task } }
    } finally { reopened?.dispose(); original.dispose(); resetParser(); resetOfficeWriter() }
  },
  async totalsRoundtrip() {
    const original = new OfficeStudio({ workbook: model(false) }); let reopened
    try {
      const book = FOffice.newAPI(original).getActiveWorkbook(), handle = book.getActiveSheet().getTableById('Orders')
      const before = json(book.save()), historyBefore = original.editor.history.units[book.getId()].undo.length
      handle.setDesign({ showTotalsRow: true, showColumnStripes: true, totalsColumns: [
        { columnId: 'Orders-item', function: 'none', label: 'Total' },
        { columnId: 'Orders-amount', function: 'custom', formula: '=SUM(Orders[Amount])', formulaIsArray: true },
      ] })
      const shown = json(book.save()), historyDelta = original.editor.history.units[book.getId()].undo.length - historyBefore
      book.undo(); const undone = json(book.save()); book.redo(); const redone = json(book.save())
      const write = await exportOfficeModel('workbook', book.save(), { modelRevision: original.getWorkbookRevision(book.getId()) })
      const parsed = await read(write.bytes, 'catalog-totals-reopened')
      reopened = new OfficeStudio({ workbook: parsed.model }); const newBook = FOffice.newAPI(reopened).getActiveWorkbook()
      const first = json(newBook.save())
      const writeAgain = await exportOfficeModel('workbook', newBook.save(), { modelRevision: reopened.getWorkbookRevision(newBook.getId()) })
      const again = await read(writeAgain.bytes, 'catalog-totals-final')
      return { before, shown, undone, redone, first, after: json(again.model), historyDelta,
        write: { warnings: write.warnings, metrics: write.metrics }, parse: { diagnostics: parsed.diagnostics, task: parsed.task } }
    } finally { reopened?.dispose(); original.dispose(); resetParser(); resetOfficeWriter() }
  },
  async roundtrip({ empty = false } = {}) {
    const original = new OfficeStudio({ workbook: model(empty) }); let reopened
    try {
      const book = FOffice.newAPI(original).getActiveWorkbook(), before = json(book.save())
      const write = await exportOfficeModel('workbook', book.save(), { modelRevision: original.getWorkbookRevision(book.getId()) })
      const parsed = await read(write.bytes, 'catalog-office-reopened')
      reopened = new OfficeStudio({ workbook: parsed.model })
      const newBook = FOffice.newAPI(reopened).getActiveWorkbook(), first = json(newBook.save())
      const firstHeaders = headers(reopened, newBook.getId())
      let undoHeaders = firstHeaders, redoHeaders = firstHeaders, historyDelta = 0
      if (!empty) {
        const historyBefore = reopened.editor.history.units[newBook.getId()].undo.length
        reopened.executeCommandSync(SHEET_TABLE_THEME_COMMANDS.add, { unitId: newBook.getId(), tableId: first.tables[0].id,
          themeStyleJson: { ...first.rangeThemes['table-custom-10'], headerRowStyle: { fill: '#AABBCC' } } })
        historyDelta = reopened.editor.history.units[newBook.getId()].undo.length - historyBefore
        newBook.undo(); undoHeaders = headers(reopened, newBook.getId())
        newBook.redo(); redoHeaders = headers(reopened, newBook.getId())
      }
      const edited = json(newBook.save())
      const writeAgain = await exportOfficeModel('workbook', newBook.save(), { modelRevision: reopened.getWorkbookRevision(newBook.getId()) })
      const parsedAgain = await read(writeAgain.bytes, 'catalog-office-final')
      return { before, first, edited, after: json(parsedAgain.model), firstHeaders, undoHeaders, redoHeaders, historyDelta,
        bytes: Array.from(write.bytes), bytesAgain: Array.from(writeAgain.bytes),
        write: { warnings: write.warnings, context: write.context, metrics: write.metrics },
        parse: { diagnostics: parsed.diagnostics, task: parsed.task },
        writeAgain: { warnings: writeAgain.warnings, context: writeAgain.context, metrics: writeAgain.metrics } }
    } finally { reopened?.dispose(); original.dispose(); resetParser(); resetOfficeWriter() }
  },
}
