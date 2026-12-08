import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createBlankSheet, createCell } from '../src/domain/model.ts'
import { AxisIndex } from '../src/rendering/spreadsheet/layout.ts'
import { paginateSheetPrintAxis, planSheetPrint } from '../src/features/sheet-print/sheet-print-layout.ts'
import { createSheetPrintSettings } from '../src/features/sheet-print/sheet-print-model.ts'
import { sheetPrintFieldText, sheetPrintHeaderFooter } from '../src/features/sheet-print/sheet-print-header-footer.ts'
function sample() {
  const book = createBlankWorkbook(); book.id = 'print'; const sheet = book.sheets[0]; sheet.id = book.activeSheetId = 'data'; sheet.name = 'Data'; sheet.defaultRowHeight = 20; sheet.defaultColumnWidth = 40
  sheet.rowCount = 100; sheet.columnCount = 20; sheet.cells['11:5'] = createCell(11, 5, 'Last')
  const other = createBlankSheet('Other'); other.id = 'other'; other.cells['0:0'] = createCell(0, 0, 'Other'); book.sheets.push(other)
  const settings = createSheetPrintSettings(); settings.layout.pageSizeCustom = { w: 160, h: 100 }; settings.layout.margin = 'None'; settings.layout.freeze = []; settings.render.hAlign = 'Start'
  return { book, sheet, settings }
}
const dataRange = { startRow: 0, endRow: 11, startCol: 0, endCol: 5 }
test('oversized single rows emit every trailing segment rather than crop it away', () => {
  const axis = new AxisIndex(3, 20, { 1: 250 }), pages = paginateSheetPrintAxis(axis, [{ start: 0, end: 2 }], 100, null)
  assert.equal(pages.length, 5); assert.equal(pages.flat().reduce((sum, item) => sum + item.length, 0), 290)
  assert.deepEqual(pages.flat().filter(item => item.start === 1).map(item => item.offset), [0, 100, 200])
})
test('manual breaks and row limits preserve content exactly once', () => {
  const axis = new AxisIndex(10, 10), pages = paginateSheetPrintAxis(axis, [{ start: 0, end: 9 }], 1000, 4, [3, 8])
  assert.deepEqual(pages.map(page => [page[0].start, page.at(-1).end]), [[0, 2], [3, 6], [7, 7], [8, 9]])
  assert.equal(pages.flat().reduce((sum, item) => sum + item.length, 0), 100)
})
test('sparse axes skip hidden bands without per-row allocation', () => {
  const axis = new AxisIndex(1048576, 20, undefined, [], [], [{ start: 1, end: 1048574, value: true }]), pages = paginateSheetPrintAxis(axis, [{ start: 0, end: 1048575 }], 100, null)
  assert.equal(pages.length, 1); assert.equal(pages.flat().reduce((sum, item) => sum + item.length, 0), 40)
})
test('workbook prints visible sheets unless explicit targets include a hidden sheet', async () => {
  const { book, settings } = sample(); book.sheets[1].visible = false; settings.layout.area = 'Workbook'
  assert.deepEqual([...new Set((await planSheetPrint(book, settings)).pages.map(page => page.sheetId))], ['data'])
  settings.layout.subUnitIds = ['other']; assert.deepEqual((await planSheetPrint(book, settings)).pages.map(page => page.sheetId), ['other'])
})
test('current and all selections resolve saved ranges across sheets', async () => {
  const { book, settings } = sample(), selections = [{ sheetId: 'data', ranges: [dataRange] }, { sheetId: 'other', ranges: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }] }]
  settings.layout.area = 'CurrentSelection'; let plan = await planSheetPrint(book, settings, { activeSheetId: 'data', selections }); assert.equal(plan.sheets.size, 1)
  settings.layout.area = 'AllSelection'; plan = await planSheetPrint(book, settings, { activeSheetId: 'data', selections }); assert.equal(plan.sheets.size, 2)
  await assert.rejects(planSheetPrint(book, settings, { selections: [] }), /SHEET_PRINT_SELECTION/)
})
test('repeat title corners enter both page fragments and exact permission targets', async () => {
  const { book, settings } = sample(); settings.sheets = { data: { printAreas: [{ startRow: 4, endRow: 11, startCol: 2, endCol: 5 }], repeatRows: { start: 0, end: 1 }, repeatColumns: { start: 0, end: 0 } } }
  const plan = await planSheetPrint(book, settings)
  assert.ok(plan.pages.every(page => page.fragments.some(item => item.repeatColumn && item.repeatRow)))
  assert.ok(plan.targets.some(target => target.range.startRow === 0 && target.range.endRow === 1 && target.range.startCol === 0 && target.range.endCol === 0))
})
test('maximum row counts include repeat titles and ignore limits no larger than titles', async () => {
  const { book, settings } = sample(); settings.layout.pageSizeCustom.h = 1000; settings.layout.maxRowsEachPage = 4
  settings.sheets = { data: { printAreas: [{ startRow: 2, endRow: 11, startCol: 0, endCol: 0 }], repeatRows: { start: 0, end: 1 } } }
  let plan = await planSheetPrint(book, settings); assert.equal(plan.pages.length, 5)
  settings.layout.maxRowsEachPage = 2; plan = await planSheetPrint(book, settings); assert.equal(plan.pages.length, 1)
})
test('fit modes shrink without scaling small areas above original size', async () => {
  const { book, settings } = sample(); settings.layout.scale = 'FitPage'; const plan = await planSheetPrint(book, settings)
  assert.equal(plan.pages.length, 1); assert.ok(plan.pages[0].scale < 1)
  settings.layout.area = 'Workbook'; settings.layout.subUnitIds = [{ id: 'data', range: { startRow: 0, endRow: 0, startCol: 0, endCol: 0 } }]
  assert.equal((await planSheetPrint(book, settings)).pages[0].scale, 1)
})
test('fit uses one discrete scale across all areas of a sheet', async () => {
  const { book, sheet, settings } = sample()
  sheet.defaultColumnWidth = 70
  settings.layout = { ...settings.layout, pageSizeCustom: { w: 100, h: 100 }, scale: 'FitPages', fitToPages: { width: 2, height: 0 } }
  const range = (startCol, endCol) => ({ startRow: 0, endRow: 0, startCol, endCol })
  settings.sheets = { data: { printAreas: [range(0, 2), range(5, 5)] } }
  const plan = await planSheetPrint(book, settings)
  assert.deepEqual(plan.pages.map(page => [page.scale, page.fragments[0].range]), [[.71, range(0, 1)], [.71, range(2, 2)], [.71, range(5, 5)]])
})
test('fit applies independent row and column targets without deleting authored manual breaks', async () => {
  const { book, settings } = sample()
  settings.layout = { ...settings.layout, scale: 'FitPages', fitToPages: { width: 2, height: 3 } }
  settings.sheets = { data: { rowBreaks: [2, 4, 6, 8, 10], columnBreaks: [1, 2, 3] } }
  const plan = await planSheetPrint(book, settings)
  assert.equal(plan.pages.length, 6)
  assert.ok(plan.pages.every(page => page.scale === 1))
  assert.deepEqual([...new Set(plan.pages.map(page => page.fragments[0].range.startCol))], [0, 4])
  assert.deepEqual([...new Set(plan.pages.map(page => page.fragments[0].range.startRow))], [0, 5, 10])
  settings.layout.fitToPages = { width: 2, height: 0 }
  assert.equal((await planSheetPrint(book, settings)).pages.length, 12)
  settings.layout.scale = 'Origin'
  assert.equal((await planSheetPrint(book, settings)).pages.length, 24)
})
test('first occurrences of titles stay in body order and only the seen prefix repeats', async () => {
  const { book, sheet, settings } = sample()
  sheet.defaultRowHeight = 25
  settings.sheets = { data: { printAreas: [{ startRow: 0, endRow: 8, startCol: 0, endCol: 0 }], repeatRows: { start: 3, end: 5 } } }
  const plan = await planSheetPrint(book, settings)
  assert.deepEqual(plan.pages.map(page => page.fragments.map(fragment => [fragment.range.startRow, fragment.range.endRow, fragment.repeatRow])),
    [[[0, 3, false]], [[3, 3, true], [4, 6, false]], [[3, 5, true], [7, 7, false]], [[3, 5, true], [8, 8, false]]])
})
test('native fit keeps its 10 percent floor when the content cannot fit the desired page count', async () => {
  const { book, sheet, settings } = sample()
  sheet.defaultColumnWidth = 1_000
  settings.layout.scale = 'FitWidth'
  const plan = await planSheetPrint(book, settings)
  assert.ok(plan.pages.length > 1)
  assert.ok(plan.pages.every(page => page.scale === 0.1))
})
test('page order changes traversal without changing source page coverage', async () => {
  const { book, settings } = sample(), over = await planSheetPrint(book, settings); settings.layout.pageOrder = 'downThenOver'; const down = await planSheetPrint(book, settings)
  const positions = plan => plan.pages.map(page => page.fragments.filter(item => !item.repeatColumn && !item.repeatRow).map(item => [item.sourceX, item.sourceY]))
  assert.notDeepEqual(positions(over), positions(down)); assert.deepEqual(positions(over).sort(), positions(down).sort())
})
test('including hidden zero-size rows and columns restores printable dimensions', async () => {
  const { book, sheet, settings } = sample(); sheet.rowHeights = { 0: 0 }; sheet.columnWidths = { 0: 0 }; sheet.hiddenRows = [1]; sheet.hiddenColumns = [1]
  const hidden = await planSheetPrint(book, settings); settings.render.includeHiddenRows = settings.render.includeHiddenColumns = true; const shown = await planSheetPrint(book, settings)
  const extent = plan => plan.pages.reduce((sum, page) => sum + page.fragments.reduce((size, item) => size + item.rect.width * item.rect.height / page.scale ** 2, 0), 0)
  assert.ok(extent(shown) > extent(hidden))
})
test('page budget and stale/aborted jobs reject rather than publish partial pages', async () => {
  const { book, settings } = sample(); await assert.rejects(planSheetPrint(book, settings, { maxPages: 1 }), /SHEET_PRINT_LIMIT/)
  const abort = new AbortController(); abort.abort(); await assert.rejects(planSheetPrint(book, settings, { signal: abort.signal }), /取消/)
  await assert.rejects(planSheetPrint(book, settings, { current: () => false }), /SHEET_PRINT_STALE/)
})
test('repeat workbook targets reject excess visible areas before starting page layout', async () => {
  const { book, settings } = sample(), progress = []
  settings.layout.area = 'Workbook'
  settings.layout.subUnitIds = Array(2048).fill('data')
  settings.sheets = { data: { printAreas: Array(1024).fill(dataRange).map(range => ({ ...range })) } }
  await assert.rejects(planSheetPrint(book, settings, { maxPages: 1, onProgress: stage => progress.push(stage) }), /SHEET_PRINT_LIMIT/)
  assert.deepEqual(progress, [])
})
test('an explicitly emptied print-area list never falls back to the full used range', async () => {
  const { book, settings } = sample(); settings.sheets = { data: { printAreas: [] } }
  await assert.rejects(planSheetPrint(book, settings), /SHEET_PRINT_EMPTY_AREA/)
})
test('header/footer fields share a timestamp and separate global/sheet numbering', async () => {
  const { book, settings } = sample(); settings.sheets = { data: { firstPageNumber: 7 } }; settings.render.headerFooter = ['WorkbookTitle', 'WorksheetTitle', 'Date', 'Time', 'PageSize']
  const page = (await planSheetPrint(book, settings)).pages[0], now = new Date(2026, 10, 29, 15, 4, 5), text = sheetPrintFieldText('@DateA @DateB @DateD @DateE @TimeA @TimeB @Page @SheetPage @TotalPage', { page, workbookName: 'Book', locale: 'zh-CN', now })
  assert.match(text, /^2026-11-29 11-29 11月29日 2026\/11\/29 15:04:05 15:04 7 7 /)
  const fields = sheetPrintHeaderFooter(page); assert.equal(fields.bottomRight, '@Page'); assert.equal(fields.bottomCenter, ''); assert.equal(fields.topRight, '@WorksheetTitle')
})
