import assert from 'node:assert/strict'
import { test } from 'vitest'
import { readWindowSheetView } from '../src/parser/workbook-window-source.ts'
import { changedWindowSheetView, windowSelection } from '../src/features/sheet-protection/workbook-window-view.ts'

const read = (selection, saved) => readWindowSheetView({ sourceIndex: 1, sheetViews: saved && [saved] }, 'peer',
  `<sheetViews xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetView workbookViewId="0" zoomScale="90" />
  <sheetView workbookViewId="1" zoomScale="145"><pane activePane="bottomRight"/><selection pane="topLeft" activeCell="A1"/>${selection}</sheetView></sheetViews>`)

test('secondary workbook windows restore disjoint sqref from the active pane without requiring activeCell', () => {
  const view = read('<selection pane="bottomRight" sqref="$b$3:$C$4 F7"/>')
  assert.deepEqual(view, { sheetId: 'peer', zoomPercent: 145, ranges: ['B3:C4', 'F7'] })
  assert.deepEqual(windowSelection(view), { ranges: [
    { startRow: 2, endRow: 3, startColumn: 1, endColumn: 2 }, { startRow: 6, endRow: 6, startColumn: 5, endColumn: 5 },
  ], options: {} })
  assert.deepEqual(windowSelection({ ...view, activeCell: 'C4' }).options.primary, { row: 3, column: 2 })
  assert.equal(windowSelection({ ...view, activeCell: 'C5' }), undefined)
  assert.equal(windowSelection({ ...view, ranges: ['A1', 'C3:B1'] }), undefined)
})

test('invalid or missing secondary pane selection retains zoom without borrowing other panes', () => {
  for (const fragment of ['', '<selection pane="bottomRight" sqref="XFE1"/>']) {
    assert.deepEqual(read(fragment), { sheetId: 'peer', zoomPercent: 145 })
  }
  const xml = '<selection pane="bottomRight" sqref="B2" activeCell="B2"/>'
  assert.deepEqual(read(xml, { sheetId: 'peer', activeCell: 'F7' }), { sheetId: 'peer', zoomPercent: 145, activeCell: 'F7' })
  assert.deepEqual(read(xml, { sheetId: 'peer', zoomPercent: 110 }), { sheetId: 'peer', zoomPercent: 110, activeCell: 'B2', ranges: ['B2'] })
})

test('changing only zoom keeps the saved range even when selection restoration used a fallback', () => {
  const saved = { sheetId: 'peer', ranges: ['D7'], activeCell: 'D7' }
  const initial = { sheetId: 'peer', zoomPercent: 100, ranges: ['A1'], activeCell: 'A1' }
  const zoomed = { ...initial, zoomPercent: 125 }
  assert.deepEqual(changedWindowSheetView(saved, initial, zoomed), { ...saved, zoomPercent: 125 })
  assert.deepEqual(changedWindowSheetView(undefined, initial, zoomed), { sheetId: 'peer', zoomPercent: 125 })
  assert.deepEqual(changedWindowSheetView(undefined, initial, { ...saved, zoomPercent: 100 }), saved)
  assert.throws(() => changedWindowSheetView(saved, initial, { ...initial, sheetId: 'replacement' }), /身份/)
})
