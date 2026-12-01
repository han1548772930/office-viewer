import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { applyExcelCellView, applyExcelWorkbookView, toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'

test('an unchanged workbook view preserves missing hyperlink semantics on existing cells', () => {
  const workbook = createBlankWorkbook()
  const cell = workbook.sheets[0].cells['0:0'] = createCell(0, 0, 'plain')
  delete cell.hyperlink
  const restored = applyExcelWorkbookView(workbook, toExcelWorkbookView(workbook))
  assert.equal(restored.sheets[0].cells['0:0'].hyperlink, undefined)
  assert.equal(cell.hyperlink, undefined)
})

test('an explicit null view clears an old hyperlink and survives a second view projection', () => {
  const workbook = createBlankWorkbook()
  const cell = workbook.sheets[0].cells['0:0'] = createCell(0, 0, 'linked')
  cell.hyperlink = 'https://example.com/original'
  const view = toExcelWorkbookView(workbook)
  view.sheets[0].cells.A1.hyperlink = null
  const cleared = applyExcelWorkbookView(workbook, view)
  const restored = applyExcelWorkbookView(cleared, toExcelWorkbookView(cleared))
  assert.equal(cleared.sheets[0].cells['0:0'].hyperlink, null)
  assert.equal(restored.sheets[0].cells['0:0'].hyperlink, null)
  assert.equal(cell.hyperlink, 'https://example.com/original')
})

test('a missing hyperlink retains an existing link and defaults a newly created cell to null', () => {
  const previous = createCell(0, 0, 'linked')
  previous.hyperlink = 'https://example.com/retained'
  const view = { value: 'changed', rawValue: 'changed', formula: null }
  assert.equal(applyExcelCellView({ row: 0, col: 0 }, view, previous).hyperlink, previous.hyperlink)
  assert.equal(applyExcelCellView({ row: 1, col: 0 }, view).hyperlink, null)
})
