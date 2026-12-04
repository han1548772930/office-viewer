import assert from 'node:assert/strict'
import { test } from 'vitest'
import { normalizeWorkbook } from '../src/parser/workbookNormalizer.ts'
import { composeSheetCellStyles, normalizeSheetStyleInput, setSheetCellStyleProperties, clearSheetCellStyleProperties,
  resolveSheetCellStyle } from '../src/features/sheet-workbench/sheet-style-inheritance.ts'
import { sheetStyleToPublicData } from '../src/features/sheet-workbench/sheet-public-style.ts'

test('native locked and hidden flags survive normalization and sparse direct formatting', () => {
  const book = normalizeWorkbook({ fileName: 'protected.xlsx', format: 'xlsx', parserVersion: 'draft', payload: { data: {
    sheets: [{ name: 'Data', cells: [{ row: 0, col: 0, formula: '=1+2', value: 3,
      style: { protection: { locked: false, hidden: true } }, directStyleProperties: ['protection'] }] }],
  } } })
  const sheet = book.sheets[0], cell = sheet.cells['0:0']
  assert.deepEqual(cell.authoredStyle.protection, { locked: false, hidden: true })
  setSheetCellStyleProperties(cell, { font: { bold: true } })
  assert.deepEqual(resolveSheetCellStyle(sheet, 0, 0, cell, book).protection, { locked: false, hidden: true })
  assert.deepEqual(sheetStyleToPublicData(cell.authoredStyle).protection, { locked: false, hidden: true })
  clearSheetCellStyleProperties(cell, ['protection'])
  assert.equal(resolveSheetCellStyle(sheet, 0, 0, cell, book).protection, undefined)
  assert.equal(sheetStyleToPublicData(cell.authoredStyle).protection, undefined)
})

test('protection style values remain typed and direct groups override inherited defaults', () => {
  const source = { protection: { locked: false, hidden: false } }, normalized = normalizeSheetStyleInput(source)
  source.protection.locked = true
  assert.deepEqual(composeSheetCellStyles({ protection: { locked: true } }, normalized).protection, { locked: false, hidden: false })
  for (const protection of [null, true, { locked: 0 }, { hidden: 'true' }, { unknown: true }]) {
    assert.throws(() => normalizeSheetStyleInput({ protection }), /保护属性/)
  }
})
