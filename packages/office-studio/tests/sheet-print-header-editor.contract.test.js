import assert from 'node:assert/strict'
import { test } from 'vitest'
import { insertPrintHeaderSymbol, printHeaderSymbols } from '../src/features/sheet-print/sheet-print-header-editor.ts'
import { SHEET_PRINT_HEADER_FOOTER_SYMBOLS } from '../src/domain/sheet-print.ts'

test('the field selector includes every supported token and preserves surrounding text and existing fields', () => {
  assert.deepEqual(new Set(printHeaderSymbols.map(item => item.value)), new Set(Object.values(SHEET_PRINT_HEADER_FOOTER_SYMBOLS)))
  for (const { value } of printHeaderSymbols) {
    const inserted = insertPrintHeaderSymbol('页/共', 1, value)
    assert.deepEqual(inserted, { text: `页${value}/共`, caret: value.length + 1 })
    assert.equal(insertPrintHeaderSymbol(inserted.text, 3, '@TotalPage').text, `页${value}@TotalPage/共`)
  }
})

test('caret insertion handles a surrogate pair, adjacent tokens, and rejects stale positions or unknown values', () => {
  assert.deepEqual(insertPrintHeaderSymbol('📊A', 1, '@Page'), { text: '📊@PageA', caret: 7 })
  assert.equal(insertPrintHeaderSymbol('@Page@TotalPage', 5, '@TimeA').text, '@Page@TimeA@TotalPage')
  for (const offset of [-1, 3, 1.1, NaN]) assert.equal(insertPrintHeaderSymbol('ab', offset, '@Page'), undefined)
  assert.equal(insertPrintHeaderSymbol('ab', 0, '@Invalid'), undefined)
})
