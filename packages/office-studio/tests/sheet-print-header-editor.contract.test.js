import assert from 'node:assert/strict'
import { test } from 'vitest'
import { insertPrintHeaderSymbol, printHeaderFieldInput, printHeaderSelection, printHeaderSymbols } from '../src/features/sheet-print/sheet-print-header-editor.ts'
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

test('replace backwards and partial selections, and remove adjacent tokens as units', () => {
  assert.deepEqual(insertPrintHeaderSymbol('a@Page/b@TimeA!', 2, '@DateA', 10), { text: 'a@DateA!', caret: 7 })
  assert.equal(insertPrintHeaderSymbol('📊A', 1, '@Page', 2).text, '@PageA')
  assert.equal(insertPrintHeaderSymbol('abc', 2, '@Page', 1), undefined)
  const pair = '@Page@TotalPage'
  assert.deepEqual(printHeaderFieldInput(pair, 5, 5, 'deleteContentBackward', null), { text: '@TotalPage', caret: 0 })
  assert.deepEqual(printHeaderFieldInput(pair, 5, 5, 'deleteContentForward', null), { text: '@Page', caret: 5 })
  assert.equal(printHeaderFieldInput(pair, 3, 4, 'insertText', '年').text, '年@TotalPage')
  assert.equal(printHeaderFieldInput(pair, 2, 2, 'insertCompositionText', '中'), undefined)
  assert.equal(printHeaderFieldInput('abc', 1, 1, 'deleteContentBackward', null), undefined)
})

test('clipboard expands partial fields, never splits emoji and leaves exact boundaries intact', () => {
  assert.deepEqual(printHeaderSelection('第@Page页', 2, 4), { start: 1, end: 6 })
  assert.deepEqual(printHeaderSelection('第@Page页', 2, 2), { start: 6, end: 6 })
  assert.deepEqual(printHeaderSelection('第@Page页', 1, 1), { start: 1, end: 1 })
  assert.deepEqual(printHeaderSelection('✨😀@Page', 2, 4), { start: 1, end: 8 })
  assert.equal(printHeaderSelection('@Page', 6, 6), undefined)
})
