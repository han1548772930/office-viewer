import assert from 'node:assert/strict'
import { test } from 'vitest'
import { convertTextToNumber } from '../src/features/sheet-workbench/text-to-number.ts'
import { applyExcelCellView, toExcelCellView } from '../src/services/excelViewAdapter.ts'
import { authoredSheetCellImages } from '../src/features/sheet-images/sheet-cell-body-content.ts'
import { sheetCellBodyFixture } from './fixtures/sheet-image-fixture.js'

test('converts finite numeric text and removes an explicit text number format', () => {
  assert.deepEqual(convertTextToNumber({ value: '  -1.25e2  ', rawValue: '  -1.25e2  ', rawNumberFormat: '@', numberFormat: 'text' }), {
    value: '-125', rawValue: -125, dataType: 'number', cachedDataType: null,
    numberFormat: 'general', rawNumberFormat: 'General', displayValue: undefined,
    richText: null, image: null, metadata: undefined,
  })
})

test('number conversion removes old cell body and image sources even when the numeric value is unchanged', () => {
  const source = sheetCellBodyFixture()
  source.value = 123
  source.style.numberFormat = '@'
  Object.assign(source.metadata, { officeCellBodySource: { version: 1, nativeIds: [1, 2] },
    officeSheetCellImageProjection: { version: 1 }, clipboardHtml: '<b>123</b>',
    clipboardHtmlOriginal: '<b>123</b>', sheetImagePublicDrawingId: 'first', retainedAuthor: 9 })
  const before = structuredClone(source)
  assert.equal(authoredSheetCellImages(source).length, 2)
  const converted = convertTextToNumber(toExcelCellView(source))
  assert.ok(converted)
  const result = applyExcelCellView({ row: 0, col: 0 }, converted, source)
  assert.equal(result.value, 123)
  assert.equal(result.style.numberFormat, 'General')
  assert.equal(result.dataType, 'number')
  assert.equal(result.richText, undefined)
  assert.equal(authoredSheetCellImages(result).length, 0)
  assert.deepEqual(result.metadata, { retainedAuthor: 9 })
  assert.deepEqual(source, before)
})

test('does not convert formulas, non-numeric strings, empty values or non-finite numbers', () => {
  assert.equal(convertTextToNumber({ value: '=1+2', formula: '=1+2' }), undefined)
  assert.equal(convertTextToNumber({ value: '12x', rawValue: '12x' }), undefined)
  assert.equal(convertTextToNumber({ value: ' ', rawValue: ' ' }), undefined)
  assert.equal(convertTextToNumber({ value: '1e999', rawValue: '1e999' }), undefined)
  assert.equal(convertTextToNumber({ value: '42', rawValue: 42 }), undefined)
  assert.equal(convertTextToNumber({ value: '42', rawValue: 42, numberFormat: 'text' })?.rawValue, 42)
})
