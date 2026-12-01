import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { applyExcelWorkbookView, toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { retainSheetViewCellValueSources } from '../src/features/sheet-workbench/sheet-drawing-view-projection.ts'

function fixture() {
  const workbook = createBlankWorkbook()
  workbook.id = 'drawing-value-sources'
  workbook.sheets[0].cells['0:0'] = createCell(0, 0, 'alpha')
  workbook.sheets[0].cells['0:1'] = createCell(0, 1, 'old')
  return toExcelWorkbookView(workbook)
}

function drawingProjection(source) {
  return toExcelWorkbookView(applyExcelWorkbookView(createBlankWorkbook(), source))
}

test('reconciling a drawing leaves unrelated cell value fields absent and preserves edited value types', () => {
  const previous = fixture(), source = structuredClone(previous)
  source.sheets[0].cells.B1.value = 'beta'
  source.sheets[0].cells.B1.rawValue = 'beta'
  source.sheets[0].cells.A1.image = { source: 'data:image/png;base64,AA==', width: 40, height: 30 }
  const projected = drawingProjection(source)
  assert.equal(projected.sheets[0].cells.A1.dataType, 'text')
  retainSheetViewCellValueSources(projected, source, previous)
  const unchanged = projected.sheets[0].cells.A1, edited = projected.sheets[0].cells.B1
  for (const field of ['dataType', 'cachedDataType', 'hyperlink']) {
    assert.equal(Object.hasOwn(unchanged, field), false, `An unrelated drawing cannot author ${field}`)
  }
  assert.deepEqual(unchanged.image, source.sheets[0].cells.A1.image)
  assert.equal(edited.rawValue, 'beta')
  assert.equal(edited.dataType, 'text')
  assert.equal(edited.cachedDataType, null)
  assert.deepEqual(source.sheets[0].cells.B1, { ...previous.sheets[0].cells.B1, value: 'beta', rawValue: 'beta' })
})

test('explicit value type and hyperlink clearing survive drawing projection even with unchanged text', () => {
  const previous = fixture()
  previous.sheets[0].cells.A1.hyperlink = 'https://example.org/alpha'
  const source = structuredClone(previous)
  source.sheets[0].cells.A1.dataType = 'text'
  source.sheets[0].cells.A1.hyperlink = null
  const projected = drawingProjection(source)
  retainSheetViewCellValueSources(projected, source, previous)
  assert.equal(projected.sheets[0].cells.A1.dataType, 'text')
  assert.equal(projected.sheets[0].cells.A1.hyperlink, null)
  const baseline = applyExcelWorkbookView(createBlankWorkbook(), previous)
  const mapped = applyExcelWorkbookView(baseline, projected)
  assert.equal(mapped.sheets[0].cells['0:0'].hyperlink, null)
  assert.equal(previous.sheets[0].cells.A1.hyperlink, 'https://example.org/alpha')
  assert.equal(source.sheets[0].cells.A1.hyperlink, null)
})

test('a new formula result keeps its inferred cache type rather than recovering the previous absent fields', () => {
  const previous = fixture(), source = structuredClone(previous)
  Object.assign(previous.sheets[0].cells.A1, { formula: '=1+1', value: '', rawValue: 2, cachedValue: '2' })
  Object.assign(source.sheets[0].cells.A1, { formula: '=1+1', value: '', rawValue: 3, cachedValue: '3' })
  const projected = drawingProjection(source)
  retainSheetViewCellValueSources(projected, source, previous)
  assert.equal(projected.sheets[0].cells.A1.formula, '=1+1')
  assert.equal(projected.sheets[0].cells.A1.rawValue, 3)
  assert.equal(projected.sheets[0].cells.A1.dataType, 'formula')
  assert.equal(projected.sheets[0].cells.A1.cachedDataType, 'number')
})

test('newly added sheet cells retain their value DTOs independently of an older sheet with the same coordinates', () => {
  const previous = fixture(), source = structuredClone(previous)
  source.sheets[0].id = 'new-sheet'
  source.sheets[0].cells.A1.hyperlink = null
  const projected = drawingProjection(source)
  retainSheetViewCellValueSources(projected, source, previous)
  assert.equal(projected.sheets[0].cells.A1.dataType, 'text')
  assert.equal(projected.sheets[0].cells.A1.rawValue, 'alpha')
  assert.equal(projected.sheets[0].cells.A1.hyperlink, null)
})
