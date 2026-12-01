import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { GRID_HEADER_HEIGHT } from '../src/rendering/spreadsheet/layout.ts'
import { sheetEmbeddingWorksheetContentHeight } from '../src/features/sheet-workbench/sheet-embedding-preview.ts'
import { createSheetShape } from '../src/features/sheet-shapes/sheet-shape-authoring.ts'
import { drawingAffineFromFrame } from '../src/domain/drawing-affine.ts'

function workbook() {
  const model = createBlankWorkbook()
  model.id = 'embedding-height-source'
  const sheet = model.sheets[0]
  sheet.rowCount = 100; sheet.columnCount = 20; sheet.defaultRowHeight = 24; sheet.defaultColumnWidth = 88
  return { model, sheet, height: () => sheetEmbeddingWorksheetContentHeight(model, sheet.id) }
}

test('used worksheet height reads typed sparse cell rows rather than A1 view addresses', () => {
  const { model, sheet, height } = workbook()
  assert.equal(height(), GRID_HEADER_HEIGHT + 24)
  sheet.cells['79:3'] = createCell(79, 3, 'Last author row')
  assert.equal(height(), GRID_HEADER_HEIGHT + 80 * 24)
  assert.equal(sheetEmbeddingWorksheetContentHeight(model, 'missing'), 0)
})

test('worksheet content height follows actual hidden rows and authored row dimensions', () => {
  const { sheet, height } = workbook()
  sheet.cells['79:3'] = createCell(79, 3, 'Last author row')
  sheet.hiddenRows = [20, 21]; sheet.rowHeights = { 79: 60 }
  assert.equal(height(), GRID_HEADER_HEIGHT + 80 * 24 - 48 + 36)
})

test('merged tails and visible affine drawings extend the height without changing source author data', () => {
  const { model, sheet, height } = workbook()
  sheet.mergedRanges = [{ startRow: 10, endRow: 89, startCol: 0, endCol: 2 }]
  assert.equal(height(), GRID_HEADER_HEIGHT + 90 * 24)
  const shape = createSheetShape(sheet.id, { id: 'content-tail', preset: 'rect', width: 100, height: 120 })
  delete shape.placement
  shape.geometry = drawingAffineFromFrame({ left: 40, top: 2400, width: 100, height: 120 })
  sheet.shapes = [shape]
  const original = structuredClone(model)
  assert.equal(height(), GRID_HEADER_HEIGHT + 2520)
  assert.deepEqual(model, original)
  shape.visible = false
  assert.equal(height(), GRID_HEADER_HEIGHT + 90 * 24)
})
