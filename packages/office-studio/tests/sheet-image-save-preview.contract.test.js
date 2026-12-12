import assert from 'node:assert/strict'
import { test } from 'vitest'
import { sheetCellBodyFixture, sheetImageFixture } from './fixtures/sheet-image-fixture.js'
import { createCell } from '../src/domain/model.ts'
import { createSheetImageSaveRequest, sheetImageNameColumnRange, sheetImageSaveNames, sheetImageSaveReadRanges } from '../src/features/sheet-images/sheet-image-save.ts'
import { sheetImageSavePreviewCommands } from '../src/components/spreadsheet/sheet-image-save-preview.ts'
import { SpreadsheetGeometry } from '../src/rendering/spreadsheet/layout.ts'

const point = (row, col) => ({ startRow: row, endRow: row, startCol: col, endCol: col })
test('batch names use visible non-selection columns across disjoint row bands, and skip inaccessible values', () => {
  const { sheet } = sheetImageFixture()
  sheet.cells = { '0:0': sheetCellBodyFixture(), '4:2': sheetCellBodyFixture(4, 2), '0:1': createCell(0, 1, 0),
    '4:1': createCell(4, 1, 'secret'), '1:3': createCell(1, 3, 'gap'), '5:4': createCell(5, 4, 'outside') }
  const request = createSheetImageSaveRequest(sheet, [point(4, 2), point(0, 0)], undefined, (row, col) => row !== 4 || col !== 1)
  assert.deepEqual(request.columns, [{ index: 1, label: 'B' }, { index: 3, label: 'D' }])
  assert.equal(request.columnValues['4:1'], undefined)
  assert.equal(sheetImageNameColumnRange(request, 2), undefined)
  assert.deepEqual(sheetImageNameColumnRange(request, 1), { ...point(0, 1), endRow: 4 })
  const config = { fileNameParts: ['columnValue'], columnIndex: 1 }
  assert.deepEqual(sheetImageSaveNames(request, config), ['0.png', '0_1.png', 'C5.png', 'C5_1.png'])
  assert.ok(sheetImageSaveReadRanges(request, config).some(range => range.startCol === 1 && range.startRow === 4))
})

test('filename highlight clips to frozen row panes and supplies no selection handles', () => {
  const geometry = new SpreadsheetGeometry({ id: 'grid', name: 'Grid', cells: {}, rowCount: 80, columnCount: 40,
    defaultColumnWidth: 80, defaultRowHeight: 24, merges: [], freeze: { rows: 2, columns: 1 } })
  const viewport = { width: 800, height: 360, scrollLeft: 12, scrollTop: 8, zoom: 1.25 }
  const mark = { ...point(0, 3), endRow: 7 }
  const commands = sheetImageSavePreviewCommands(geometry, viewport, mark)
  assert.equal(commands.length, 2)
  assert.ok(commands.every(c => c.kind === 'rect' && c.stroke === '#49B811' && c.strokeWidth === 1 && c.fill === 'rgba(73, 184, 17, 0.05)'))
  assert.notEqual(commands[0].clip.y, commands[1].clip.y)
  assert.deepEqual(sheetImageSavePreviewCommands(geometry, { ...viewport, scrollLeft: 600 }, mark), [])
})
