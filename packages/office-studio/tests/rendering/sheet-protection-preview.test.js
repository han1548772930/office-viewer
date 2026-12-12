import assert from 'node:assert/strict'
import { test } from 'vitest'
import { SpreadsheetGeometry } from '../../src/rendering/spreadsheet/layout.ts'
import { createSpreadsheetScene } from '../../src/rendering/spreadsheet/scene.ts'

test('permission preview spans four clipped panes without changing primary selection or adding handles', () => {
  const geometry = new SpreadsheetGeometry({ id: 'p', name: 'Data', rowCount: 100, columnCount: 50, cells: {}, merges: [],
    freeze: { rows: 2, columns: 1 }, defaultRowHeight: 20, defaultColumnWidth: 80 })
  const viewport = { width: 760, height: 440, scrollLeft: 60, scrollTop: 120, zoom: 1.25 }
  const render = protectionPreviewRanges => createSpreadsheetScene(geometry, viewport, { activeCell: 'A1', selectedCells: [], protectionPreviewRanges }).commands
  const preview = render([{ startRow: 0, startColumn: 0, endRow: 99, endColumn: 49 }])
  const isMark = command => command.kind === 'rect' && command.stroke === '#49B811'
  const marks = preview.filter(isMark)
  assert.equal(marks.length, 4)
  assert.equal(new Set(marks.map(mark => JSON.stringify(mark.clip))).size, 4)
  assert.ok(marks.every(mark => mark.strokeWidth === 1 && mark.fill === 'rgba(73, 184, 17, 0.05)'))
  assert.deepEqual(preview.filter(command => !isMark(command)), render([]))
  assert.equal(render([{ startRow: 80, endRow: 85, startColumn: 20, endColumn: 21 }]).some(isMark), false)
})
