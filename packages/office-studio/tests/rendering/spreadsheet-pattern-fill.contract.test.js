import assert from 'node:assert/strict'
import { test } from 'vitest'
import { SHEET_CELL_PATTERNS } from '../../src/domain/sheet-cell-pattern-fill.ts'
import { composeSheetCellStyles, normalizeSheetStyleInput } from '../../src/features/sheet-workbench/sheet-style-inheritance.ts'
import { normalizeWorkbook } from '../../src/parser/workbookNormalizer.ts'
import { sheetPatternTile } from '../../src/rendering/pattern-tile.ts'
import { createSpreadsheetScene } from '../../src/rendering/spreadsheet/scene.ts'
import { SpreadsheetGeometry } from '../../src/rendering/spreadsheet/layout.ts'
import { toExcelCellView } from '../../src/services/excelViewAdapter.ts'

const patternFill = { pattern: 'lightGrid', foreground: '#094C88', background: '#FFFFFF' }

function makeScene(cell, canViewCell) {
  const geometry = new SpreadsheetGeometry({ id: 'legacy', name: 'Legacy', cells: { A1: toExcelCellView(cell) }, rowCount: 8, columnCount: 8,
    defaultRowHeight: 24, defaultColumnWidth: 80, freeze: { rows: 1, columns: 1 } })
  return createSpreadsheetScene(geometry, { width: 420, height: 230, scrollTop: 13, scrollLeft: 7, zoom: 1.3 },
    { activeCell: '', selectedCells: [], canViewCell })
}

test('legacy authored and reopened XLSX patterns have the same bounded Canvas paint command', () => {
  for (const raw of [{ authoredStyle: { patternFill, fill: '#FFFFFF' } },
    { style: { fillPattern: 'lightgrid', fill: '#094C88', fillForeground: '#094C88', fillBackground: '#FFFFFF' } }]) {
    const workbook = normalizeWorkbook({ fileName: 'book', payload: { data: { sheets: [{ name: 'Legacy', cells: [{ row: 0, col: 0, value: 5, ...raw }] }] } } })
    const cell = workbook.sheets[0].cells['0:0']
    assert.deepEqual(cell.style.patternFill, patternFill)
    const commands = makeScene(cell).commands.filter(command => command.kind === 'rect' && command.pattern)
    assert.equal(commands.length, 1, 'the viewport must not generate a command for each repeated pixel')
    assert.deepEqual(commands[0].pattern, { name: 'lightGrid', color: '#094C88', unit: 1.3 })
    assert.equal(commands[0].fill, '#FFFFFF')
    assert.equal(makeScene(cell, () => false).commands.some(command => command.pattern), false)
  }
})

test('a direct solid fill defeats inherited patterns while unrelated formatting preserves them', () => {
  assert.deepEqual(composeSheetCellStyles({ patternFill }, { font: { bold: true } }).patternFill, patternFill)
  assert.equal(composeSheetCellStyles({ patternFill }, { fill: '#FFFFFF' }).patternFill, null)
  assert.throws(() => normalizeSheetStyleInput({ patternFill: { pattern: 'unknown', foreground: '#123456' } }), TypeError)
  const tiles = new Map(SHEET_CELL_PATTERNS.map(name => [name, [...sheetPatternTile(name)]]))
  assert.equal(tiles.get('gray125').filter(Boolean).length, 8)
  assert.equal(tiles.get('gray0625').filter(Boolean).length, 4)
  assert.notDeepEqual(tiles.get('lightHorizontal'), tiles.get('lightVertical'))
  assert.notDeepEqual(tiles.get('darkDown'), tiles.get('darkUp'))
})
