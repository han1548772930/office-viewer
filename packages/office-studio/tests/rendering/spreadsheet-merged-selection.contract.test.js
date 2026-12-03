import assert from 'node:assert/strict'
import { test } from 'vitest'
import { SpreadsheetGeometry } from '../../src/rendering/spreadsheet/layout.ts'
import { createSpreadsheetScene } from '../../src/rendering/spreadsheet/scene.ts'
import { hitSelectionFillHandle, selectionFillHandleHitRect } from '../../src/rendering/spreadsheet/selection.ts'

const primary = '#704ed1'
const full = { startRow: 1, endRow: 3, startColumn: 1, endColumn: 3 }
const point = { startRow: 2, endRow: 2, startColumn: 2, endColumn: 2 }
const sheet = extra => ({ id: 'imported', name: 'Imported', cells: { B2: { value: 'Imported merge', rawValue: 'Imported merge' } },
  rowCount: 30, columnCount: 20, defaultColumnWidth: 80.25, defaultRowHeight: 22.5, merges: ['B2:D4'], ...extra })
const viewport = extra => ({ width: 900, height: 500, scrollLeft: 0, scrollTop: 0, zoom: 1, ...extra })

test('a clicked or API-selected member expands to the entire imported merge without changing the input', () => {
  const geometry = new SpreadsheetGeometry(sheet())
  assert.deepEqual(geometry.expandMergedRange(point), full)
  assert.deepEqual(point, { startRow: 2, endRow: 2, startColumn: 2, endColumn: 2 })
  const rect = geometry.cellRect(2, 2, viewport())
  assert.deepEqual(geometry.hitTest(rect.x + rect.width - 5, rect.y + rect.height - 5, viewport()),
    { kind: 'cell', row: 1, column: 1, key: 'B2' })
})

test('scene fallback and explicit single-member selections draw all merged edges and the real bottom-right fill handle', () => {
  const geometry = new SpreadsheetGeometry(sheet()), view = viewport({ zoom: 0.75 })
  for (const selectedRanges of [undefined, [point]]) {
    const scene = createSpreadsheetScene(geometry, view, { activeCell: 'C3', selectedCells: [], selectedRanges, interactionTheme: { primary } })
    const outline = scene.commands.find(command => command.kind === 'rect' && command.stroke === primary && command.fill === 'transparent')
    const rect = geometry.cellRect(1, 1, view)
    assert.ok(outline, 'The selected merged cell must have an outer border')
    assert.equal(outline.x, rect.x + 0.5); assert.equal(outline.y, rect.y + 0.5)
    assert.equal(outline.width, 3 * 80.25 * 0.75); assert.equal(outline.height, 3 * 22.5 * 0.75)
    const handle = scene.commands.find(command => command.kind === 'rect' && command.fill === primary && command.width === 5)
    assert.ok(handle); assert.equal(handle.x, rect.x + rect.width - 3); assert.equal(handle.y, rect.y + rect.height - 3)
    const hit = selectionFillHandleHitRect(geometry, [point], view)
    assert.deepEqual(hitSelectionFillHandle(geometry, [point], view, hit.x + hit.width / 2, hit.y + hit.height / 2), full)
    assert.equal(hitSelectionFillHandle(geometry, [point], view, rect.x + 80.25 * 0.75, rect.y + 22.5 * 0.75), undefined)
  }
})

test('partial range drags expand transitively through adjacent merges while keeping whole-axis intent', () => {
  const geometry = new SpreadsheetGeometry(sheet({ merges: ['E4:F6', 'B2:D4'] }))
  assert.deepEqual(geometry.expandMergedRange({ startRow: 2, endRow: 2, startColumn: 2, endColumn: 4 }),
    { startRow: 1, endRow: 5, startColumn: 1, endColumn: 5 })
  const row = { startRow: 2, endRow: 2, startColumn: 0, endColumn: 19, rangeType: 1 }
  assert.deepEqual(geometry.expandMergedRange(row), row)
})

test('a merge spanning frozen panes keeps complete border extents under scroll, hidden axes and fractional zoom', () => {
  const geometry = new SpreadsheetGeometry(sheet({ freeze: { rows: 2, columns: 2 }, hiddenRows: [2], hiddenColumns: [2] }))
  const view = viewport({ zoom: 1.25, scrollLeft: 13.75, scrollTop: 8.25 })
  const scene = createSpreadsheetScene(geometry, view, { activeCell: 'B2', selectedCells: [], selectedRanges: [point], interactionTheme: { primary } })
  const outlines = scene.commands.filter(command => command.kind === 'rect' && command.stroke === primary && command.fill === 'transparent')
  assert.equal(outlines.length, 4)
  assert.ok(outlines.every(command => command.pixelSnap && command.clip.width > 0 && command.clip.height > 0))
  assert.deepEqual(geometry.expandMergedRange(point), full)
  const endpoint = geometry.cellRect(3, 3, view, false), hit = selectionFillHandleHitRect(geometry, [point], view)
  assert.equal(hit.x + hit.width / 2, endpoint.x + endpoint.width)
  assert.equal(hit.y + hit.height / 2, endpoint.y + endpoint.height)
})

test('editing one merged cell suppresses the outer selection handle while the editor owns its full frame', () => {
  const geometry = new SpreadsheetGeometry(sheet())
  const scene = createSpreadsheetScene(geometry, viewport(), { activeCell: 'B2', selectedCells: [], selectedRanges: [point], editing: true,
    interactionTheme: { primary } })
  assert.equal(scene.commands.some(command => command.kind === 'rect' && command.stroke === primary), false)
  assert.equal(scene.commands.some(command => command.kind === 'rect' && command.fill === primary && command.width === 5), false)
})
