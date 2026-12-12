import assert from 'node:assert/strict'
import { test } from 'vitest'
import { SpreadsheetGeometry } from '../src/rendering/spreadsheet/layout.ts'
import { hitSheetFreezeGuide, sheetAxisResizePreview, sheetAxisResizeCommands, sheetFreezeDragTarget, sheetFreezeGuideCommands } from '../src/rendering/spreadsheet/axis-interaction.ts'
import { fromSheetFreeze, toSheetFreeze } from '../src/domain/sheet-freeze.ts'
import { assertSheetAxisCommandOwner, sheetAxisCommandOwner } from '../src/features/sheet-workbench/sheet-axis-gesture.ts'

// Drafts; execution belongs to the unified validation stage.
const sheet = extra => ({ id: 'axes', name: 'Axes', cells: {}, merges: [], rowCount: 100, columnCount: 30,
  defaultRowHeight: 25, defaultColumnWidth: 80, ...extra })
const view = extra => ({ width: 900, height: 600, scrollLeft: 0, scrollTop: 0, zoom: 1, ...extra })

test('freeze handles follow the painted band across headers and main cells at reduced zoom', () => {
  const geometry = new SpreadsheetGeometry(sheet({ freeze: { rows: 2, columns: 1 } })), viewport = view({ zoom: .5 })
  const row = geometry.headerHeight + 25, column = geometry.headerWidth + 40
  assert.equal(hitSheetFreezeGuide(geometry, viewport, { x: 20, y: row + 1 }), undefined)
  assert.equal(hitSheetFreezeGuide(geometry, viewport, { x: 20, y: row - .5 }), 'row')
  assert.equal(hitSheetFreezeGuide(geometry, viewport, { x: column - 1, y: 10 }), 'column')
  assert.equal(hitSheetFreezeGuide(geometry, viewport, { x: 300, y: row }), 'row')
  assert.equal(hitSheetFreezeGuide(geometry, viewport, { x: column, y: 300 }), 'column')
})

test('dragging past a frozen pane extends its existing absolute boundary and preserves the other axis', () => {
  const geometry = new SpreadsheetGeometry(sheet({ freeze: { rows: 2, columns: 3 } })), viewport = view()
  const target = sheetFreezeDragTarget(geometry, viewport, 'row', { x: 20, y: geometry.headerHeight + 125 })
  assert.deepEqual(toSheetFreeze(target.freeze), { startRow: 5, startColumn: 3, ySplit: 5, xSplit: 3 })
  assert.equal(target.position, geometry.headerHeight + 125)
  const canceled = sheetFreezeDragTarget(geometry, viewport, 'row', { x: 20, y: 0 })
  assert.deepEqual(toSheetFreeze(canceled.freeze), { startRow: -1, startColumn: 3, ySplit: 0, xSplit: 3 })
})

test('scrolled freeze drag starts at the visible row and supports existing nonzero API origins', () => {
  const geometry = new SpreadsheetGeometry(sheet()), viewport = view({ scrollTop: 250, zoom: 2 })
  const target = sheetFreezeDragTarget(geometry, viewport, 'row', { x: 20, y: geometry.headerHeight + 150 })
  assert.equal(target.freeze.rows, 3); assert.equal(target.freeze.firstRow, 5)
  const imported = new SpreadsheetGeometry(sheet({ freeze: { rows: 2, columns: 1, firstRow: 10, firstColumn: 2 } }))
  const next = sheetFreezeDragTarget(imported, view(), 'row', { x: 20, y: imported.headerHeight + 100 })
  assert.deepEqual(toSheetFreeze(next.freeze), { startRow: 14, startColumn: 3, ySplit: 4, xSplit: 1 })
  assert.deepEqual(fromSheetFreeze(toSheetFreeze(next.freeze), 100, 30), { rows: 4, columns: 1, firstRow: 10, firstColumn: 2 })
})

test('hidden axes do not contribute pixels and the final axis cannot consume the scrolling pane', () => {
  const geometry = new SpreadsheetGeometry(sheet({ rowCount: 6, hiddenRows: [1, 2] }))
  const target = sheetFreezeDragTarget(geometry, view(), 'row', { x: 20, y: geometry.headerHeight + 50 })
  assert.equal(target.freeze.rows, 4); assert.equal(target.position, geometry.headerHeight + 50)
  const last = sheetFreezeDragTarget(geometry, view(), 'row', { x: 20, y: 1000 })
  assert.equal(last.freeze.rows, 5)
  assert.equal(fromSheetFreeze({ startRow: 6, ySplit: 6, startColumn: -1, xSplit: 0 }, 6, 30), undefined)
})

test('resize uses the same fractional preview and final value, with a CSS-pixel movement threshold', () => {
  const gesture = { axis: 'row', index: 2, size: 25.25, start: 76, boundary: 126.5, origin: 125.5 }
  const viewport = view({ zoom: 2 })
  assert.deepEqual(sheetAxisResizePreview(gesture, viewport, 126.5), { size: 25.25, position: 126.5, moved: false })
  assert.deepEqual(sheetAxisResizePreview(gesture, viewport, 138.5), { size: 31.75, position: 139.5, moved: true })
  assert.equal(sheetAxisResizePreview(gesture, viewport, -100).size, 0)
  assert.equal(sheetAxisResizePreview(gesture, viewport, 10000).position, viewport.height - 10)
})

test('resize and freeze overlay colors come from the active theme and never change the sheet model', () => {
  const model = sheet({ freeze: { rows: 2, columns: 1 } }), before = JSON.stringify(model), geometry = new SpreadsheetGeometry(model)
  const commands = sheetAxisResizeCommands(geometry, view(), { guide: '#122334', handle: '#abcdef' }, undefined,
    { axis: 'row', index: 2, size: 25, start: 76, boundary: 101, origin: 100 }, 115)
  assert.equal(commands[0].fill, '#122334'); assert.equal(commands[1].color, '#abcdef')
  const target = sheetFreezeDragTarget(geometry, view(), 'row', { x: 20, y: 126 })
  const guides = sheetFreezeGuideCommands(geometry, view(), { normal: '#111111', hover: '#222222', active: '#333333' }, undefined, target)
  assert.equal(guides[0].fill, '#333333'); assert.equal(JSON.stringify(model), before)
})

test('owner guards reject revision reuse, changed users and invalid generation values', () => {
  const owner = sheetAxisCommandOwner({ expectedRevision: 5, expectedHistoryGeneration: 8, expectedUserId: 'alice', host: 'workbench' })
  assert.doesNotThrow(() => assertSheetAxisCommandOwner(owner, { ...owner }))
  for (const patch of [{ expectedRevision: 6 }, { expectedHistoryGeneration: 9 }, { expectedUserId: 'bob' }]) {
    assert.throws(() => assertSheetAxisCommandOwner(owner, { ...owner, ...patch }), /已更改/)
  }
  for (const value of [-1, NaN, Infinity, .5, '1']) assert.throws(() => sheetAxisCommandOwner({ expectedHistoryGeneration: value }))
  assert.throws(() => sheetAxisCommandOwner({ host: 'other' }))
})

test('dragging between frozen and scrolled columns uses the origin of the destination pane', () => {
  const geometry = new SpreadsheetGeometry(sheet({ freeze: { rows: 1, columns: 2, firstColumn: 3 } }))
  const viewport = view({ scrollLeft: 320 })
  const fixed = sheetFreezeDragTarget(geometry, viewport, 'column', { x: geometry.headerWidth + 80, y: 200 })
  const main = sheetFreezeDragTarget(geometry, viewport, 'column', { x: geometry.headerWidth + 240, y: 200 })
  assert.deepEqual(toSheetFreeze(fixed.freeze), { startColumn: 4, xSplit: 1, startRow: 1, ySplit: 1 })
  assert.deepEqual(toSheetFreeze(main.freeze), { startColumn: 10, xSplit: 3, startRow: 1, ySplit: 1 })
})

test('the unfrozen auxiliary band and its hit area end at the grid, including at high zoom', () => {
  const geometry = new SpreadsheetGeometry(sheet()), viewport = view({ zoom: 2 })
  const row = geometry.headerHeight
  assert.equal(hitSheetFreezeGuide(geometry, viewport, { x: 310, y: row - 2.5 }), 'row')
  assert.equal(hitSheetFreezeGuide(geometry, viewport, { x: 310, y: row + .5 }), undefined)
  assert.equal(hitSheetFreezeGuide(geometry, viewport, { x: viewport.width, y: row }), undefined)
})

test('a hidden tail cannot absorb the only visible scrolling slot in a short worksheet', () => {
  const geometry = new SpreadsheetGeometry(sheet({ rowCount: 8, columnCount: 7, hiddenRows: [5, 6, 7], hiddenColumns: [3, 4, 5, 6] }))
  const viewport = view({ zoom: .75 })
  const row = sheetFreezeDragTarget(geometry, viewport, 'row', { x: 100, y: 900 })
  const column = sheetFreezeDragTarget(geometry, viewport, 'column', { x: 1000, y: 100 })
  assert.equal(row.freeze.rows, 4)
  assert.equal(row.position, geometry.headerHeight + 4 * 25 * .75)
  assert.equal(column.freeze.columns, 2)
  assert.equal(column.position, geometry.headerWidth + 2 * 80 * .75)
  const single = new SpreadsheetGeometry(sheet({ rowCount: 4, hiddenRows: [0, 1, 3] }))
  const canceled = sheetFreezeDragTarget(single, viewport, 'row', { x: 80, y: 480 })
  assert.equal(canceled.freeze.rows, 0)
  assert.equal(canceled.position, single.headerHeight)
})

test('fractional scroll preserves the near edge of an exact midpoint and snaps just beyond it', () => {
  const geometry = new SpreadsheetGeometry(sheet({ rowHeights: { 2: 38 } }))
  const viewport = view({ zoom: 1.25, scrollTop: 32.5 })
  const y = geometry.headerHeight + (50 + 19) * viewport.zoom - viewport.scrollTop
  const before = sheetFreezeDragTarget(geometry, viewport, 'row', { x: 80, y })
  const after = sheetFreezeDragTarget(geometry, viewport, 'row', { x: 80, y: y + .125 })
  assert.equal(before.freeze.firstRow, 1)
  assert.equal(before.freeze.rows, 1)
  assert.equal(after.freeze.rows, 2)
  assert.equal(after.position - before.position, 38 * viewport.zoom)
})
