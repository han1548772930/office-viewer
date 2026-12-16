import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { test } from 'vitest'
import { SpreadsheetGeometry } from '../../src/rendering/spreadsheet/layout.ts'
import { createSpreadsheetScene } from '../../src/rendering/spreadsheet/scene.ts'
import { createSheetOutlineState, addSheetOutlineGroup, getCollapsedOutlineIndexes, setSheetOutlineCollapsed, setSheetOutlineLevel } from '../../src/features/sheet-outline/sheet-outline.ts'
import { createBlankWorkbook } from '../../src/domain/model.ts'
import { sheetOutlineBlockedDepth, sheetOutlineCanvasCommandLevel } from '../../src/features/sheet-outline/sheet-outline-view.ts'
import { OfficeStudio } from '../../src/api/office-studio.ts'

function geometryFor(outline) {
  return new SpreadsheetGeometry({
    id: 'outline-sheet', name: 'Outline', cells: {}, rowCount: 20, columnCount: 10,
    defaultRowHeight: 24, defaultColumnWidth: 80,
    outline,
  })
}

const viewport = { width: 900, height: 500, scrollLeft: 0, scrollTop: 0, zoom: 1 }

test('row and column group controls have stable hit rectangles on summary axes', () => {
  let outline = createSheetOutlineState()
  outline = addSheetOutlineGroup(outline, 'row', 2, 4, 20, 'rows')
  outline = addSheetOutlineGroup(outline, 'column', 1, 3, 10, 'columns')
  const geometry = geometryFor(outline)
  const controls = geometry.outlineToggleRects(viewport)
  const row = controls.find(control => control.groupId === 'rows')
  const column = controls.find(control => control.groupId === 'columns')
  assert.deepEqual(geometry.hitTest(row.x + 6, row.y + 6, viewport), { kind: 'outline-toggle', axis: 'row', groupId: 'rows', collapsed: false })
  assert.deepEqual(geometry.hitTest(column.x + 6, column.y + 6, viewport), { kind: 'outline-toggle', axis: 'column', groupId: 'columns', collapsed: false })
})

test('outline level buttons and bracket drawing commands are present for each grouped axis', () => {
  let outline = createSheetOutlineState()
  outline = addSheetOutlineGroup(outline, 'row', 2, 8, 20, 'outer')
  outline = addSheetOutlineGroup(outline, 'row', 4, 6, 20, 'inner')
  outline = addSheetOutlineGroup(outline, 'column', 1, 4, 10, 'cols')
  const geometry = geometryFor(outline)
  for (const control of geometry.outlineLevelRects()) {
    assert.deepEqual(geometry.hitTest(control.x + control.width / 2, control.y + control.height / 2, viewport), {
      kind: 'outline-level', axis: control.axis, level: control.level,
    })
  }
  const scene = createSpreadsheetScene(geometry, viewport, { activeCell: 'A1', selectedCells: [] })
  assert.equal(geometry.outlineBracketLines(viewport).filter(line => line.axis === 'row').length, 4)
  assert.equal(geometry.outlineBracketLines(viewport).filter(line => line.axis === 'column').length, 2)
  assert.ok(scene.commands.some(command => command.kind === 'line' && command.color === '#A8B0BD' && command.width === 2))
  assert.ok(!scene.commands.some(command => command.kind === 'rect' && command.width === 12 && command.height === 12))
  const canvas = readFileSync(new URL('../../src/components/spreadsheet/SpreadsheetCanvas.vue', import.meta.url), 'utf8')
  assert.match(canvas, /<Tooltip\s+v-for="control in outlineToggleRects"/)
  assert.match(canvas, /<Tooltip\s+v-for="control in outlineLevelButtons"/)
  assert.match(canvas, /:aria-label="control\.label"/)
})

test('level and plus/minus operations update the same persisted group state', () => {
  let outline = createSheetOutlineState()
  outline = addSheetOutlineGroup(outline, 'row', 2, 8, 20, 'outer')
  outline = addSheetOutlineGroup(outline, 'row', 4, 6, 20, 'inner')
  outline = setSheetOutlineLevel(outline, 'row', 1)
  assert.ok(outline.groups.every(group => group.collapsed))
  outline = setSheetOutlineCollapsed(outline, 'outer', false)
  assert.equal(outline.groups.find(group => group.id === 'outer').collapsed, false)
  assert.equal(outline.groups.find(group => group.id === 'inner').collapsed, true)
  outline = setSheetOutlineLevel(outline, 'row', 3)
  assert.ok(outline.groups.every(group => !group.collapsed))
  assert.deepEqual([...getCollapsedOutlineIndexes({ count: 20, groups: outline.groups })], [])
})

test('Canvas group hits drive the public command and restore visible geometry through undo and redo', async () => {
  const workbook = createBlankWorkbook()
  const sheet = workbook.sheets[0]
  sheet.rowCount = 20; sheet.columnCount = 10
  sheet.outline = addSheetOutlineGroup(createSheetOutlineState(), 'row', 2, 4, 20, 'rows')
  const studio = new OfficeStudio({ workbook })
  const unitId = studio.activeWorkbookId
  try {
    const live = () => studio.getWorkbookModel(unitId).sheets[0]
    const geometry = geometryFor(live().outline), control = geometry.outlineToggleRects(viewport)[0]
    const hit = geometry.hitTest(control.x + control.width / 2, control.y + control.height / 2, viewport)
    assert.equal(hit.kind, 'outline-toggle')
    assert.equal(studio.executeCommandSync('sheet.command.set-dimension-outline-collapsed', {
      unitId, subUnitId: sheet.id, outlineId: hit.groupId, collapsed: !hit.collapsed,
    }), true)
    assert.equal(live().outline.groups[0].collapsed, true)
    assert.equal(geometryFor(live().outline).rows.size(2), 0)
    await studio.undo('workbook', unitId)
    assert.equal(live().outline.groups[0].collapsed, false)
    assert.equal(geometryFor(live().outline).rows.size(2), 24)
    await studio.redo('workbook', unitId)
    assert.equal(live().outline.groups[0].collapsed, true)
    assert.equal(geometryFor(live().outline).rows.size(2), 0)
  } finally { studio.dispose() }
})

test('outline gutter uses the hidden depth, toggles the complete axis and preserves the explicit Office level API', () => {
  let state = addSheetOutlineGroup(createSheetOutlineState(), 'row', 2, 10, 20, 'parent')
  state = addSheetOutlineGroup(state, 'row', 3, 6, 20, 'child')
  state = addSheetOutlineGroup(state, 'column', 1, 2, 10, 'other')
  const geometry = geometryFor(state)
  assert.deepEqual(geometry.outlineLevelRects().map(({ axis, level, x, y }) => [axis, level, x, y]), [
    ['row', 1, 3, 29], ['row', 2, 23, 29], ['column', 1, 67, 3],
  ])
  assert.equal(sheetOutlineCanvasCommandLevel(state, 'row', 3), undefined)
  state = setSheetOutlineLevel(state, 'row', sheetOutlineCanvasCommandLevel(state, 'row', 2))
  assert.equal(state.groups.find(group => group.id === 'child').collapsed, true)
  assert.equal(sheetOutlineCanvasCommandLevel(state, 'row', 1), 3)
  assert.equal(sheetOutlineCanvasCommandLevel(state, 'column', 1), 1)
  state = setSheetOutlineLevel(state, 'row', 1)
  assert.equal(geometryFor(state).rowOutlineGutterWidth, 40)
  assert.deepEqual(geometryFor(state).outlineToggleRects(viewport).filter(item => item.axis === 'row').map(item => item.groupId), ['parent'])
})

test('outline hit width is six pixels, follows the visible segment and draws the hovered group in the theme color', () => {
  const state = addSheetOutlineGroup(createSheetOutlineState(), 'row', 2, 7, 20, 'details')
  const geometry = geometryFor(state), y = geometry.headerHeight + 3 * 24
  for (const x of [7, 10, 13]) assert.deepEqual(geometry.hitTest(x, y, viewport), { kind: 'outline-line', axis: 'row', groupId: 'details' })
  for (const x of [6, 14]) assert.equal(geometry.hitTest(x, y, viewport), undefined)
  const scene = createSpreadsheetScene(geometry, viewport, { activeCell: 'A1', selectedCells: [], hoveredOutlineId: 'details', interactionTheme: { primary: '#901234' } })
  assert.ok(scene.commands.some(c => c.kind === 'line' && c.width === 2 && c.color === '#901234' && c.x1 === 10 && c.x2 === 18))
  const frozen = new SpreadsheetGeometry({ ...geometry.sheet, freeze: { rows: 2, columns: 0 } })
  const scrolled = { ...viewport, scrollTop: 150 }
  assert.equal(frozen.outlineToggleRects(scrolled).length, 0)
  assert.equal(frozen.hitTest(10, frozen.headerHeight + 32, scrolled), undefined)
})

test('outline permissions affect levels through the protected depth and every atomic unfold of a protected group', () => {
  let state = addSheetOutlineGroup(createSheetOutlineState(), 'row', 1, 9, 20, 'outer')
  state = addSheetOutlineGroup(state, 'row', 3, 6, 20, 'inner')
  assert.equal(sheetOutlineBlockedDepth(state, 'row', group => group.start > 1), 1)
  assert.equal(sheetOutlineBlockedDepth(state, 'row', group => group.id !== 'inner'), 2)
  assert.equal(sheetOutlineBlockedDepth(state, 'column', () => false), 0)
  const folded = setSheetOutlineLevel(state, 'row', 1)
  assert.equal(sheetOutlineBlockedDepth(folded, 'row', group => group.id !== 'outer'), Infinity)
  assert.equal(sheetOutlineBlockedDepth(folded, 'row', () => true), 0)
})

for (const axis of ['row', 'column']) test(`short ${axis} lines keep their hit target inside the owning pane`, () => {
  const outline = addSheetOutlineGroup(createSheetOutlineState(), axis, 1, 1, 10, 'short')
  const sheet = { id: 's', name: 's', rowCount: 10, columnCount: 10, cells: {}, outline, defaultRowHeight: 24, defaultColumnWidth: 24 }
  const view = { ...viewport, zoom: 0.1 }
  const geometry = new SpreadsheetGeometry(sheet)
  const hit = (grid, delta) => axis === 'row' ? grid.hitTest(10, grid.headerHeight + 2.4 + delta, view)
    : grid.hitTest(grid.headerWidth + 2.4 + delta, 10, view)
  assert.deepEqual(hit(geometry, 13), { kind: 'outline-line', axis, groupId: 'short' })
  assert.equal(hit(geometry, 15), undefined)
  const frozen = new SpreadsheetGeometry({ ...sheet, freeze: { rows: 2, columns: 2 } })
  assert.equal(frozen.frozenRows, 2)
  assert.equal(frozen.frozenColumns, 2)
  assert.notEqual(hit(frozen, 13)?.kind, 'outline-line')
})
