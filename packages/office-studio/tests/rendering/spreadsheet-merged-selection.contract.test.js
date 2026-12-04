import assert from 'node:assert/strict'
import { test } from 'vitest'
import { SpreadsheetGeometry } from '../../src/rendering/spreadsheet/layout.ts'
import { createSpreadsheetScene, createSpreadsheetSceneLayers, composeSpreadsheetScene } from '../../src/rendering/spreadsheet/scene.ts'
import { hitSelectionFillHandle, selectionFillHandleHitRect, sheetCopyOutlineCommands } from '../../src/rendering/spreadsheet/selection.ts'
import { createSpreadsheetInteractionTheme, SHEET_HEADER_FONT, sheetThemeGridlineColor, sheetEditorCaretColor } from '../../src/rendering/spreadsheet/interaction-theme.ts'
import { canAnimateSheetSelection, nextSheetCopyDashOffset, sheetSelectionMotionProgress, sheetSelectionMotionRects } from '../../src/rendering/spreadsheet/selection-animation.ts'
import { pixelAlignedStrokeRects } from '../../src/rendering/geometry.ts'
import { sheetHiddenHeaderControls } from '../../src/rendering/spreadsheet/header-hidden.ts'
import { createSheetDragScrollState, stepSheetDragScroll } from '../../src/rendering/spreadsheet/drag-scroll.ts'
import { normalizeWorkbook } from '../../src/parser/workbookNormalizer.ts'
import { toExcelWorkbookView } from '../../src/services/excelViewAdapter.ts'

const primary = '#704ed1'
const full = { startRow: 1, endRow: 3, startColumn: 1, endColumn: 3 }
const point = { startRow: 2, endRow: 2, startColumn: 2, endColumn: 2 }
const sheet = extra => ({ id: 'imported', name: 'Imported', cells: { B2: { value: 'Imported merge', rawValue: 'Imported merge' } },
  rowCount: 30, columnCount: 20, defaultColumnWidth: 80.25, defaultRowHeight: 22.5, merges: ['B2:D4'], ...extra })
const viewport = extra => ({ width: 900, height: 500, scrollLeft: 0, scrollTop: 0, zoom: 1, ...extra })

test('the parser DTO and view adapter preserve all imported merge bounds before the selection is drawn', () => {
  const book = normalizeWorkbook({ schemaVersion: 2, parserVersion: 'fixture', format: 'xlsx', fileName: 'merged.xlsx', size: 100,
    payload: { modelType: 'workbook', data: { sheets: [{ name: 'Imported', cells: [],
      mergedRanges: [{ firstRow: 1, lastRow: 3, firstCol: 1, lastCol: 3 }] }] } }, diagnostics: { warnings: [] } })
  assert.deepEqual(book.sheets[0].mergedRanges, [{ startRow: 1, endRow: 3, startCol: 1, endCol: 3 }])
  const view = toExcelWorkbookView(book).sheets[0]
  assert.deepEqual(view.merges, ['B2:D4'])
  const geometry = new SpreadsheetGeometry(view)
  assert.deepEqual(geometry.expandMergedRange({ startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 }), full)
})

test('a sparse imported merge extends the visible axes beyond old dimensions without expanding cells or changing its source', () => {
  const book = normalizeWorkbook({ schemaVersion: 2, parserVersion: 'fixture', format: 'xlsx', fileName: 'sparse-merge.xlsx', size: 100,
    payload: { modelType: 'workbook', data: { sheets: [{ name: 'Imported', cells: [],
      mergedRanges: [{ firstRow: 998, lastRow: 1005, firstCol: 18, lastCol: 29 }] }] } }, diagnostics: { warnings: [] } })
  // Exercise a persisted legacy model that understated the merge's actual extent.
  book.sheets[0].rowCount = 1000; book.sheets[0].columnCount = 20
  const previous = JSON.stringify(book), view = toExcelWorkbookView(book).sheets[0], geometry = new SpreadsheetGeometry(view)
  assert.equal(view.rowCount, 1006); assert.equal(view.columnCount, 30)
  assert.equal(JSON.stringify(book), previous); assert.equal(Object.keys(view.cells).length, 0)
  const expanded = geometry.expandMergedRange({ startRow: 998, endRow: 998, startColumn: 18, endColumn: 18 })
  assert.deepEqual(expanded, { startRow: 998, endRow: 1005, startColumn: 18, endColumn: 29 })
  assert.ok(geometry.columns.offset(30) > geometry.columns.offset(20))
  assert.ok(geometry.rows.offset(1006) > geometry.rows.offset(1000))
})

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
    const scene = createSpreadsheetScene(geometry, view, { activeCell: 'C3', selectedCells: [], selectedRanges,
      interactionTheme: { primary, selectionFill: '#eeddee' } })
    const outline = scene.commands.find(command => command.kind === 'rect' && command.stroke === primary && command.fill === 'transparent')
    const rect = geometry.cellRect(1, 1, view)
    assert.ok(outline, 'The selected merged cell must have an outer border')
    assert.equal(outline.x, rect.x + 0.5); assert.equal(outline.y, rect.y + 0.5)
    assert.equal(outline.width, 3 * 80.25 * 0.75); assert.equal(outline.height, 3 * 22.5 * 0.75)
    assert.equal(scene.commands.some(command => command.kind === 'rect' && command.fill === '#eeddee'), false, 'The primary merged cell remains unfilled')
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
  const scene = createSpreadsheetScene(geometry, view, { activeCell: 'B2', selectedCells: [], selectedRanges: [point],
    interactionTheme: { primary, selectionFill: '#eeddee' } })
  const outlines = scene.commands.filter(command => command.kind === 'rect' && command.stroke === primary && command.fill === 'transparent')
  assert.equal(outlines.length, 4)
  assert.ok(outlines.every(command => command.pixelSnap && command.clip.width > 0 && command.clip.height > 0))
  const fills = scene.commands.filter(command => command.kind === 'rect' && command.fill === '#eeddee')
  assert.equal(fills.length, 0)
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

test('fixed selection palette and whole selection headers retain gray text, 7 percent fill and primary-free active cell', () => {
  const geometry = new SpreadsheetGeometry(sheet({ merges: [], cells: { B2: { value: 'plain' }, C3: { value: 'author', color: '#b02040' } } }))
  const range = { startRow: 1, endRow: 3, startColumn: 1, endColumn: 3 }, theme = createSpreadsheetInteractionTheme()
  assert.equal(theme.primary, '#2C53F1'); assert.equal(theme.selectionFill, 'rgba(44, 83, 241, 0.07)')
  assert.equal(sheetThemeGridlineColor('#E3E5EA', '#1B1C1F'), '#d5d7dc')
  const scene = createSpreadsheetScene(geometry, viewport(), { activeCell: 'B2', selectedCells: [], selectedRanges: [range] })
  const active = geometry.cellRect(1, 1, viewport()), other = geometry.cellRect(2, 2, viewport())
  assert.equal(scene.commands.some(command => command.kind === 'rect' && command.fill === theme.selectionFill && command.x === active.x && command.y === active.y), false)
  assert.ok(scene.commands.some(command => command.kind === 'rect' && command.fill === theme.selectionFill && command.x === other.x && command.y === other.y))
  for (const label of ['B', 'C', 'D', '2', '3', '4']) {
    const header = scene.commands.find(command => command.kind === 'text' && command.text === label && command.font === SHEET_HEADER_FONT)
    assert.ok(header); assert.equal(header.color, '#1B1C1F')
  }
  assert.equal(scene.commands.find(command => command.kind === 'text' && command.text === 'plain').color, '#000000')
  assert.equal(scene.commands.find(command => command.kind === 'text' && command.text === 'author').color, '#b02040')
  assert.equal(sheetEditorCaretColor('#ffffff'), '#000000'); assert.equal(sheetEditorCaretColor('#000000'), '#ffffff')
  assert.equal(sheetEditorCaretColor('#ffffff', '#112233', '#eaf0f9'), '#112233')
  assert.equal(sheetEditorCaretColor('#001122', '#112233', '#eaf0f9'), '#eaf0f9')
})

test('all selected headers reflect whole-axis tint and the active range index owns the only fill handle', () => {
  const geometry = new SpreadsheetGeometry(sheet({ merges: [], rowCount: 8, columnCount: 6 })), view = viewport()
  const ranges = [{ startRow: 0, endRow: 7, startColumn: 1, endColumn: 1, rangeType: 2 }, { startRow: 4, endRow: 4, startColumn: 0, endColumn: 5, rangeType: 1 }]
  const scene = createSpreadsheetScene(geometry, view, { activeCell: 'B2', selectedCells: [], selectedRanges: ranges, activeRangeIndex: 0 })
  assert.ok(scene.commands.some(command => command.kind === 'rect' && command.fill === 'rgba(44, 83, 241, 0.3)' && command.y === 0))
  assert.ok(scene.commands.some(command => command.kind === 'rect' && command.fill === 'rgba(44, 83, 241, 0.3)' && command.x === 0))
  const handles = scene.commands.filter(command => command.kind === 'rect' && command.fill === '#2C53F1' && command.width === 5)
  assert.equal(handles.length, 1)
  const end = geometry.cellRect(7, 1, view, false)
  assert.equal(handles[0].x, end.x + end.width - 3)
})

test('selection widths stay one CSS pixel at every zoom and quantize once for fractional DPR across all frozen panes', () => {
  const geometry = new SpreadsheetGeometry(sheet({ freeze: { rows: 2, columns: 2 } }))
  for (const zoom of [.1, .5, .75, 1, 1.25, 2, 4]) {
    const scene = createSpreadsheetScene(geometry, viewport({ zoom }), { activeCell: 'B2', selectedCells: [], selectedRanges: [full], interactionTheme: { primary } })
    const outlines = scene.commands.filter(command => command.kind === 'rect' && command.stroke === primary && command.fill === 'transparent')
    assert.ok(outlines.length > 0)
    for (const outline of outlines) for (const dpr of [1, 1.25, 1.5, 2]) {
      assert.equal(outline.strokeWidth, 1)
      assert.equal(outline.physicalPixelWidth, undefined)
      const rects = pixelAlignedStrokeRects(outline, dpr, dpr, dpr)
      assert.ok(rects.every(rect => rect.width * dpr <= Math.round(dpr) + 1e-8 || rect.height * dpr <= Math.round(dpr) + 1e-8))
    }
    const freeze = scene.commands.filter(command => command.kind === 'rect' && command.fill === '#A8B0BD')
    assert.equal(freeze.length, 2)
    assert.ok(freeze.every(command => Math.min(command.width, command.height) === 2 * Math.min(1, zoom) && command.pixelSnap === undefined))
    assert.ok(freeze.some(command => command.x === 0)); assert.ok(freeze.some(command => command.y === 0))
    const grid = scene.commands.filter(command => command.kind === 'rect' && command.stroke === '#d5d7dc')
    assert.ok(grid.length > 0 && grid.every(command => command.physicalPixelWidth === true))
  }
})

test('selection motion uses only fixed click conditions, cubic 120ms interpolation and preserved destination model', () => {
  const geometry = new SpreadsheetGeometry(sheet({ merges: [], freeze: { rows: 2, columns: 2 } })), source = { startRow: 3, endRow: 3, startColumn: 3, endColumn: 3 },
    target = { startRow: 4, endRow: 4, startColumn: 4, endColumn: 4 }, event = { button: 0, ctrlKey: false, metaKey: false, shiftKey: false, altKey: false }, motion = { from: source, to: target, startedAt: 100 }
  assert.equal(canAnimateSheetSelection(geometry, [source], { row: 3, column: 3 }, target, event, false), true)
  for (const key of ['ctrlKey', 'metaKey', 'shiftKey', 'altKey']) assert.equal(canAnimateSheetSelection(geometry, [source], { row: 3, column: 3 }, target, { ...event, [key]: true }, false), false)
  assert.equal(canAnimateSheetSelection(geometry, [source], { row: 3, column: 3 }, target, event, true), false)
  assert.equal(canAnimateSheetSelection(geometry, [source, target], { row: 3, column: 3 }, target, event, false), false)
  assert.equal(canAnimateSheetSelection(geometry, [source], { row: 3, column: 3 }, { ...point, startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 }, event, false), false)
  assert.equal(sheetSelectionMotionProgress(motion, 100), 0); assert.equal(sheetSelectionMotionProgress(motion, 160), .875); assert.equal(sheetSelectionMotionProgress(motion, 220), 1)
  const view = viewport(), options = { activeCell: 'E5', selectedCells: [], selectedRanges: [target], interactionTheme: { primary } }, layers = createSpreadsheetSceneLayers(geometry, view, options), before = JSON.stringify(layers.commands)
  const compose = now => composeSpreadsheetScene(layers, geometry, view, { selectionAnimation: sheetSelectionMotionRects(geometry, view, motion, now) })
  const find = value => value.commands.find(command => command.kind === 'rect' && command.stroke === primary && command.fill === 'transparent')
  const start = find(compose(100)), finish = find(compose(220)), origin = geometry.cellRect(3, 3, view)
  assert.equal(start.x, origin.x + .5); assert.equal(start.y, origin.y + .5)
  assert.equal(find(compose(160)).x, finish.x + (start.x - finish.x) * .125)
  assert.equal(JSON.stringify(layers.commands), before)
  assert.ok(layers.selectionVisuals.every(visual => visual.index >= layers.cellBackground.commands.length))
  assert.deepEqual(compose(160).commands.slice(0, layers.cellBackground.commands.length), layers.cellBackground.commands)
  assert.equal(layers.cellBackground.commands.some(command => command.kind === 'rect' && command.stroke === primary), false)
})

test('copy frames use fixed blue base and round white points while preserving an unclipped dash path in each pane', () => {
  const geometry = new SpreadsheetGeometry(sheet({ freeze: { rows: 2, columns: 2 } })), view = viewport({ scrollLeft: 17, scrollTop: 11 })
  const commands = sheetCopyOutlineCommands(geometry, full, view, primary, 1.2), white = commands.filter(command => command.stroke === '#ffffff')
  assert.equal(white.length, 4)
  for (const command of white) {
    assert.deepEqual(command.dash, [0, 8]); assert.equal(command.lineCap, 'round'); assert.equal(command.dashOffset, -1.2)
    assert.equal(command.strokeWidth, 3); assert.equal(command.width, 3 * 80.25); assert.equal(command.height, 3 * 22.5)
  }
  assert.ok(commands.filter(command => command.stroke === primary).every(command => command.strokeWidth === 1.5))
  assert.equal(nextSheetCopyDashOffset(0), .6); assert.equal(nextSheetCopyDashOffset(160), 0)
})

test('hidden header indicators stay compact for a million manually hidden rows and preserve independent filter and outline reasons', () => {
  const source = sheet({ merges: [], rowCount: 1_048_576, rowHiddenSpans: [{ start: 2, end: 1_000_000, value: true }], filteredRows: [1], outlineHiddenRows: [1_000_003], hiddenColumns: [2, 3] })
  const geometry = new SpreadsheetGeometry(source), controls = sheetHiddenHeaderControls(geometry, viewport())
  assert.equal(controls.filter(control => control.axis === 'row').length, 1)
  const row = controls.find(control => control.axis === 'row')
  assert.equal(row.start, 2); assert.equal(row.end, 1_000_000); assert.equal(row.width, 12); assert.equal(row.height, 24)
  const column = controls.find(control => control.axis === 'column')
  assert.equal(column.start, 2); assert.equal(column.end, 3); assert.equal(column.width, 24); assert.equal(column.height, 12)
  assert.deepEqual(source.rowHiddenSpans, [{ start: 2, end: 1_000_000, value: true }])
})

test('unhide controls expose zero sizes and clip at the viewport and freeze boundary instead of floating over another pane', () => {
  const source = sheet({ merges: [], hiddenRows: [3], hiddenColumns: [3], rowHeights: { 0: 0 }, freeze: { rows: 2, columns: 2 } })
  const geometry = new SpreadsheetGeometry(source), view = viewport({ scrollTop: 100, scrollLeft: 200 })
  const controls = sheetHiddenHeaderControls(geometry, view)
  assert.ok(controls.some(control => control.axis === 'row' && control.start === 0 && control.end === 0))
  assert.equal(controls.some(control => control.start === 3), false)
  const origin = controls.find(control => control.axis === 'row' && control.start === 0)
  assert.equal(origin.y, geometry.headerHeight); assert.match(origin.clipPath, /^inset\(/u)
  assert.deepEqual(sheetHiddenHeaderControls(geometry, { ...view, zoom: NaN }), [])
})

test('drag scrolling uses fixed CSS thresholds and the distance beyond them per frame at every zoom', () => {
  const geometry = new SpreadsheetGeometry(sheet({ merges: [] }))
  for (const zoom of [.5, 1, 2]) {
    const view = viewport({ zoom }), state = createSheetDragScrollState(geometry, view, { x: 300, y: 200 })
    const idle = stepSheetDragScroll(geometry, view, { x: view.width - 60, y: view.height - 15 }, state, { mode: 'selection' })
    assert.equal(idle.dx, 0); assert.equal(idle.dy, 0)
    const near = stepSheetDragScroll(geometry, view, { x: view.width - 55, y: view.height - 12 }, state, { mode: 'selection' })
    assert.equal(near.dx, 5); assert.equal(near.dy, 3)
    const far = stepSheetDragScroll(geometry, view, { x: view.width + 40, y: view.height + 35 }, state, { mode: 'selection' })
    assert.equal(far.dx, 100); assert.equal(far.dy, 50)
    const reverse = stepSheetDragScroll(geometry, view, { x: geometry.headerWidth - 8, y: geometry.headerHeight - 6 }, state, { mode: 'selection' })
    assert.equal(reverse.dx, -8); assert.equal(reverse.dy, -6)
  }
})

test('frozen drag origins suppress their fixed axes until crossing and fill or header drags keep their axis restriction', () => {
  const geometry = new SpreadsheetGeometry(sheet({ merges: [], freeze: { rows: 2, columns: 2 } })), view = viewport(),
    origin = { x: geometry.headerWidth + 10, y: geometry.headerHeight + 10 }, state = createSheetDragScrollState(geometry, view, origin)
  const frozen = stepSheetDragScroll(geometry, view, { x: 0, y: 0 }, state, { mode: 'selection' })
  assert.equal(frozen.dx, 0); assert.equal(frozen.dy, 0)
  const point = { x: view.width + 10, y: view.height + 10 }
  const fill = stepSheetDragScroll(geometry, view, point, state, { mode: 'fill', axis: 'row' })
  assert.equal(fill.dx, 0); assert.equal(fill.dy, 25); assert.equal(fill.resetLeft, false); assert.equal(fill.resetTop, true)
  assert.equal(stepSheetDragScroll(geometry, view, point, fill.state, { mode: 'fill', axis: 'row' }).resetTop, false)
  const column = stepSheetDragScroll(geometry, view, point, state, { mode: 'header-selection', axis: 'column' })
  assert.equal(column.dx, 70); assert.equal(column.dy, 0); assert.equal(column.resetLeft, true); assert.equal(column.resetTop, false)
  const moving = stepSheetDragScroll(geometry, view, { x: 0, y: 0 }, state, { mode: 'header-move', axis: 'row' })
  assert.equal(moving.dx, 0); assert.equal(moving.dy, -geometry.headerHeight - geometry.frozenHeight)
  assert.equal(stepSheetDragScroll(geometry, { ...view, zoom: 0 }, point, state, { mode: 'selection' }).dx, 0)
  assert.equal(stepSheetDragScroll(geometry, view, { x: Infinity, y: NaN }, state, { mode: 'selection' }).dy, 0)
})
