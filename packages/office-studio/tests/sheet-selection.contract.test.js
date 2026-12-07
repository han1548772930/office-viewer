import assert from 'node:assert/strict'
import { test } from 'vitest'
import { normalizeSheetSelection, reconcileSheetSelection, resolveVisibleSheetSelection } from '../src/features/sheet-workbench/sheet-selection.ts'
import { nextSheetSelectionCell, planSheetSelectionShortcut, SheetSelectionDirections as Direction } from '../src/features/sheet-workbench/sheet-selection-navigation.ts'
import { normalizeSheetViewState } from '../src/features/sheet-workbench/sheet-workbench.ts'
import { selectionCount } from '../src/rendering/spreadsheet/selection.ts'
import { parseSheetSelectionOperation, parseSheetSelectionShortcut } from '../src/api/sheet-selection-commands.ts'
import { createCell } from '../src/domain/model.ts'
import { isBlankSheetDataCell, sheetRangeIsBlank, sheetDataRegion, sheetStoredDataRange, sheetMergedData, sheetCellMergeData, offsetSheetRange } from '../src/features/sheet-workbench/sheet-data-region.ts'
import { planSheetCurrentCellSelection } from '../src/features/sheet-workbench/sheet-current-cell-selection.ts'
import { SheetCellShiftDimensions as Dimension } from '../src/features/sheet-workbench/sheet-cell-shift-command.ts'
import { clearSpreadsheetCellContent, clearSheetViewCellContent } from '../src/features/sheet-workbench/sheet-clear-command.ts'
import { normalizeSheetPublicEmptyRows, sheetPublicEmptyRows, transformSheetPublicEmptyRows } from '../src/domain/sheet-sparse-storage.ts'

const range = (startRow, startCol, endRow = startRow, endCol = startCol, rangeType) => ({ startRow, startCol, endRow, endCol,
  ...(rangeType === undefined ? {} : { rangeType }) })
const grid = value => ({ startRow: value.startRow, endRow: value.endRow, startColumn: value.startCol, endColumn: value.endCol,
  ...(value.rangeType === undefined ? {} : { rangeType: value.rangeType }) })
const sheet = (extra = {}) => ({ rowCount: 20, columnCount: 8, defaultRowHeight: 26, defaultColumnWidth: 90, ...extra })
const copy = value => structuredClone(value)

test('selection normalization preserves separate and overlapping rectangles, primary identity and caller ownership', () => {
  const ranges = [range(0, 0, 2, 2), range(1, 1, 3, 3), range(10, 5)], options = { activeRangeIndex: 0, primary: { row: 1, column: 1 } }
  const before = copy({ ranges, options }), state = normalizeSheetSelection(ranges, sheet(), options)
  assert.deepEqual(state, { ranges, activeRangeIndex: 0, primary: { row: 1, column: 1 } })
  state.ranges[0].endRow = 9; state.primary.column = 7
  assert.deepEqual({ ranges, options }, before)
  assert.equal(normalizeSheetSelection(ranges, sheet(), { primary: { row: 1, column: 1 } }).activeRangeIndex, 1)
  assert.equal(normalizeSheetSelection(ranges, sheet()).activeRangeIndex, 2)
})

test('invalid ranges, extents, active indexes and primary coordinates are rejected before a state can be published', () => {
  for (const ranges of [[range(-1, 0)], [range(0, 0, 20, 0)], [range(0, 8)], [range(2, 1, 1, 1)], [range(0.5, 0)],
    [{ ...range(0, 0), rangeType: 4 }], [null], {}]) assert.throws(() => normalizeSheetSelection(ranges, sheet()))
  for (const extent of [sheet({ rowCount: 0 }), sheet({ columnCount: 16_385 }), sheet({ rowCount: Infinity })]) {
    assert.throws(() => normalizeSheetSelection([range(0, 0)], extent), RangeError)
  }
  for (const options of [{ activeRangeIndex: 1 }, { activeRangeIndex: -1 }, { primary: { row: 0, column: 2 } },
    { activeRangeIndex: 0, primary: { row: 2, column: 2 } }, { primary: { row: NaN, column: 0 } }]) {
    assert.throws(() => normalizeSheetSelection([range(0, 0)], sheet(), options), RangeError)
  }
  assert.deepEqual(normalizeSheetSelection([], sheet(), { activeRangeIndex: -1 }), { ranges: [], activeRangeIndex: -1 })
  assert.throws(() => normalizeSheetSelection([], sheet(), { primary: { row: 0, column: 0 } }), RangeError)
})

test('structural reconciliation updates whole-axis intent and clamps the saved primary without merging ranges', () => {
  const before = normalizeSheetSelection([range(15, 0, 18, 7, 1), range(0, 6, 19, 7, 2)], sheet(),
    { activeRangeIndex: 0, primary: { row: 17, column: 6 } })
  const saved = copy(before), after = reconcileSheetSelection(before, sheet({ rowCount: 10, columnCount: 5 }))
  assert.deepEqual(after, { ranges: [range(9, 0, 9, 4, 1), range(0, 4, 9, 4, 2)], activeRangeIndex: 0, primary: { row: 9, column: 4 } })
  assert.deepEqual(before, saved)
})

test('large compact manual hides combine with zero sizes, filtering and outline while the selection stays compact', () => {
  const source = sheet({ rowCount: 1_048_576, columnCount: 16_384,
    rowHiddenSpans: [{ start: 0, end: 900_000, value: true }], columnHiddenSpans: [{ start: 0, end: 16_000, value: true }],
    rowHeights: { 900_001: 0 }, rowAutoHeightSpans: [{ start: 900_001, end: 900_001, value: false }], filteredRows: [900_002],
    outline: { summaryAbove: false, summaryLeft: false, groups: [{ id: 'collapsed', axis: 'row', start: 900_003, end: 900_004, collapsed: true }] } })
  const before = copy(source), state = normalizeSheetSelection([range(0, 0, 1_048_575, 16_383, 3)], source)
  const visible = resolveVisibleSheetSelection(state, source, [900_005])
  assert.deepEqual(visible.ranges, state.ranges)
  assert.deepEqual(visible.primary, { row: 900_006, column: 16_001 })
  assert.deepEqual(source, before)
  assert.equal(source.rowHiddenSpans.length, 1)
  assert.equal(source.hiddenRows, undefined)
})

test('visibility moves the primary to another selected rectangle before replacing only the invisible active rectangle', () => {
  const source = sheet({ hiddenRows: [0, 1, 2] })
  const state = normalizeSheetSelection([range(0, 0, 2, 2), range(10, 5)], source, { activeRangeIndex: 0 })
  assert.deepEqual(resolveVisibleSheetSelection(state, source), { ranges: state.ranges, activeRangeIndex: 1, primary: { row: 10, column: 5 } })
  const hidden = normalizeSheetSelection([range(0, 0, 0, 7, 1), range(2, 0, 2, 7, 1)], source, { activeRangeIndex: 0 })
  assert.deepEqual(resolveVisibleSheetSelection(hidden, source), {
    ranges: [range(3, 0, 3, 7, 1), range(2, 0, 2, 7, 1)], activeRangeIndex: 0, primary: { row: 3, column: 0 },
  })
  const all = sheet({ rowHiddenSpans: [{ start: 0, end: 19, value: true }] })
  assert.deepEqual(resolveVisibleSheetSelection(normalizeSheetSelection([range(0, 0)], all), all), { ranges: [], activeRangeIndex: -1 })
})

test('view restoration retains overlap and active range index; selection counts use the union without enumerating axes', () => {
  const ranges = [range(0, 0, 2, 2), range(1, 1, 3, 3)].map(grid)
  const state = { key: 'B2', anchor: 'A1', ranges, zoom: 125, activeRangeIndex: 0 }, before = copy(state)
  assert.deepEqual(normalizeSheetViewState(sheet(), state), state)
  assert.equal(selectionCount(ranges), 14)
  assert.deepEqual(state, before)
  assert.equal(selectionCount([grid(range(0, 0, 1_048_575, 16_383)), grid(range(1, 1))]), 1_048_576 * 16_384)
  assert.deepEqual(normalizeSheetViewState(sheet(), { ranges: [], activeRangeIndex: -1 }),
    { key: 'A1', anchor: 'A1', ranges: [], activeRangeIndex: -1, zoom: 100 })
})

test('directional primary traversal agrees with an independently enumerated grid for all four directions', () => {
  const source = sheet({ rowCount: 5, columnCount: 5, hiddenRows: [2], hiddenColumns: [2], mergedRanges: [range(0, 0, 1, 1)] })
  const ranges = [range(0, 0, 3, 3), range(4, 4)]
  for (const direction of [Direction.UP, Direction.RIGHT, Direction.DOWN, Direction.LEFT]) {
    const horizontal = direction === Direction.RIGHT || direction === Direction.LEFT
    const reverse = direction === Direction.UP || direction === Direction.LEFT
    const visits = ranges.flatMap((range, index) => {
      const cells = []
      for (let row = range.startRow; row <= range.endRow; row++) for (let column = range.startCol; column <= range.endCol; column++) {
        if (source.hiddenRows.includes(row) || source.hiddenColumns.includes(column)) continue
        const merge = source.mergedRanges.find(merge => row >= merge.startRow && row <= merge.endRow && column >= merge.startCol && column <= merge.endCol)
        if (merge && (row !== merge.startRow || column !== merge.startCol)) continue
        cells.push({ row, column, index, range: merge ?? { startRow: row, endRow: row, startCol: column, endCol: column } })
      }
      return cells.sort((a, b) => horizontal ? a.row - b.row || a.column - b.column : a.column - b.column || a.row - b.row)
    })
    for (let at = 0; at < visits.length; at++) {
      const current = visits[at], expected = visits[(at + (reverse ? -1 : 1) + visits.length) % visits.length]
      const state = normalizeSheetSelection(ranges, source, { activeRangeIndex: current.index, primary: { row: current.row, column: current.column } })
      const next = nextSheetSelectionCell(state, direction, source)
      assert.deepEqual(next, { range: expected.range, primary: { row: expected.row, column: expected.column }, activeRangeIndex: expected.index }, `direction ${direction}, cell ${current.row}:${current.column}`)
    }
  }
})

test('navigation skips a merged interior spanning a million rows and crosses separate selected rectangles', () => {
  const source = sheet({ rowCount: 1_048_576, mergedRanges: [range(0, 0, 1_000_000, 1)] })
  const state = normalizeSheetSelection([range(0, 0, 1_000_001, 1), range(1_048_575, 7)], source)
  state.activeRangeIndex = 0; state.primary = { row: 0, column: 0 }
  assert.deepEqual(nextSheetSelectionCell(state, Direction.RIGHT, source), {
    range: range(1_000_001, 0), primary: { row: 1_000_001, column: 0 }, activeRangeIndex: 0,
  })
  const single = normalizeSheetSelection([range(0, 0), range(10, 5)], sheet(), { activeRangeIndex: 0 })
  assert.deepEqual(nextSheetSelectionCell(single, Direction.LEFT, sheet()), { range: range(10, 5), primary: { row: 10, column: 5 }, activeRangeIndex: 1 })
  assert.equal(nextSheetSelectionCell(normalizeSheetSelection([], source), Direction.RIGHT, source), null)
  assert.throws(() => nextSheetSelectionCell(single, 9, sheet()), TypeError)
})

test('selection command envelopes preserve identity and accept fixed-version nested selection primaries', () => {
  const input = { unitId: 'book', subUnitId: 'sheet', selections: [
    { range: grid(range(0, 0, 2, 2)), primary: { actualRow: 1, actualColumn: 2 }, style: null },
    { range: grid(range(8, 4)), primary: null, style: { color: '#123456' } },
  ] }
  const before = copy(input), request = parseSheetSelectionOperation(input)
  assert.deepEqual(request.options, { activeRangeIndex: 0, primary: { row: 1, column: 2 } })
  assert.deepEqual(request.ranges, input.selections.map(value => ({ ...value.range, unitId: 'book', sheetId: 'sheet' })))
  assert.deepEqual(input, before)
  for (const bad of [undefined, { ...input, unitId: '' }, { ...input, sheetId: 'other' },
    { unitId: 'book', sheetId: 'sheet', ranges: [{ ...grid(range(0, 0)), unitId: 'foreign' }] },
    { unitId: 'book', sheetId: 'sheet', ranges: [grid(range(0.5, 0))] }, { unitId: 'book', sheetId: 'sheet', ranges: {} }]) {
    assert.throws(() => parseSheetSelectionOperation(bad))
  }
})

test('an isolated cell follows sheet boundaries and Enter resumes the first Tab column', () => {
  const source = sheet({ hiddenColumns: [1], hiddenRows: [1] })
  const initial = normalizeSheetSelection([range(0, 0)], source), before = copy(initial)
  const first = planSheetSelectionShortcut(initial, Direction.RIGHT, 'Tab', source)
  assert.deepEqual(first.selection.primary, { row: 0, column: 2 })
  assert.deepEqual(first.tabStart, initial)
  const second = planSheetSelectionShortcut(first.selection, Direction.RIGHT, 'Tab', source, first.tabStart)
  assert.deepEqual(second.selection.primary, { row: 0, column: 3 })
  const enter = planSheetSelectionShortcut(second.selection, Direction.DOWN, 'Enter', source, second.tabStart)
  assert.deepEqual(enter.selection.primary, { row: 2, column: 0 })
  assert.equal(enter.tabStart, undefined)
  assert.deepEqual(initial, before)
  first.tabStart.primary.column = 7
  assert.deepEqual(initial, before)
  const leftEdge = planSheetSelectionShortcut(initial, Direction.LEFT, 'Tab', source)
  assert.deepEqual(leftEdge.selection, initial)
  assert.equal(leftEdge.tabStart, undefined)
  assert.equal(planSheetSelectionShortcut(normalizeSheetSelection([], source), Direction.RIGHT, 'Tab', source), null)
  for (const [direction, key] of [[Direction.DOWN, 'Tab'], [Direction.RIGHT, 'Enter'], [7, 'Enter'], [Direction.RIGHT, 'x']]) {
    assert.throws(() => planSheetSelectionShortcut(initial, direction, key, source), TypeError)
  }
})

test('keyboard navigation retains multiple rectangles and cycles both row and column order after edits', () => {
  const source = sheet(), state = normalizeSheetSelection([range(0, 0, 1, 1), range(5, 5)], source,
    { activeRangeIndex: 0, primary: { row: 0, column: 1 } })
  const before = copy(state)
  const tab = planSheetSelectionShortcut(state, Direction.RIGHT, 'Tab', source)
  assert.deepEqual(tab.selection, { ranges: state.ranges, activeRangeIndex: 0, primary: { row: 1, column: 0 } })
  assert.equal(tab.tabStart, undefined)
  const enter = planSheetSelectionShortcut(tab.selection, Direction.DOWN, 'Enter', source)
  assert.deepEqual(enter.selection.primary, { row: 0, column: 1 })
  const last = normalizeSheetSelection(state.ranges, source, { activeRangeIndex: 0, primary: { row: 1, column: 1 } })
  const other = planSheetSelectionShortcut(last, Direction.DOWN, 'Enter', source)
  assert.deepEqual(other.selection, { ranges: state.ranges, activeRangeIndex: 1, primary: { row: 5, column: 5 } })
  assert.deepEqual(planSheetSelectionShortcut(other.selection, Direction.LEFT, 'Tab', source).selection.primary, { row: 1, column: 1 })
  assert.deepEqual(state, before)
})

test('merged navigation visits a visible representative when its original row and column are hidden', () => {
  const source = sheet({ hiddenRows: [0], hiddenColumns: [0], mergedRanges: [range(0, 0, 2, 2)] })
  const state = normalizeSheetSelection([range(0, 0, 3, 3)], source, { primary: { row: 1, column: 1 } })
  const right = nextSheetSelectionCell(state, Direction.RIGHT, source)
  assert.deepEqual(right.primary, { row: 1, column: 3 })
  assert.deepEqual(nextSheetSelectionCell({ ...state, primary: right.primary }, Direction.LEFT, source),
    { range: range(0, 0, 2, 2), primary: { row: 1, column: 1 }, activeRangeIndex: 0 })
  const isolated = normalizeSheetSelection([range(0, 0, 2, 2)], source, { primary: { row: 1, column: 1 } })
  assert.deepEqual(planSheetSelectionShortcut(isolated, Direction.DOWN, 'Enter', source).selection.primary, { row: 3, column: 1 })
})

test('shortcut commands accept fixed-version keycodes and reject mismatched key and worksheet parameters', () => {
  const target = { unitId: 'book', sheetId: 'sheet' }
  assert.deepEqual(parseSheetSelectionShortcut({ direction: Direction.DOWN, keycode: 13 }, target),
    { ...target, direction: Direction.DOWN, key: 'Enter' })
  assert.deepEqual(parseSheetSelectionShortcut({ unitId: 'second', subUnitId: 'other', direction: Direction.LEFT, key: 'Tab', keycode: 9 }, target),
    { unitId: 'second', sheetId: 'other', direction: Direction.LEFT, key: 'Tab' })
  for (const input of [null, {}, { direction: Direction.RIGHT, key: 'Enter' }, { direction: Direction.RIGHT, key: 'Tab', keycode: 13 },
    { sheetId: 'other', subUnitId: 'sheet', direction: Direction.RIGHT, key: 'Tab' }]) assert.throws(() => parseSheetSelectionShortcut(input, target))
})

const dataSheet = (entries = [], extra = {}) => ({ ...sheet(), mergedRanges: [], cells: Object.fromEntries(entries.map(([row, col, value, patch]) =>
  [`${row}:${col}`, { ...createCell(row, col, value), ...patch }])), ...extra })

test('data blankness follows raw values, formulas and retained public bodies independently of formatting and cached display', () => {
  for (const value of [null, undefined, createCell(0, 0, null), createCell(0, 0, ''),
    { ...createCell(0, 0, null), richText: [], display: 'cached presentation', metadata: { comment: 'note', publicSharedFormulaId: '' } },
    { ...createCell(0, 0, ''), metadata: { publicBody: null } }]) assert.equal(isBlankSheetDataCell(value), true)
  for (const value of [0, false, ' ', '#N/A']) assert.equal(isBlankSheetDataCell(createCell(0, 0, value)), false)
  for (const patch of [{ formula: '=""' }, { formula: ' ' }, { metadata: { publicSharedFormulaId: 'shared-formula-1' } },
    { metadata: { publicBody: {} } }, { metadata: { publicBody: { body: { dataStream: '\r\n' } } } },
    { richText: [{ text: '' }] }, { image: { id: 'authored-image' } }]) {
    assert.equal(isBlankSheetDataCell({ ...createCell(0, 0, null), ...patch }), false)
  }
})

test('clearing shared formula sources removes content metadata from both model and standalone view while preserving unrelated source data', () => {
  const metadata = { publicSharedFormulaId: 'shared-formula-1', publicBody: {}, preserved: { id: 'opaque-source' } }
  const original = { ...createCell(0, 0, null), metadata }, before = copy(original)
  const cleared = clearSpreadsheetCellContent(original)
  assert.equal(isBlankSheetDataCell(cleared), true)
  assert.equal(cleared.metadata.publicSharedFormulaId, undefined)
  assert.equal(cleared.metadata.publicBody, undefined)
  assert.deepEqual(cleared.metadata.preserved, metadata.preserved)
  const view = clearSheetViewCellContent({ row: 0, col: 0, value: '', metadata })
  assert.equal(view.metadata.publicSharedFormulaId, undefined)
  assert.deepEqual(view.metadata.preserved, metadata.preserved)
  assert.deepEqual(original, before)
})

test('data-region closure revisits earlier boundaries and preserves row-only and column-only semantics', () => {
  const source = dataSheet([[3, 1, 1], [3, 2, 1], [3, 3, 1], [2, 3, 1], [1, 3, 1], [1, 2, 1], [1, 1, 1], [1, 0, 1], [0, 0, 1]])
  const before = copy(source), seed = range(3, 1)
  assert.deepEqual(sheetDataRegion(source, seed), range(0, 0, 3, 3))
  assert.deepEqual(sheetDataRegion(source, seed, Dimension.ROWS), seed)
  assert.deepEqual(sheetDataRegion(source, seed, Dimension.COLUMNS), range(3, 1, 3, 3))
  assert.deepEqual(source, before)
  assert.deepEqual(seed, range(3, 1))
})

test('an empty data-region seed expands across adjacent strips while diagonal-only islands remain separate', () => {
  const cross = dataSheet([[1, 2, 1], [2, 1, 1], [2, 3, 1], [3, 2, 1]])
  assert.deepEqual(sheetDataRegion(cross, range(2, 2)), range(1, 1, 3, 3))
  assert.deepEqual(sheetDataRegion(cross, range(2, 2), Dimension.ROWS), range(1, 2, 3, 2))
  assert.deepEqual(sheetDataRegion(cross, range(2, 2), Dimension.COLUMNS), range(2, 1, 2, 3))
  const isolated = dataSheet([[0, 0, 1], [2, 2, 1], [5, 5, 1]])
  for (const seed of [range(0, 0), range(1, 1), range(3, 3, 4, 4)]) assert.deepEqual(sheetDataRegion(isolated, seed), seed)
})

test('data regions count zero, false, shared formulas and empty documents, stop at formatted blanks and ignore view hiding', () => {
  const source = dataSheet([[0, 0, 0], [1, 0, false], [2, 0, null, { formula: '=""' }],
    [3, 0, null, { metadata: { publicBody: {} } }], [4, 0, null, { metadata: { publicSharedFormulaId: 'shared' } }],
    [5, 0, ''], [6, 0, 'separate']], { hiddenRows: [1, 2], filteredRows: [3], hiddenColumns: [0], mergedRanges: [range(0, 0, 0, 3)] })
  assert.deepEqual(sheetDataRegion(source, range(0, 0)), range(0, 0, 4, 0))
  assert.equal(sheetRangeIsBlank(source, range(5, 0, 5, 1)), true)
  assert.equal(sheetRangeIsBlank(source, range(4, 0)), false)
  assert.deepEqual(sheetDataRegion(source, range(0, 2)), range(0, 2))
})

test('sparse Office-limit queries preserve boundary cells without allocating an area-sized matrix', () => {
  const source = dataSheet([[1_048_575, 16_383, 0], [1_048_574, 16_383, false]], { rowCount: 1_048_576, columnCount: 16_384 })
  assert.deepEqual(sheetDataRegion(source, range(1_048_575, 16_383)), range(1_048_574, 16_383, 1_048_575, 16_383))
  assert.equal(sheetRangeIsBlank(source, range(0, 0, 1_048_575, 16_382)), true)
  assert.equal(Object.keys(source.cells).length, 2)
})

test('data queries validate even empty probe strips before retrieving a protected cell', () => {
  const source = dataSheet([[1, 1, 1]]), visited = [], denied = new Error('not viewable')
  let reads = 0
  Object.defineProperty(source.cells, '0:1', { enumerable: true, get() { reads++; return createCell(0, 1, 'secret') } })
  const access = { assertReadable(target) { visited.push({ ...target }); if (target.startRow === 0) throw denied } }
  assert.throws(() => sheetDataRegion(source, range(1, 1), undefined, access), error => error === denied)
  assert.deepEqual(visited, [range(1, 1), range(0, 1)])
  assert.equal(reads, 0)
  assert.throws(() => sheetRangeIsBlank(source, range(0, 1), access), error => error === denied)
  assert.throws(() => sheetStoredDataRange(source, access), error => error === denied)
  assert.equal(reads, 0)
  const empty = dataSheet(), probes = []
  assert.deepEqual(sheetDataRegion(empty, range(0, 0), undefined, { assertReadable(target) { probes.push(target) } }), range(0, 0))
  assert.deepEqual(probes, [range(0, 0), range(1, 0), range(0, 1)])
})

test('query indexes enumerate coordinates without reading unrelated content and permission callbacks receive detached rectangles', () => {
  const source = dataSheet(), seed = range(0, 0)
  let unrelatedReads = 0
  Object.defineProperty(source.cells, '19:7', { enumerable: true, get() { unrelatedReads++; throw new Error('unrelated secret') } })
  const access = { assertReadable(target) { target.endRow = 19; target.endCol = 7 } }
  assert.equal(sheetRangeIsBlank(source, seed, access), true)
  assert.deepEqual(sheetDataRegion(source, seed, undefined, access), seed)
  assert.equal(unrelatedReads, 0)
  assert.deepEqual(seed, range(0, 0))
})

test('query currentness and cancellation reject a reentered permission context before data reads', () => {
  const source = dataSheet(), stale = new Error('stale query owner')
  let changed = false, reads = 0
  Object.defineProperty(source.cells, '0:0', { enumerable: true, get() { reads++; return createCell(0, 0, 1) } })
  const access = { assertCurrent() { if (changed) throw stale }, assertReadable() { changed = true } }
  assert.throws(() => sheetRangeIsBlank(source, range(0, 0), access), error => error === stale)
  assert.equal(reads, 0)
  const aborted = new AbortController(); aborted.abort(new Error('cancelled data query'))
  for (const query of [() => sheetRangeIsBlank(source, range(0, 0), { signal: aborted.signal }),
    () => sheetDataRegion(source, range(0, 0), undefined, { signal: aborted.signal }),
    () => sheetStoredDataRange(source, { signal: aborted.signal })]) assert.throws(query, /cancelled data query/)
  assert.equal(reads, 0)
})

test('stored data extents include formatting and internal blank cells, use actual minima and ignore merge/axis/viewport extents', () => {
  const empty = dataSheet([], { mergedRanges: [range(10, 4, 18, 7)], rowHeights: { 19: 50 } })
  assert.deepEqual(sheetStoredDataRange(empty), range(0, 0))
  empty.cells['6:4'] = createCell(6, 4, null)
  assert.deepEqual(sheetStoredDataRange(empty), range(6, 4))
  empty.cells['2:6'] = createCell(2, 6, 'value')
  assert.deepEqual(sheetStoredDataRange(empty), range(2, 4, 6, 6))
  assert.equal(sheetRangeIsBlank(empty, range(6, 4)), true)
  const result = sheetStoredDataRange(empty); result.startRow = 0
  assert.deepEqual(sheetStoredDataRange(empty), range(2, 4, 6, 6))
})

test('public empty row buckets contribute only stored row extents and follow insert, delete, move and copy permutations', () => {
  const source = dataSheet([], { metadata: { publicCellDataEmptyRows: [3] } })
  assert.deepEqual(sheetStoredDataRange(source), range(3, 0))
  source.cells['7:2'] = createCell(7, 2, 'value')
  assert.deepEqual(sheetStoredDataRange(source), range(3, 2, 7, 2))
  assert.deepEqual(normalizeSheetPublicEmptyRows([3, 1, 3], 20), [1, 3])
  for (const value of [null, {}, [-1], [20], [0.5], [NaN]]) assert.throws(() => normalizeSheetPublicEmptyRows(value, 20), RangeError)
  for (const [edit, expected] of [
    [{ axis: 'row', kind: 'insert', start: 2, count: 2 }, [5]],
    [{ axis: 'row', kind: 'delete', start: 2, count: 2 }, undefined],
    [{ axis: 'row', kind: 'move', start: 3, count: 1, destination: 10 }, [9]],
    [{ axis: 'row', kind: 'copy', start: 3, count: 1, destination: 10 }, [3, 10]],
    [{ axis: 'column', kind: 'insert', start: 2, count: 2 }, [3]],
  ]) {
    const candidate = copy(source)
    transformSheetPublicEmptyRows(candidate, edit)
    assert.deepEqual(candidate.metadata.publicCellDataEmptyRows, expected)
  }
  assert.deepEqual(source.metadata.publicCellDataEmptyRows, [3])
})

test('data queries reject malformed axes, dimensions and stored coordinates without changing their source', () => {
  const source = dataSheet([[0, 0, 1]]), before = copy(source)
  for (const seed of [range(-1, 0), range(0, 0, 20, 1), range(0, 8), range(0.5, 0)]) {
    assert.throws(() => sheetRangeIsBlank(source, seed), RangeError)
    assert.throws(() => sheetDataRegion(source, seed), RangeError)
  }
  for (const dimension of [-1, 2, 'ROWS', null]) assert.throws(() => sheetDataRegion(source, range(0, 0), dimension), TypeError)
  for (const extra of [{ rowCount: 0 }, { rowCount: Infinity }, { columnCount: 16_385 }]) assert.throws(() => sheetStoredDataRange({ ...source, ...extra }), RangeError)
  for (const key of ['01:0', '-1:0', '20:0', '0:8', '0.5:0', '0:0:1']) assert.throws(() => sheetStoredDataRange({ ...source, cells: { [key]: createCell(0, 0, null) } }), RangeError)
  assert.deepEqual(source, before)
})

test('range offsets retain omitted or zero dimensions, detach range type and reject invalid arithmetic and Office overflow', () => {
  const source = range(1, 1, 3, 3, 3), before = copy(source)
  assert.deepEqual(offsetSheetRange(source, 1, 1, 2), range(2, 2, 3, 4))
  assert.deepEqual(offsetSheetRange(source, -1, -1), range(0, 0, 2, 2))
  assert.deepEqual(offsetSheetRange(source, 0, 0, 0, 0), range(1, 1, 3, 3))
  assert.deepEqual(offsetSheetRange(source, 0, 0, 1, 2), range(1, 1, 1, 2))
  assert.deepEqual(offsetSheetRange(range(0, 0), 1_048_575, 16_383), range(1_048_575, 16_383))
  for (const args of [[-2, 0], [0, -2], [0.5, 0], [NaN, 0], [Infinity, 0], [Number.MAX_SAFE_INTEGER, 0],
    [0, 0, -1], [0, 0, 0.5], [0, 0, null], [0, 0, 1, NaN], [1_048_575, 0], [0, 16_383], [0, 0, 1_048_576]]) {
    assert.throws(() => offsetSheetRange(source, ...args), RangeError)
  }
  assert.deepEqual(source, before)
})

test('current-cell activation retains a containing active range and reduces multiple rectangles to the fixed active rectangle', () => {
  const source = dataSheet(), current = normalizeSheetSelection([range(1, 1, 4, 4), range(8, 6)], source,
    { activeRangeIndex: 0, primary: { row: 1, column: 1 } }), before = copy(current)
  assert.deepEqual(planSheetCurrentCellSelection(source, range(3, 3), current),
    { ranges: [range(1, 1, 4, 4)], activeRangeIndex: 0, primary: { row: 3, column: 3 } })
  assert.deepEqual(planSheetCurrentCellSelection(source, range(8, 6), current),
    { ranges: [range(8, 6)], activeRangeIndex: 0, primary: { row: 8, column: 6 } })
  assert.deepEqual(planSheetCurrentCellSelection(source, range(3, 3)),
    { ranges: [range(3, 3)], activeRangeIndex: 0, primary: { row: 3, column: 3 } })
  assert.deepEqual(current, before)
  assert.throws(() => planSheetCurrentCellSelection(source, range(1, 1, 2, 2)), /单个单元格/)
})

test('current-cell activation accepts exactly a merged cell and keeps owner semantics with the existing visibility projection', () => {
  const source = dataSheet([], { mergedRanges: [range(1, 1, 3, 3)], hiddenRows: [1], hiddenColumns: [1] })
  for (const invalid of [range(1, 1), range(2, 2), range(1, 1, 2, 2), range(1, 1, 3, 4)]) {
    assert.throws(() => planSheetCurrentCellSelection(source, invalid), /完整合并单元格/)
  }
  const planned = planSheetCurrentCellSelection(source, range(1, 1, 3, 3))
  assert.deepEqual(planned.primary, { row: 1, column: 1 })
  assert.deepEqual(resolveVisibleSheetSelection(planned, source), {
    ranges: [range(1, 1, 3, 3)], activeRangeIndex: 0, primary: { row: 2, column: 2 },
  })
  assert.deepEqual(source.mergedRanges, [range(1, 1, 3, 3)])
})

test('merge query lists preserve source order and point lookups return detached full ranges or undefined', () => {
  const source = dataSheet([], { mergedRanges: [range(6, 5, 7, 6), range(1, 1, 3, 3)] }), before = copy(source)
  const all = sheetMergedData(source)
  assert.deepEqual(all, source.mergedRanges)
  assert.deepEqual(sheetCellMergeData(source, 2, 2), range(1, 1, 3, 3))
  assert.deepEqual(sheetCellMergeData(source, 1, 1), range(1, 1, 3, 3))
  assert.deepEqual(sheetCellMergeData(source, 3, 3), range(1, 1, 3, 3))
  assert.equal(sheetCellMergeData(source, 0, 0), undefined)
  all[0].startRow = 0; all.push(range(0, 0))
  const cell = sheetCellMergeData(source, 2, 2); cell.endRow = 19
  assert.deepEqual(source, before)
  assert.deepEqual(sheetMergedData(dataSheet()), [])
})

test('merge topology queries authorize the entire matched merge and the full worksheet list, including empty results', () => {
  const source = dataSheet([], { mergedRanges: [range(1, 1, 3, 3)] }), visited = [], denied = new Error('protected merge tail')
  const access = { assertReadable(target) { visited.push({ ...target }); if (target.endRow >= 3 && target.endCol >= 3) throw denied } }
  assert.throws(() => sheetCellMergeData(source, 1, 1, access), error => error === denied)
  assert.deepEqual(visited, [range(1, 1), range(1, 1, 3, 3)])
  assert.throws(() => sheetMergedData(source, access), error => error === denied)
  assert.equal(sheetCellMergeData(source, 0, 0, access), undefined)
  assert.throws(() => sheetMergedData(dataSheet(), { assertReadable() { throw denied } }), error => error === denied)
  assert.throws(() => sheetCellMergeData(source, 0, 0, { assertReadable() { throw denied } }), error => error === denied)
})

test('merge queries reject invalid point coordinates, cancellation and reentrant access before returning topology', () => {
  const source = dataSheet([], { mergedRanges: [range(1, 1, 3, 3)] }), stale = new Error('merge query changed')
  for (const [row, column] of [[-1, 0], [20, 0], [0, 8], [0.5, 0], [NaN, 0], [0, Infinity]]) assert.throws(() => sheetCellMergeData(source, row, column), RangeError)
  const aborted = new AbortController(); aborted.abort(stale)
  assert.throws(() => sheetMergedData(source, { signal: aborted.signal }), error => error === stale)
  assert.throws(() => sheetCellMergeData(source, 1, 1, { signal: aborted.signal }), error => error === stale)
  let changed = false
  assert.throws(() => sheetCellMergeData(source, 1, 1, {
    assertCurrent() { if (changed) throw stale }, assertReadable() { changed = true },
  }), error => error === stale)
})


test('sparse empty rows accept omitted legacy dimensions but reject invalid explicit limits', () => {
  assert.deepEqual(sheetPublicEmptyRows({ metadata: { publicCellDataEmptyRows: [1_048_575, 3, 3] } }), [3, 1_048_575])
  for (const rowCount of [null, 0, -1, 1.5, 1_048_577]) {
    assert.throws(() => sheetPublicEmptyRows({ rowCount, metadata: { publicCellDataEmptyRows: [0] } }), RangeError)
  }
  assert.throws(() => sheetPublicEmptyRows({ rowCount: 3, metadata: { publicCellDataEmptyRows: [3] } }), RangeError)
})
