import assert from 'node:assert/strict'
import { test, vi } from 'vitest'
import { effectScope, nextTick, ref } from 'vue'
import { SpreadsheetGeometry } from '../../src/rendering/spreadsheet/layout.ts'
import { sheetNotePreviewRect, sheetNoteResizeAnchor, sheetNoteSelectionKey, sheetNoteSize } from '../../src/rendering/spreadsheet/note-layout.ts'
import { useSheetNotePreview } from '../../src/components/spreadsheet/use-sheet-note-preview.ts'

const geometry = new SpreadsheetGeometry({ id: 'grid', name: 'Grid', cells: {}, rowCount: 100, columnCount: 20,
  defaultColumnWidth: 80, defaultRowHeight: 24, merges: ['B2:D4'], freeze: { rows: 2, columns: 2 } })
const viewport = { width: 720, height: 360, scrollLeft: 10, scrollTop: 4, zoom: 1.25 }

test('a note persists for one cell or exactly the merged range containing the primary', () => {
  const merged = { startRow: 1, endRow: 3, startColumn: 1, endColumn: 3 }
  assert.equal(sheetNoteSelectionKey(geometry, 'C3', merged), 'B2')
  assert.equal(sheetNoteSelectionKey(geometry, 'C3', { ...merged, endRow: 2 }), undefined)
  assert.equal(sheetNoteSelectionKey(geometry, 'A1', merged), undefined)
  const single = { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }
  assert.equal(sheetNoteSelectionKey(geometry, 'A1', single), 'A1')
  for (const rangeType of [1, 2, 3]) assert.equal(sheetNoteSelectionKey(geometry, 'A1', { ...single, rangeType }), undefined)
})

test('note follows the top right fragment while its CSS size survives scrolling, zoom and clipping', () => {
  const rect = (key, extra = {}) => sheetNotePreviewRect(geometry, { ...viewport, ...extra }, key)
  assert.deepEqual(rect('C3'), { x: geometry.headerWidth + 390, y: geometry.headerHeight + 30, width: 160, height: 72 })
  assert.deepEqual(rect('B2', { scrollLeft: 480, scrollTop: 240 }),
    { x: geometry.headerWidth + 200, y: geometry.headerHeight + 30, width: 160, height: 72 })
  assert.equal(rect('A1', { width: 210 }).x, 42)
  assert.equal(rect('A1', { zoom: 2 }).width, 160)
  assert.equal(rect('A1', { width: 150 }), undefined)
  assert.equal(rect('A1', { height: 50 }), undefined)
  assert.equal(rect('T99'), undefined)
})

test('hover discards stale timers, revoked access and disposed scopes without reviving a previous note', async () => {
  vi.useFakeTimers()
  const scope = effectScope(), key = ref('A1'), hover = ref(), granted = ref(true)
  try {
    const notes = scope.run(() => useSheetNotePreview(() => key.value, () => hover.value, () => granted.value))
    hover.value = 'B1'
    vi.advanceTimersByTime(99)
    assert.equal(notes.temporary.value, undefined)
    hover.value = 'C1'
    vi.advanceTimersByTime(100)
    assert.equal(notes.temporary.value, 'C1')
    granted.value = false
    granted.value = true
    assert.equal(notes.temporary.value, undefined)
    hover.value = 'A1'
    key.value = 'B1'
    await nextTick()
    vi.advanceTimersByTime(100)
    assert.equal(notes.selected.value, 'B1')
    assert.equal(notes.temporary.value, undefined)
    hover.value = 'B1'
    scope.stop()
    vi.advanceTimersByTime(100)
    assert.equal(notes.temporary.value, undefined)
    assert.equal(notes.selected.value, undefined)
  } finally {
    scope.stop()
    vi.useRealTimers()
  }
})


test('note resize preserves native origin, ignores sheet zoom and extends across hidden or unallocated axes', () => {
  const anchor = sheetNoteResizeAnchor(geometry, 'C3', { width: 201, height: 97 })
  assert.deepEqual(anchor, [4, 0, 1, 0, 6, 41, 5, 1])
  assert.deepEqual(sheetNoteSize(geometry, anchor), { width: 201, height: 97 })
  assert.equal(sheetNotePreviewRect(geometry, { ...viewport, zoom: 2 }, 'B2', sheetNoteSize(geometry, anchor)).width, 201)
  const sparse = new SpreadsheetGeometry({ id: 's', name: 's', cells: {}, rowCount: 5, columnCount: 5,
    defaultRowHeight: 20, defaultColumnWidth: 60, hiddenColumns: [2], hiddenRows: [1], columnWidths: { 3: 90 } })
  const prior = [1, 12, 0, 4, 3, 15, 3, 7]
  const resized = sheetNoteResizeAnchor(sparse, 'A1', { width: 230, height: 120 }, prior)
  assert.deepEqual(resized.slice(0, 4), prior.slice(0, 4))
  assert.deepEqual(sheetNoteSize(sparse, resized), { width: 230, height: 120 })
  assert.deepEqual(sheetNoteSize(sparse, undefined), { width: 160, height: 72 })
  for (const width of [0, NaN, Infinity, -1]) assert.equal(sheetNoteResizeAnchor(sparse, 'A1', { width, height: 80 }), undefined)
  const last = sheetNoteResizeAnchor(sparse, 'XFD1048576', { width: 180, height: 72 })
  assert.deepEqual(last, [16383, 0, 1048575, 0, 16383, 180, 1048575, 72])
})

test('native note origin follows its own pane and keeps the authored CSS size', () => {
  const anchor = [3, 8, 1, 4, 5, 8, 4, 4]
  const rect = extra => sheetNotePreviewRect(geometry, { ...viewport, ...extra }, 'A1', sheetNoteSize(geometry, anchor), anchor)
  assert.deepEqual(rect({}), { x: geometry.headerWidth + 300, y: geometry.headerHeight + 35, width: 160, height: 72 })
  assert.equal(rect({ scrollLeft: 26, scrollTop: 30 }).x, geometry.headerWidth + 284)
  assert.equal(rect({ scrollTop: 30 }).y, geometry.headerHeight + 35)
  assert.equal(sheetNotePreviewRect(geometry, viewport, 'T99', sheetNoteSize(geometry, anchor), anchor), undefined)
})


test('pinned native notes remain on their own pane when the source scrolls offscreen', () => {
  const anchor = [3, 8, 1, 4, 5, 8, 4, 4]
  const pinned = extra => sheetNotePreviewRect(geometry, { ...viewport, ...extra }, 'T99', sheetNoteSize(geometry, anchor), anchor, true)
  assert.deepEqual(pinned({}), { x: geometry.headerWidth + 300, y: geometry.headerHeight + 35, width: 160, height: 72 })
  assert.equal(pinned({ scrollTop: 1900 }).y, geometry.headerHeight + 35)
  assert.equal(pinned({ scrollLeft: 280 }), undefined)
  const hidden = new SpreadsheetGeometry({ id: 's', name: 'S', cells: {}, rowCount: 100, columnCount: 20,
    defaultColumnWidth: 80, defaultRowHeight: 24, hiddenRows: [98] })
  assert.equal(sheetNotePreviewRect(hidden, viewport, 'T99', sheetNoteSize(hidden, anchor), anchor, true), undefined)
  assert.equal(sheetNotePreviewRect(geometry, viewport, 'T99', sheetNoteSize(geometry, anchor), anchor), undefined)
})

test('an oversized native note is readable in a narrow viewport without shrinking its VML size', () => {
  const anchor = [0, 0, 0, 0, 15, 0, 50, 0]
  const size = sheetNoteSize(geometry, anchor)
  const small = { ...viewport, width: 320, height: 190 }
  for (const pinned of [true, false]) {
    assert.deepEqual(sheetNotePreviewRect(geometry, small, 'A1', size, anchor, pinned),
      { x: 8, y: 8, width: 304, height: 174 })
  }
  assert.equal(sheetNotePreviewRect(geometry, { ...small, height: 16 }, 'A1', size, anchor, true), undefined)
  const full = sheetNotePreviewRect(geometry, { ...viewport, width: 4000, height: 4000 }, 'A1', size, anchor, true)
  assert.deepEqual({ width: full.width, height: full.height }, sheetNoteSize(geometry, anchor))
  assert.equal(sheetNotePreviewRect(geometry, small, 'A1', size), undefined)
})

test('one-axis note resize keeps the other native marker even if its extent is clipped', () => {
  const anchor = [0, 7, 0, 3, 14, 132, 51, 47]
  const displayed = sheetNotePreviewRect(geometry, viewport, 'A1', sheetNoteSize(geometry, anchor), anchor, true)
  const wide = sheetNoteResizeAnchor(geometry, 'A1', { width: 230, height: displayed.height }, anchor, displayed)
  assert.deepEqual(wide.slice(6), [51, 47])
  assert.equal(sheetNoteSize(geometry, wide).width, 230)
  const short = sheetNoteResizeAnchor(geometry, 'A1', { width: displayed.width, height: 95 }, anchor, displayed)
  assert.deepEqual(short.slice(4, 6), [14, 132])
  assert.equal(sheetNoteSize(geometry, short).height, 95)
  assert.deepEqual(sheetNoteResizeAnchor(geometry, 'A1', displayed, anchor, displayed), anchor)
})
