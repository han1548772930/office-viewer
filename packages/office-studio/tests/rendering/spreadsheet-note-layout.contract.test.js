import assert from 'node:assert/strict'
import { test, vi } from 'vitest'
import { effectScope, nextTick, ref } from 'vue'
import { SpreadsheetGeometry } from '../../src/rendering/spreadsheet/layout.ts'
import { sheetNotePreviewRect, sheetNoteSelectionKey } from '../../src/rendering/spreadsheet/note-layout.ts'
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
