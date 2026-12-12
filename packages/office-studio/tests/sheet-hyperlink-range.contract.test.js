import assert from 'node:assert/strict'
import { effectScope, ref } from 'vue'
import { test } from 'vitest'
import { useSheetHyperlinkRange, useSheetSingleRangePreview } from '../src/components/spreadsheet/use-sheet-hyperlink-range.ts'

const area = { startRow: 1, endRow: 3, startColumn: 1, endColumn: 2 }
function setup() {
  const scope = effectScope(), displayed = ref('a'), allowed = ref(true), current = ref(true)
  const returns = [], sessions = [], restored = []
  const book = { activeSheetId: 'a', sheets: [{ id: 'a', name: 'Source' }, { id: 'b', name: "Peer's data" }]
    .map(sheet => ({ ...sheet, rowCount: 100, columnCount: 20 })) }
  const picker = scope.run(() => useSheetHyperlinkRange({
    workbook: () => current.value ? book : undefined,
    displayed: () => displayed.value,
    readable: (id, range) => current.value && (id === 'a' || id === 'b' && (!range || allowed.value)),
    preview(lifecycle) {
      sessions.push(lifecycle)
      return { display(id) { displayed.value = id; return true }, close() { restored.push(displayed.value); displayed.value = 'a' } }
    },
  }))
  const begin = () => picker.begin('A1', label => returns.push([displayed.value, label]))
  begin()
  return { scope, picker, displayed, allowed, current, restored, returns, sessions, begin }
}

test('preview pins the old sheet, rejects late drags even on returning to a tab and restores before acceptance', () => {
  const { scope, picker, returns, restored } = setup()
  const old = picker.canvas.value
  assert.equal(picker.display('b'), true)
  assert.equal(picker.draft.value, 'Source!A1')
  assert.deepEqual(picker.canvas.value.guides, [])
  old.onPreview(area)
  assert.equal(picker.draft.value, 'Source!A1')
  picker.display('a'); old.onPreview(area)
  assert.equal(picker.draft.value, 'Source!A1')
  picker.display('b'); picker.canvas.value.onPreview(area)
  assert.equal(picker.draft.value, "'Peer''s data'!B2:C4")
  assert.deepEqual(picker.canvas.value.guides, [{ source: 0, range: area }])
  picker.finish(true); scope.stop()
  assert.deepEqual(returns, [['a', "'Peer''s data'!B2:C4"]])
  assert.deepEqual(restored, ['b'])
})

test('composition, multiple ranges, stale source and revoked destination never publish a link draft', () => {
  const { picker, allowed, current, sessions, returns, restored, scope } = setup()
  picker.composing.value = true
  assert.equal(sessions[0].busy(), true)
  assert.equal(picker.display('b'), false)
  picker.finish(true); assert.equal(picker.open.value, true)
  picker.composing.value = false; picker.display('b')
  for (const value of ['A1,B2', 'B2:U4', 'B2:A1', '#gid=a', 'Unknown!A1']) {
    picker.update(value); picker.finish(true); assert.ok(picker.error.value)
  }
  picker.update('B2:C4'); allowed.value = false
  picker.finish(true); assert.ok(picker.error.value)
  assert.equal(picker.canvas.value.canSelect(area), false)
  current.value = false; picker.finish(true)
  assert.equal(picker.open.value, false); assert.deepEqual(restored, ['b']); assert.deepEqual(returns, [])
  scope.stop()
})

test('closing and disposing restore once each and an old cancel callback cannot cancel the next session', () => {
  const { picker, sessions, begin, restored, returns, scope, displayed } = setup()
  picker.display('b'); sessions[0].cancel(); begin(); sessions[0].stop()
  assert.equal(picker.open.value, true); assert.equal(picker.draft.value, 'A1')
  picker.display('b'); scope.stop()
  assert.equal(displayed.value, 'a'); assert.deepEqual(restored, ['b', 'b']); assert.deepEqual(returns, [])
})

test('link permissions use all transitively touched model merges, including those on a temporary peer sheet', async () => {
  const { expandSheetMergedCommandRange } = await import('../src/features/sheet-workbench/sheet-range-command.ts')
  const sheet = { mergedRanges: [
    { startRow: 3, endRow: 5, startCol: 3, endCol: 3 },
    { startRow: 1, endRow: 1, startCol: 2, endCol: 3 },
    { startRow: 0, endRow: 0, startCol: 1, endCol: 2 },
  ] }
  assert.deepEqual(expandSheetMergedCommandRange(sheet, area), { startRow: 1, endRow: 5, startCol: 1, endCol: 3 })
  assert.deepEqual(expandSheetMergedCommandRange(sheet, { startRow: 3, endRow: 3, startCol: 3, endCol: 3 }), sheet.mergedRanges[0])
  assert.equal(area.endColumn, 2)
  assert.throws(() => expandSheetMergedCommandRange(sheet, { ...area, endRow: -1 }), RangeError)
})

test('chart source receives a stable sheet id with its unqualified grid coordinates after restoring the host', () => {
  const scope = effectScope(), displayed = ref('host'), captured = []
  const sheets = [{ id: 'host', name: 'Dashboard' }, { id: 'src', name: 'Q 1' }].map(s => ({ ...s, rowCount: 10, columnCount: 10 }))
  const picker = scope.run(() => useSheetSingleRangePreview({
    workbook: () => ({ activeSheetId: 'host', sheets }), displayed: () => displayed.value, readable: () => true,
    preview: () => ({ display(id) { displayed.value = id; return true }, close() { displayed.value = 'host' } }),
  }, 'chart-source'))
  assert.ok(picker.begin('Dashboard!A1', (...args) => captured.push([displayed.value, ...args])))
  assert.equal(picker.begin('A2', () => assert.fail()), false)
  assert.ok(picker.display('src'))
  assert.match(picker.canvas.value.owner, /^chart-source:/)
  picker.canvas.value.onPreview(area)
  picker.finish(true)
  assert.deepEqual(captured, [['host', "'Q 1'!B2:C4", 'src', area]])
  scope.stop()
})

test('single range input invalidates an earlier drag, but previews in the same drag stay live', () => {
  const { picker, scope } = setup(), drag = picker.canvas.value
  drag.onPreview(area); drag.onPreview({ ...area, endRow: 4 }); assert.match(picker.draft.value, /B2:C5$/)
  picker.update('A4'); drag.onPreview(area); assert.equal(picker.draft.value, 'A4')
  const next = picker.canvas.value
  picker.composing.value = true; picker.composing.value = false
  next.onPreview(area); assert.equal(picker.draft.value, 'A4')
  scope.stop()
})
