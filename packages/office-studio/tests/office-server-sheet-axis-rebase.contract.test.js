import assert from 'node:assert/strict'
import { test } from 'vitest'
import { applySyncMutations, mergeSyncHistory, syncEquivalent } from '../src/features/collaboration/sync-mutations.ts'
import { rebaseLiteralSheetCells } from '../src/features/collaboration/sync-sheet-cells.ts'

const key = value => ({ kind: 'key', value })
const cellPath = address => [key('sheets'), { kind: 'id', value: 'sheet' }, key('cells'), key(address)]
const cell = (row, column, value) => ({ row, col: column, value, style: {}, id: `${row}:${column}`, formula: null })
const workbook = (cells, axis) => ({ kind: 'workbook', id: 'unit', sheets: [{ id: 'sheet', cells,
  ...(axis ? { metadata: { officeAxisIdentity: { version: 1, ...axis } } } : {}) }] })
const inserted = { row: [
  { origin: 'inserted', first: 0, length: 1 },
  { origin: 'original', first: 0, length: 1_048_575 },
] }
const removed = { row: [
  { origin: 'original', first: 1, length: 1_048_575 },
  { origin: 'at-bottom', first: 0, length: 1 },
] }

test('rebases a populated and a previously blank cell through row insertion without overwriting the inserted cell', () => {
  const before = workbook({ '0:0': cell(0, 0, 'original') })
  const after = workbook({ '1:0': cell(1, 0, 'original'), '0:0': cell(0, 0, 'remote') }, inserted)
  const pending = [{ kind: 'set', path: [...cellPath('0:0'), key('value')], value: 'client' },
    { kind: 'set', path: cellPath('1:1'), value: cell(1, 1, 'new') }]
  const mapped = rebaseLiteralSheetCells(before, after, pending, syncEquivalent)
  const merged = applySyncMutations(after, mapped).sheets[0].cells
  assert.deepEqual(JSON.parse(JSON.stringify(merged)), { '0:0': cell(0, 0, 'remote'), '1:0': cell(1, 0, 'client'), '2:1': cell(2, 1, 'new') })
})

test('preserves offline intent when its stable row was removed or changed independently', () => {
  const before = workbook({ '0:0': cell(0, 0, 'original') })
  const pending = [{ kind: 'remove', path: cellPath('0:0') }]
  assert.throws(() => rebaseLiteralSheetCells(before, workbook({}, removed), pending, syncEquivalent), { code: 'REVISION_CONFLICT' })
  assert.throws(() => rebaseLiteralSheetCells(before, workbook({ '1:0': cell(1, 0, 'remote edit') }, inserted), pending, syncEquivalent),
    { code: 'REVISION_CONFLICT' })
})

test('local undo edits the translated author after a remote row insertion', () => {
  const before = workbook({ '0:0': cell(0, 0, 'local edit') })
  const undo = workbook({ '0:0': cell(0, 0, 'value before local edit') })
  const current = workbook({ '1:0': cell(1, 0, 'local edit'), '0:0': cell(0, 0, 'remote') }, inserted)
  const result = mergeSyncHistory(before, undo, current, 'test-undo')
  assert.equal(result.sheets[0].cells['1:0'].value, 'value before local edit')
  assert.equal(result.sheets[0].cells['0:0'].value, 'remote')
})

test('moving a column preserves the original author and maps a pending clear to its new column', () => {
  const before = workbook({ '0:0': cell(0, 0, 'moved') })
  const after = workbook({ '0:2': cell(0, 2, 'moved'), '0:0': cell(0, 0, 'another column') }, { column: [
    { origin: 'original', first: 1, length: 2 },
    { origin: 'original', first: 0, length: 1 },
    { origin: 'original', first: 3, length: 16_381 },
  ] })
  const pending = [{ kind: 'remove', path: cellPath('0:0') }]
  const mapped = rebaseLiteralSheetCells(before, after, pending, syncEquivalent)
  assert.deepEqual(JSON.parse(JSON.stringify(applySyncMutations(after, mapped).sheets[0].cells)), { '0:0': cell(0, 0, 'another column') })
})
