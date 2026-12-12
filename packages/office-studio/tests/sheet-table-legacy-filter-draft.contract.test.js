import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { hiddenLegacyTableRecords, legacyRecordCandidateKey, legacyTableFilterFromDraft, usesLegacyTableItems } from '../src/features/sheet-tables/sheet-table-legacy-filter-draft.ts'
import { compilePivotRecordSelection } from '../src/features/pivot/services/pivot-filter-predicate.ts'

function candidate(value, recordValue) {
  return { value, recordValue, key: legacyRecordCandidateKey(value, recordValue) }
}

test('scalar exclusions survive changing a displayed subset and retain absent members', () => {
  const rule = { kind: 'values', selectedItems: ['West', 'South'], selectionMode: 'exclude', comparison: 'tableText' }
  const items = [{ key: 'a', value: 'East' }, { key: 'b', value: 'West' }]
  assert.equal(usesLegacyTableItems(rule), true)
  assert.equal(legacyTableFilterFromDraft(rule, items, ['a'], false), rule)
  assert.deepEqual(legacyTableFilterFromDraft(rule, items, ['b'], false), { ...rule, selectedItems: ['South', 'East'] })
  assert.equal(legacyTableFilterFromDraft(rule, items, ['a', 'b'], true), undefined)
})

test('a raw serial matching two identities can be narrowed to a typed date without dropping an absent member', () => {
  const rule = { kind: 'values', selectedItems: [45123, 'absent'], recordDate1904: true,
    recordSelection: { mode: 'include', values: [45123, { type: 'string', value: 'absent' }] } }
  const date = candidate(45123, { type: 'date', value: 45123 }), number = candidate(45123, { type: 'number', value: 45123 })
  const result = legacyTableFilterFromDraft(rule, [date, number], [date.key], false)
  assert.equal(result.recordDate1904, true)
  const matches = compilePivotRecordSelection(result.recordSelection)
  assert.equal(matches(date.value, date.recordValue), true)
  assert.equal(matches(number.value, number.recordValue), false)
  assert.equal(matches('absent'), true)
})

test('mixed record edits that cannot be expressed by a union of raw and typed values fail before commit', () => {
  const a = candidate(1, { type: 'number', value: 1 }), b = candidate(1, { type: 'boolean', value: true })
  const c = candidate(true, { type: 'boolean', value: true })
  const rule = { kind: 'values', selectedItems: [1], recordSelection: { mode: 'include', values: [1] } }
  assert.throws(() => legacyTableFilterFromDraft(rule, [a, b, c], [b.key], false), /无法区分/)
  assert.deepEqual(rule.recordSelection.values, [1])
})


test('narrowing a visible raw number preserves the same serial hidden as a date by another column', () => {
  const book = createBlankWorkbook(), sheet = book.sheets[0]
  const rows = { startRow: 1, endRow: 3 }, range = { startRow: 0, endRow: 3, startCol: 0, endCol: 1 }
  const rule = { kind: 'values', selectedItems: [45123], recordSelection: { mode: 'include', values: [45123] } }
  sheet.cells['1:0'] = createCell(1, 0, 45123)
  for (const row of [2, 3]) sheet.cells[`${row}:0`] = { ...createCell(row, 0, 45123), authoredStyle: { numberFormat: 'yyyy-mm-dd' } }
  const visible = [candidate(45123, { type: 'number', value: 45123 })]
  const hidden = hiddenLegacyTableRecords(sheet, range, 0, book, rows, rule, visible)
  const next = legacyTableFilterFromDraft(rule, visible, [], false, hidden)
  assert.deepEqual(next.recordSelection, { mode: 'include', values: [{ type: 'date', value: 45123 }] })
  assert.deepEqual(rule.recordSelection.values, [45123])
})
