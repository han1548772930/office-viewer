import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { workbookReviewRows, workbookRevisionLocation } from '../src/features/sheet-protection/workbook-revision-review.ts'

function fixture(entry) {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  workbook.metadata = { nativeWorkbookRevisions: { version: 1, sheets: [{ sheetKey: sheet.id, nativeId: 1 }], entries: [
    { logId: 'L', revisionId: 1, nativeSheetId: 1, canReject: true, ...entry },
  ] } }
  return { workbook, sheet, read: () => workbookReviewRows(workbook, { canView: () => true, canEdit: () => true })[0] }
}

test('review will not offer an inverse cut that expands the recorded destination into an adjacent merge', () => {
  const range = (startCol, endCol) => ({ startRow: 0, endRow: 0, startCol, endCol })
  const { sheet, read } = fixture({ kind: 'rm', cellMove: { locationsCurrent: true, sourceNativeSheetId: 1,
    sourceAddress: 'A1:B1', source: range(0, 1), destination: range(4, 5) } })
  for (const merge of [range(3, 4), range(5, 6), { ...range(4, 5), endRow: 1 }]) {
    sheet.mergedRanges = [merge]
    const row = read()
    assert.equal(row.canAccept, true)
    assert.equal(row.canReject, false)
    assert.deepEqual(workbookRevisionLocation(row).range, range(4, 5))
    assert.deepEqual(workbookRevisionLocation(row, 'source').range, range(0, 1))
  }
  sheet.mergedRanges = [range(4, 5)]
  assert.equal(read().canReject, true)
})

test('malformed projected intervals cannot reach the selection or restore path', () => {
  for (const currentInterval of [{ start: -1, end: 2 }, { start: 2, end: 1 }, { start: 1.5, end: 2 }, { start: 0, end: 16384 }]) {
    const { read } = fixture({ kind: 'rrc', rowColumn: { action: 'deleteCol', start: 0, end: 1, currentInterval } })
    const row = read()
    assert.equal(workbookRevisionLocation(row), undefined)
    assert.equal(row.canReject, false)
  }
})

test('a cell now covered by a merge remains locatable but cannot restore through the visible owner', () => {
  const { sheet, read } = fixture({ kind: 'rcc', address: 'B2', before: { value: 7 }, after: { value: null } })
  sheet.mergedRanges = [{ startRow: 0, endRow: 1, startCol: 0, endCol: 1 }]
  const covered = read()
  assert.equal(covered.canReject, false)
  assert.equal(covered.canAccept, true)
  assert.deepEqual(workbookRevisionLocation(covered).range, { startRow: 1, endRow: 1, startCol: 1, endCol: 1 })
  sheet.mergedRanges = [{ startRow: 1, endRow: 2, startCol: 1, endCol: 2 }]
  assert.equal(read().canReject, true)
})


test('historical single-cell access includes all visible merged owner coordinates', () => {
  const { workbook, sheet } = fixture({ kind: 'rcc', address: 'B2', before: { value: 7 }, after: { value: null } })
  sheet.mergedRanges = [{ startRow: 1, startCol: 1, endRow: 2, endCol: 2 }]
  const onlyRecorded = (_, range) => range?.endRow === 1 && range.endCol === 1
  assert.equal(workbookReviewRows(workbook, { canView: onlyRecorded, canEdit: () => true }).length, 0)
  const [row] = workbookReviewRows(workbook, { canView: () => true, canEdit: onlyRecorded })
  assert.equal(row.canAccept, false); assert.equal(row.canReject, false)
  assert.equal(workbookRevisionLocation(row).range.startCol, 1)
})

test('returning deleted axes never places a restored value under a new merge', () => {
  for (const action of ['deleteRow', 'deleteCol']) {
    const { sheet, read } = fixture({ kind: 'rrc', rowColumn: { action, start: 1, end: 1,
      removedCells: [{ row: 1, column: 1, cell: { value: 12, dataType: 'number' } }] } })
    sheet.mergedRanges = [{ startRow: 0, startCol: 0, endRow: 1, endCol: 1 }]
    assert.equal(read().canAccept, true); assert.equal(read().canReject, false)
    sheet.mergedRanges = [{ startRow: 1, startCol: 1, endRow: 2, endCol: 2 }]
    assert.equal(read().canReject, true)
  }
})
