import assert from 'node:assert/strict'
import { test } from 'vitest'
import { accessibleSheetCell, accessibleSheetRanges } from '../../src/rendering/spreadsheet/accessibility.ts'

// Acceptance drafts: actual NVDA/JAWS/VoiceOver announcements require browser
// and assistive-technology validation in the final verification phase.
const sheet = () => ({ id: 'sheet', name: 'Budget', cells: {}, rowCount: 1048576, columnCount: 16384 })
const geometry = { mergeAt: () => ({ startRow: 1, endRow: 2, startColumn: 1, endColumn: 3 }) }
test('the semantic primary cell uses the merged anchor, one-based ARIA inputs and the whole merge permission', () => {
  const model = sheet(), cell = accessibleSheetCell(model, geometry, 'D3', 'reader')
  assert.deepEqual(cell, { key: 'B2', row: 1, column: 1, rowSpan: 2, columnSpan: 3, readable: true })
  model.rangeProtectionRules = [{ id: 'secret', permissionId: 'secret', ownerUserId: 'owner', allowedUserIds: [], editState: 'onlyMe', viewState: 'noOneElseCanView',
    ranges: [{ startRow: 2, endRow: 2, startCol: 3, endCol: 3 }] }]
  assert.equal(accessibleSheetCell(model, geometry, 'B2', 'reader').readable, false)
  assert.equal(accessibleSheetCell(model, geometry, 'B2', 'owner').readable, true)
})

test('out-of-bounds and chart-sheet selections never invent an accessible grid cell', () => {
  const model = sheet(), plain = { mergeAt: () => undefined }
  for (const key of ['bad', 'A0', 'XFE1', 'A1048577']) assert.equal(accessibleSheetCell(model, plain, key, 'reader'), undefined)
  assert.equal(accessibleSheetCell({ ...model, chartSheet: { primaryChartId: 'chart' } }, plain, 'A1', 'reader'), undefined)
})

test('a full-sheet selection describes its range without enumerating cells or moving the active cell', () => {
  const ranges = [{ startRow: 0, startColumn: 0, endRow: 1048575, endColumn: 16383 }]
  assert.deepEqual(accessibleSheetRanges(ranges), { addresses: ['A1:XFD1048576'], omitted: 0 })
  assert.equal(accessibleSheetCell(sheet(), { mergeAt: () => undefined }, 'A1', 'reader').key, 'A1')
  const disjoint = Array.from({ length: 1000 }, (_, row) => ({ startRow: row, endRow: row, startColumn: 0, endColumn: 0 }))
  assert.deepEqual(accessibleSheetRanges(disjoint), { addresses: ['A1','A2','A3','A4','A5','A6','A7','A8'], omitted: 992 })
  assert.deepEqual(accessibleSheetRanges(undefined, ['A1', 'D9']), { addresses: ['A1', 'D9'], omitted: 0 })
})
