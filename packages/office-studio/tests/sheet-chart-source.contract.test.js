import assert from 'node:assert/strict'
import { test } from 'vitest'
import { sheetChartSourceLocked } from '../src/features/sheet-workbench/sheet-chart-source.ts'

test('owned and linked reports both keep chart sources under pivot control', () => {
  const chart = { source: { sheetId: 'data', orientation: 'rows' } }
  assert.equal(sheetChartSourceLocked(chart), false)
  assert.equal(sheetChartSourceLocked({ ...chart, pivotTableId: 'external-report' }), true)
  assert.equal(sheetChartSourceLocked({ ...chart, ownedPivot: { id: 'chart-only' } }), true)
  assert.equal(sheetChartSourceLocked({ ...chart, ownedPivot: { id: 'chart-only' }, pivotTableId: undefined }), true)
})
