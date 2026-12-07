import assert from 'node:assert/strict'
import { test } from 'vitest'
import { calculateSheetAxisAutoFit } from '../src/features/sheet-workbench/sheet-auto-fit.ts'
function view(extra = {}) { return { id: 'axes', name: 'Axes', axisUnit: 'cssPixel', rowCount: 100, columnCount: 26, cells: {}, defaultRowHeight: 26, defaultColumnWidth: 112, rowHeights: {}, columnWidths: {}, ...extra } }

test('ordinary unwrapped automatic rows use line metrics without measuring irrelevant horizontal extents', () => {
  const sheet = view({ cells: { A1: { value: '一👩‍💻é\r\nsecond\rthird\nfourth', fontSize: 18 },
    B1: { value: 'wide text', fontSize: 11, bold: true }, A2: { value: 'single', fontSize: 11 } } })
  const noHorizontalMeasurement = { measure() { throw new Error('Plain row height must not measure width') } }
  assert.equal(calculateSheetAxisAutoFit(sheet, 'row', 0, noHorizontalMeasurement), 122)
  assert.equal(calculateSheetAxisAutoFit(sheet, 'row', 1, noHorizontalMeasurement), 26)
  for (const extra of [{ wrap: true }, { rotation: 45 }, { shrinkToFit: true }, { rotationVertical: true },
    { richText: [{ text: 'wide text', fontSize: 30 }] }]) {
    const styled = view({ cells: { A1: { value: 'wide text', fontSize: 11, ...extra } } })
    let measurements = 0
    calculateSheetAxisAutoFit(styled, 'row', 0, { measure: text => { measurements++; return text.length * 8 } })
    assert.ok(measurements > 0, JSON.stringify(extra))
  }
})

