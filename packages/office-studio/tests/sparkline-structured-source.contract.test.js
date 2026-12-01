import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { normalizeSparklineSourceText, resolveSparklineSource, shiftSparklineSource, sparklineSourceToPublicRange } from '../src/features/sparkline/sparkline-source.ts'

function sample() {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  sheet.id = 'data'; sheet.name = 'Data'
  workbook.tables = [{ id: 'orders', name: 'Orders', sheetId: sheet.id,
    range: { startRow: 0, endRow: 5, startCol: 0, endCol: 2 }, showHeaderRow: true, showTotalsRow: true,
    columns: [{ id: 'input', name: 'Input' }, { id: 'amount', name: 'Amount' }, { id: 'trend', name: 'Trend' }] }]
  return { workbook, sheet }
}

test('explicit structured sparkline sources resolve the real table data and retain their author expression', () => {
  const { workbook, sheet } = sample(), source = 'Orders[Amount]', resolved = resolveSparklineSource(source, sheet, workbook)
  assert.equal(normalizeSparklineSourceText(source), source)
  assert.equal(resolved.status, 'resolved'); assert.equal(resolved.sheet, sheet)
  assert.deepEqual(resolved.range, { startRow: 1, endRow: 4, startCol: 1, endCol: 1 })
  assert.equal(shiftSparklineSource(source, 3, 4), source)
  assert.equal(sparklineSourceToPublicRange(source, sheet, workbook).sheetId, 'data')
})

test('implicit structured sparkline sources use their actual owning cell and reject an unrelated host', () => {
  const { workbook, sheet } = sample(), source = { sourceRange: '[Amount]', targetRange: 'C3' }
  assert.equal(resolveSparklineSource(source, sheet, workbook).status, 'resolved')
  assert.equal(resolveSparklineSource({ ...source, targetRange: 'D3' }, sheet, workbook).reason, 'table-not-found')
  const row = resolveSparklineSource({ sourceRange: '[@Amount]', targetRange: 'C3' }, sheet, workbook)
  assert.deepEqual(row.range, { startRow: 2, endRow: 2, startCol: 1, endCol: 1 })
})

test('deleted structured sparkline columns remain broken and totals resolve only while the real totals row exists', () => {
  const { workbook, sheet } = sample()
  assert.equal(resolveSparklineSource('Orders[Missing]', sheet, workbook).reason, 'table-reference-invalid')
  assert.deepEqual(resolveSparklineSource('Orders[[#Totals],[Amount]]', sheet, workbook).range,
    { startRow: 5, endRow: 5, startCol: 1, endCol: 1 })
  workbook.tables[0].showTotalsRow = false
  assert.equal(resolveSparklineSource('Orders[[#Totals],[Amount]]', sheet, workbook).status, 'broken')
})
