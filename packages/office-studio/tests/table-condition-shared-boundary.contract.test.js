import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { test } from 'vitest'
import { applyCellValue, cellFromApi } from '../src/api/model-utils.ts'
import { normalizeWorkbookAutoFilter } from '../src/parser/workbookAutoFilter.ts'
import { assertSheetClipboardWorkbookResources } from '../src/features/sheet-workbench/sheet-clipboard-resource-validation.ts'
import { remapChartSourceDateFilter } from '../src/features/charts/chart-source-import-dates.ts'
import { sheetTableDateOperandSerial, sheetTableConditionNumber } from '../src/features/sheet-tables/sheet-table-condition.ts'

// Deferred shared-contract drafts. Do not treat declarations as executed checks.
const range = { startRow: 0, startCol: 0, endRow: 5, endCol: 0 }
const criterion = filterInfo => ({ kind: 'tableCondition', filterInfo })
const expression = () => criterion({ conditionType: 'logic', compareType: 'and', expectedValue: [
  { conditionType: 'date', compareType: 'today', anchorTime: 0 },
  { conditionType: 'number', compareType: 'between', expectedValue: [45000.25, 47000.5] },
  { conditionType: 'logic', compareType: 'or', expectedValue: [
    { conditionType: 'number', compareType: 'above' },
    { conditionType: 'number', compareType: 'topN', expectedValue: 5 },
    { conditionType: 'string', compareType: 'contains', expectedValue: 'A*?' },
  ] },
] })
const decode = input => normalizeWorkbookAutoFilter({ range, columns: { 0: input }, filteredRows: [3] }).columns[0]
const resources = input => ({ tables: [{ id: 'table', sheetId: 'sheet', name: 'Orders', range,
  showHeaderRow: true, showTotalsRow: false, styleName: 'TableStyleMedium2', columns: [{ id: 'amount', name: 'Amount' }],
  autoFilter: { range, columns: { 0: input }, filteredRows: [3] } }] })

test('the shared application and Rust fixture preserves early calendar thresholds and explicit zones at the 1900 seam', () => {
  const fixtures = JSON.parse(readFileSync(new URL('../../../tests/fixtures/sheets/table-condition-dates.json', import.meta.url), 'utf8'))
  for (const sample of fixtures) {
    let actual
    try { actual = sheetTableDateOperandSerial(sample.text, sample.date1904) } catch { actual = Number.NaN }
    if (sample.serial === null) assert.ok(Number.isNaN(actual), JSON.stringify(sample))
    else assert.ok(Math.abs(actual - sample.serial) < 1e-9, JSON.stringify(sample))
  }
})

test('parser and table clipboard admit detached nested definitions and reject the same malformed rules', () => {
  const input = expression(), decoded = decode(input)
  assert.deepEqual(decoded, input)
  decoded.filterInfo.expectedValue[1].expectedValue[0] = 0
  assert.equal(input.filterInfo.expectedValue[1].expectedValue[0], 45000.25)
  assert.doesNotThrow(() => assertSheetClipboardWorkbookResources(resources(input)))
  for (const invalid of [
    criterion({ conditionType: 'logic', compareType: 'equal', expectedValue: [] }),
    criterion({ conditionType: 'number', compareType: 'topN', expectedValue: 0 }),
    criterion({ conditionType: 'number', compareType: 'topN', expectedValue: 2.5 }),
    criterion({ conditionType: 'number', compareType: 'between', expectedValue: [1] }),
    criterion({ conditionType: 'date', compareType: 'equal', expectedValue: '2026-02-30' }),
    criterion({ conditionType: 'date', compareType: 'today', anchorTime: Number.POSITIVE_INFINITY }),
  ]) {
    assert.throws(() => decode(invalid))
    assert.throws(() => assertSheetClipboardWorkbookResources(resources(invalid)))
  }
})

test('calendar rebasing traverses logic and shifts numeric date thresholds while keeping dynamic counts and ISO definitions', () => {
  const input = expression(), rebased = remapChartSourceDateFilter(input, -1462, true, true)
  assert.deepEqual(rebased.filterInfo.expectedValue[1].expectedValue, [43538.25, 45538.5])
  assert.deepEqual(rebased.filterInfo.expectedValue[0], input.filterInfo.expectedValue[0])
  assert.deepEqual(rebased.filterInfo.expectedValue[2], input.filterInfo.expectedValue[2])
  assert.deepEqual(input, expression())
  assert.deepEqual(remapChartSourceDateFilter(input, -1462, true, false), input)
  const absolute = criterion({ conditionType: 'date', compareType: 'after', expectedValue: '1904-01-01' })
  assert.deepEqual(remapChartSourceDateFilter(absolute, -1462, true, true), absolute)
  const early = criterion({ conditionType: 'number', compareType: 'between', expectedValue: [59, 61] })
  assert.deepEqual(remapChartSourceDateFilter(early, -1462, true, true).filterInfo.expectedValue, [-1402, -1401])
})

test('public missing-value provenance is refreshed by edits and does not poison a later scalar or explicit null', () => {
  const missing = cellFromApi(1, 0, { t: 2 })
  assert.equal(missing.metadata.publicTableValueMissing, true)
  assert.ok(Number.isNaN(sheetTableConditionNumber(missing)))
  const explicitNull = applyCellValue(missing, 1, 0, { v: null })
  assert.equal(explicitNull.metadata.publicTableValueMissing, undefined)
  assert.equal(explicitNull.metadata.publicTableValueNull, true)
  assert.equal(sheetTableConditionNumber(explicitNull), 0)
  const scalar = applyCellValue(explicitNull, 1, 0, 5)
  assert.equal(scalar.metadata.publicTableValueMissing, undefined)
  assert.equal(scalar.metadata.publicTableValueNull, undefined)
  assert.equal(sheetTableConditionNumber(scalar), 5)
  scalar.metadata.publicTableValueMissing = true
  assert.equal(sheetTableConditionNumber(scalar), 5)
})
