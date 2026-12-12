import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createChartDefinition, createChartSettingsSourceDefinition } from '../src/features/charts/chart-engine.ts'
import { pivotChartUIWorkbook, pivotChartUIIds as ids } from './fixtures/pivot-chart-ui-fixture.js'
import { sheetChartSourceLocked } from '../src/features/sheet-workbench/sheet-chart-source.ts'

test('owned and linked reports both keep chart sources under pivot control', () => {
  const chart = { source: { sheetId: 'data', orientation: 'rows' } }
  assert.equal(sheetChartSourceLocked(chart), false)
  assert.equal(sheetChartSourceLocked({ ...chart, pivotTableId: 'external-report' }), true)
  assert.equal(sheetChartSourceLocked({ ...chart, ownedPivot: { id: 'chart-only' } }), true)
  assert.equal(sheetChartSourceLocked({ ...chart, ownedPivot: { id: 'chart-only' }, pivotTableId: undefined }), true)
})


test('chart creation and settings require an unambiguous projection even on a different host', () => {
  const book = pivotChartUIWorkbook(), linked = book.charts.find(chart => chart.id === ids.foreign)
  const owned = book.charts.find(chart => chart.id === ids.owned)
  for (const define of [createChartDefinition, createChartSettingsSourceDefinition]) {
    const make = patch => define(book, ids.other, { ...linked, ...patch }, 'draft')
    assert.deepEqual(make({}).source, linked.source)
    for (const pivotTableId of ['', '  ', null, 42, 'missing']) assert.throws(() => make({ pivotTableId }))
    assert.throws(() => make({ ownedPivot: owned.ownedPivot }))
    assert.throws(() => make({ source: { ...linked.source, sheetId: ids.other } }))
    assert.throws(() => make({ source: { ...linked.source, range: { ...linked.source.range, endRow: 100 } } }))
    const duplicate = structuredClone(book.pivotTables[0])
    book.pivotTables.push(duplicate)
    assert.throws(() => make({}))
    book.pivotTables.pop()
    assert.throws(() => define(book, ids.host, { ...owned, source: linked.source }, 'draft'))
  }
  assert.deepEqual(createChartSettingsSourceDefinition(book, ids.host, owned, 'read').source, owned.source)
  assert.throws(() => createChartDefinition(book, ids.host, owned, 'duplicate'))
})

test('empty pivot outputs project exactly their anchor and still validate the original data sheet', () => {
  const book = pivotChartUIWorkbook(), report = book.pivotTables[0], { row, col } = report.anchor
  const config = structuredClone(book.charts.find(chart => chart.id === ids.linked))
  delete report.outputRange
  config.source.range = { startRow: row, endRow: row, startCol: col, endCol: col }
  const make = () => createChartDefinition(book, ids.host, config, 'new')
  assert.deepEqual(make().source, config.source)
  report.anchor.row++
  assert.throws(make)
  report.anchor.row--
  report.source.range.endRow = book.sheets[0].rowCount
  assert.throws(make)
  report.source.range.endRow--
  report.source.unitId = 'other-book'
  assert.throws(make)
})
