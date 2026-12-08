import assert from 'node:assert/strict'
import { test } from 'vitest'
import { importNativeSlicerControls } from '../src/parser/slicerWorkbookImport.ts'
import { normalizeSlicerCaches, getSlicerConnections } from '../src/features/slicer/slicer-connections.ts'
import { connectionFixtureIds as ids, slicerConnectionsWorkbook } from './fixtures/slicer-connections-fixture.js'

const nativePivotPath = 'xl/pivotCache/pivotCacheDefinition1.xml'
function fixture() {
  const book = slicerConnectionsWorkbook()
  const pivot = book.pivotTables.find(report => report.id === ids.primary)
  pivot.name = 'SlicerReport'; pivot.pivotCacheId = 'office-pivot-cache:' + nativePivotPath
  const table = book.tables[0]
  table.officeTableId = 7; table.columns[0].officeColumnId = 9
  const marker = { row: 2, column: 4, rowEmu: 152400, columnEmu: 215900 }
  const drawing = { officeSheetId: 42, from: marker, to: { ...marker, row: 9, column: 7 },
    frame: { width: 2032000, height: 1651000, x: 3175000, y: 508000 }, anchorType: 'position', order: 1 }
  const cache = { pivotCachePath: nativePivotPath, reports: [{ officeSheetId: 42, name: 'SlicerReport' }] }
  const input = { sheets: { 42: 'Reports' }, defaultTimelineStyle: 'TimeSlicerStyleLight1',
    caches: [
      { ...cache, kind: 'slicer', name: 'Regions', partPath: 'xl/slicerCaches/slicerCache1.xml', fieldIndex: 0, sourceName: 'Region',
        memberStates: [{ index: 0, selected: true, value: { kind: 'string', value: 'North' } },
          { index: 1, selected: false, value: { kind: 'string', value: 'South' } }] },
      { kind: 'slicer', name: 'TableRegion', partPath: 'xl/slicerCaches/slicerCache2.xml', sourceName: 'Region', table: { officeTableId: 7, column: 9 } },
      { ...cache, kind: 'timeline', name: 'Calendar', partPath: 'xl/timelineCaches/timelineCache1.xml', fieldIndex: 1, sourceName: 'Date',
        timelineState: { filterType: 'dateBetween', useWholeDay: true, selection: { start: '2026-01-01T00:00:00', end: '2026-02-01T00:00:00' } } },
    ],
    views: [
      { kind: 'slicer', officeSheetId: 42, sheetName: 'Reports', name: 'Regions', cacheName: 'Regions', uid: '{office-slicer}', attributes: { rowHeight: '209550', columnCount: '2', showCaption: '0' } },
      { kind: 'slicer', officeSheetId: 42, sheetName: 'Reports', name: 'At Table', cacheName: 'TableRegion' },
      { kind: 'timeline', officeSheetId: 42, sheetName: 'Reports', name: 'Dates', cacheName: 'Calendar', attributes: { level: '2', selectionLevel: '3', showHeader: '0' } },
    ],
    drawings: [
      { ...drawing, kind: 'slicer', name: 'Regions' },
      { ...drawing, kind: 'slicer', name: 'At Table', order: 2, anchorType: 'none' },
      { ...drawing, kind: 'timeline', name: 'Dates', order: 3 },
    ],
    parts: [{ path: 'xl/timelines/timeline1.xml', xml: '<timelines/>' }],
  }
  return { book, pivot, table, input }
}

test('native control relationships bind typed filters and locations to the existing PivotTable and table', () => {
  const { book, pivot, table, input } = fixture()
  importNativeSlicerControls(book, input)
  assert.deepEqual(normalizeSlicerCaches(book), [])
  const [region, tableView, timeline] = book.slicers
  const [regionCache, tableCache, timelineCache] = book.slicerCaches
  assert.equal(region.id, 'office-slicer:{office-slicer}')
  assert.equal(region.rowHeight, 22)
  assert.equal(region.columnCount, 2)
  assert.equal(region.showCaption, false)
  assert.equal(region.drawing.from.offsetX, 215900 / 9525)
  assert.equal(region.layout.width, 2032000 / 9525)
  assert.equal(regionCache.source.pivotCacheId, 'office-pivot-cache:' + nativePivotPath)
  assert.deepEqual(getSlicerConnections(book, region), { pivotTables: [{ subUnitId: ids.host, pivotTableId: pivot.id }] })
  assert.deepEqual(regionCache.recordSelection, { mode: 'include', values: [{ type: 'string', value: 'North' }] })
  assert.equal(tableView.tableId, table.id)
  assert.deepEqual(tableCache.source, { kind: 'table', subUnitId: ids.host, tableId: table.id, columnId: table.columns[0].id })
  assert.equal(timeline.level, 'month'); assert.equal(timeline.selectionLevel, 'day'); assert.equal(timeline.showHeader, false)
  assert.deepEqual(timelineCache.timelineDateRange, { startDate: 46023, endDate: 46055, useWholeDay: true })
  assert.equal(book.timelineStyles.defaultTimelineStyle, 'TimelineStyleLight1')
  assert.equal(book.metadata.nativeSlicers.parts[0].path, 'xl/timelines/timeline1.xml')
})

test('unresolved pivot identities preserve the related XML rather than binding a lookalike', () => {
  const { book, input } = fixture()
  input.caches[0].pivotCachePath = 'xl/pivotCache/another.xml'
  importNativeSlicerControls(book, input)
  assert.equal(book.slicers.some(view => view.name === 'Regions'), false)
  assert.ok(book.metadata.nativeSlicerDiagnostics.some(value => value.includes('slicerCache1.xml')))
  assert.deepEqual(book.metadata.nativeSlicers, input)
})
