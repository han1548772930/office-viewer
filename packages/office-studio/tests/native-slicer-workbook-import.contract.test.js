import assert from 'node:assert/strict'
import { test } from 'vitest'
import { importNativeSlicerControls } from '../src/parser/slicerWorkbookImport.ts'
import { normalizeSlicerCaches, getSlicerConnections, getSlicerConnectionReports } from '../src/features/slicer/slicer-connections.ts'
import { setSlicerItems, setSlicerTimelineRange } from '../src/features/slicer/slicer-engine.ts'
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

test('native timeline filters a source field absent from every connected report layout', () => {
  const { book, pivot, input } = fixture()
  const second = book.pivotTables.find(report => report.id === ids.secondary)
  second.name = 'SecondReport'; second.pivotCacheId = pivot.pivotCacheId
  input.sheets[43] = 'Other reports'
  input.caches[2].reports = [...input.caches[2].reports, { officeSheetId: 43, name: second.name }]
  const reports = [pivot, second]
  for (const report of reports) report.fields = report.fields.filter(field => field.sourceColumn !== 1)
  const layouts = reports.map(report => structuredClone(report.fields))
  importNativeSlicerControls(book, input)
  assert.deepEqual(normalizeSlicerCaches(book), [])
  const timeline = book.slicers.find(control => control.type === 'timeline')
  const connected = getSlicerConnectionReports(book, timeline)
  assert.equal(connected.length, 2)
  for (const [index, { field, pivot: report }] of connected.entries()) {
    assert.equal(field.area, 'hidden'); assert.equal(field.sourceColumn, 1)
    assert.deepEqual(report.fields.filter(field => field.area !== 'hidden'), layouts[index])
  }
  setSlicerTimelineRange(book, timeline, { start: '2026-02-01', end: '2026-02-28', level: 'month' })
  for (const { pivot: report } of connected) {
    const sheet = book.sheets.find(sheet => sheet.id === report.anchor.subUnitId)
    assert.deepEqual(report.generatedCellKeys.map(key => sheet.cells[key]?.value).filter(value => typeof value === 'number').sort((a, b) => a - b), [20, 30, 50])
  }
  importNativeSlicerControls(book, input)
  assert.equal(pivot.fields.filter(field => field.sourceColumn === 1).length, 1)
})

test('native slicer retains a value instance while adding a distinct hidden filter for that source', () => {
  const { book, pivot, input } = fixture()
  input.caches[0].sourceName = 'Amount'; input.caches[0].fieldIndex = 2
  delete input.caches[0].memberStates
  const value = pivot.fields.find(field => field.area === 'value')
  const original = structuredClone(value)
  importNativeSlicerControls(book, input)
  assert.deepEqual(normalizeSlicerCaches(book), [])
  const control = book.slicers.find(control => control.name === 'Regions')
  const [{ field }] = getSlicerConnectionReports(book, control)
  assert.equal(field.area, 'hidden'); assert.notEqual(field.id, value.id)
  assert.equal(field.sourceFieldId, value.sourceFieldId)
  setSlicerItems(book, control, ['20'])
  assert.deepEqual(value, original)
  const sheet = book.sheets.find(sheet => sheet.id === pivot.anchor.subUnitId)
  assert.deepEqual(pivot.generatedCellKeys.map(key => sheet.cells[key]?.value).filter(value => typeof value === 'number'), [20, 20])
})

test('native control flags retain missing and explicit states independently from position locking', () => {
  const { book, input } = fixture()
  Object.assign(input.drawings[0], { visible: false, selectable: true })
  Object.assign(input.drawings[2], { visible: true, selectable: false })
  input.views[0].attributes.lockedPosition = '1'
  importNativeSlicerControls(book, input)
  assert.deepEqual(book.slicers.map(view => [view.visible, view.selectable]), [[false, true], [undefined, undefined], [true, false]])
  assert.equal(book.slicers[0].lockedPosition, true)
  assert.deepEqual(normalizeSlicerCaches(book), [])
})

test('a transformed control uses its local center and a grouped control uses its composed frame once', () => {
  const { book, input } = fixture()
  input.drawings[0].frame = { x: 80 * 9525, y: 220 * 9525, width: 80 * 9525, height: 40 * 9525, rotation: 5400000, flipV: true }
  input.drawings[0].keepRatio = true
  const geometry = { width: 80, height: 60, matrix: { a: 1, b: 0, c: 0.5, d: -1, e: 20, f: 90 } }
  input.drawings[2].drawingGeometry = geometry
  importNativeSlicerControls(book, input)
  const [region, , timeline] = book.slicers
  assert.equal(region.drawing.keepRatio, true)
  assert.ok(Math.abs(region.drawingGeometry.matrix.e - 100) < 1e-8)
  assert.ok(Math.abs(region.drawingGeometry.matrix.f - 200) < 1e-8)
  assert.deepEqual(timeline.drawingGeometry, geometry)
  assert.equal(timeline.layout.width, 110)
})

test('members of one native group use separate markers and a rotated frame may start at zero', () => {
  const { book, input } = fixture()
  const geometry = e => ({ width: 80, height: 60, matrix: { a: 1, b: 0, c: 0, d: 1, e, f: 60 } })
  input.drawings[0].drawingGeometry = geometry(10)
  input.drawings[2].drawingGeometry = geometry(410)
  input.drawings[1].anchorType = 'both'
  input.drawings[1].frame = { x: 0, y: 0, width: 80 * 9525, height: 40 * 9525, rotation: 5400000 }
  importNativeSlicerControls(book, input)
  const [first, rotated, last] = book.slicers
  assert.ok(first.drawing.from.column < last.drawing.from.column)
  assert.ok(first.drawing.to.column < last.drawing.to.column)
  assert.ok(Math.abs(rotated.drawingGeometry.matrix.e - 60) < 1e-8)
  assert.ok(Math.abs(rotated.drawingGeometry.matrix.f + 20) < 1e-8)
})
