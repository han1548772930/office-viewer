import assert from 'node:assert/strict'
import { test } from 'vitest'
import { initializeWorkbookDrawingStates } from '../src/features/sheet-drawings/sheet-drawing-model-lifecycle.ts'
import { importNativeSlicerControls } from '../src/parser/slicerWorkbookImport.ts'
import { compileTimelineSerialRange, compileTimelineSerialCondition } from '../src/features/slicer/timeline-date-filter.ts'
import { normalizeSlicerCaches, getSlicerConnections, getSlicerConnectionReports } from '../src/features/slicer/slicer-connections.ts'
import { setSlicerItems, setSlicerTimelineRange } from '../src/features/slicer/slicer-engine.ts'
import { connectionFixtureIds as ids, slicerConnectionsWorkbook } from './fixtures/slicer-connections-fixture.js'

const nativePivotPath = 'xl/pivotCache/pivotCacheDefinition1.xml'
function fixture() {
  const book = slicerConnectionsWorkbook()
  // Start at the native reader boundary, before controls and drawing roots exist.
  // Tests for existing arrangements supply their own native drawing state.
  book.slicers = []
  book.slicerCaches = []
  delete book.sheets.find(sheet => sheet.id === ids.host).drawingState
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


test('native grouped slicer and timeline use the child transform even when the outer frame is absent', () => {
  const { book, input } = fixture()
  for (const item of input.drawings) {
    delete item.from; delete item.to
    item.frame = { width: 0, height: 0 }
    item.drawingGeometry = { width: 120, height: 64, matrix: { a: 1, b: 0, c: 0.5, d: 1, e: 20, f: 90 } }
  }
  importNativeSlicerControls(book, input)
  assert.equal(book.slicers.length, 3)
  for (const view of book.slicers) {
    assert.equal(view.layout.width, 152); assert.equal(view.layout.height, 64)
    assert.equal(view.drawingGeometry.matrix.c, 0.5)
    assert.ok(view.drawing.from && view.drawing.to)
  }
})


test('native controls sharing an anchor paint in drawing child order and preserve an explicit user arrangement', () => {
  const { book, input } = fixture()
  const [region, atTable, dates] = input.drawings
  dates.order = region.order = 4
  input.drawings = [dates, region, atTable]
  importNativeSlicerControls(book, input)
  assert.deepEqual(book.slicers.map(item => item.name), ['At Table', 'Dates', 'Regions'])
  assert.deepEqual(book.slicers.map(item => item.drawing.zIndex), [2, 4, 4])
  assert.equal(book.slicers[2].cacheId, book.slicerCaches[0].id)
  initializeWorkbookDrawingStates(book)
  const host = book.sheets.find(sheet => sheet.id === ids.host)
  const roots = () => host.drawingState.rootOrder.filter(ref => ['timeline', 'slicer'].includes(ref.kind)).map(ref => ref.id)
  assert.deepEqual(roots(), book.slicers.map(item => item.id))
  host.drawingState.rootOrder.reverse()
  const arranged = roots()
  importNativeSlicerControls(book, input)
  initializeWorkbookDrawingStates(book)
  assert.deepEqual(roots(), arranged)
})

test('an ambiguous drawing cannot replace an existing anchor by map insertion order', () => {
  const { book, input } = fixture()
  input.drawings.push({ ...input.drawings[0], order: 99 })
  importNativeSlicerControls(book, input)
  assert.deepEqual(book.slicers.map(item => item.name), ['At Table', 'Dates'])
  assert.match(book.metadata.nativeSlicerDiagnostics.join(' '), /Regions/)
})

test('legacy controls without an order keep their original slot', () => {
  const { book, input } = fixture()
  delete input.drawings[1].order
  input.drawings[2].order = 0
  importNativeSlicerControls(book, input)
  assert.deepEqual(book.slicers.map(item => item.name), ['Dates', 'At Table', 'Regions'])
})


test('an unbound control removes only its empty ancestors before chart and drawing initialization', () => {
  const { book, input } = fixture()
  input.views[0].cacheName = 'absent'
  input.views[1].uid = ''
  const host = book.sheets.find(sheet => sheet.id === ids.host)
  const frame = { width: 200, height: 100, matrix: { a: 1, b: 0, c: 0, d: 1, e: 10, f: 20 } }
  const group = id => ({ kind: 'group', id })
  const valid = { kind: 'slicer', id: 'office-slicer:[42,"slicer","At Table"]' }
  host.drawingState = { version: 1, revision: 2, rootOrder: [group('mixed')], groups: [
    { id: 'mixed', frame, members: [group('middle'), valid], visible: false },
    { id: 'middle', frame, members: [group('inner')] },
    { id: 'inner', frame, members: [{ kind: 'slicer', id: 'office-slicer:{office-slicer}' }] },
  ] }
  importNativeSlicerControls(book, input)
  initializeWorkbookDrawingStates(book)
  assert.deepEqual(host.drawingState.groups.map(g => g.id), ['mixed'])
  assert.deepEqual(host.drawingState.groups[0].members, [valid])
  assert.equal(host.drawingState.groups[0].visible, false)
  assert.equal(book.metadata.nativeSlicerUnboundDrawingStates[0].state.groups.length, 3)
  assert.equal(book.metadata.nativeSlicers.views.length, 3)
})

test('duplicate native view identities do not accidentally bind the first occurrence', () => {
  const { book, input } = fixture()
  input.views[1].uid = input.views[0].uid
  importNativeSlicerControls(book, input)
  initializeWorkbookDrawingStates(book)
  assert.deepEqual(book.slicers.map(view => view.name), ['Dates'])
  assert.equal(book.metadata.nativeSlicerDiagnostics.length, 2)
})

test('a failed native view never authorizes removal of an unrelated missing media ref', () => {
  const { book, input } = fixture()
  input.views[0].cacheName = 'absent'
  const host = book.sheets.find(sheet => sheet.id === ids.host)
  host.drawingState = { version: 1, revision: 0, groups: [], rootOrder: [
    { kind: 'slicer', id: 'office-slicer:{office-slicer}' }, { kind: 'image', id: 'missing' },
  ] }
  importNativeSlicerControls(book, input)
  assert.throws(() => initializeWorkbookDrawingStates(book))
})


test('duplicate native caches quarantine every conflicting source before creating a hidden report instance', () => {
  for (const collision of [{ name: 'Other' }, { partPath: 'xl/timelineCaches/another.xml', name: 'CALENDAR' }]) {
    const { book, pivot, input } = fixture()
    pivot.fields = pivot.fields.filter(field => field.sourceColumn !== 1)
    input.caches.push({ ...input.caches[2], ...collision })
    importNativeSlicerControls(book, input)
    assert.deepEqual(book.slicers.map(view => view.name), ['Regions', 'At Table'])
    assert.deepEqual(book.slicerCaches.map(cache => cache.name), ['Regions', 'TableRegion'])
    assert.equal(pivot.fields.some(field => field.sourceColumn === 1), false)
    assert.deepEqual(book.metadata.nativeSlicers, input)
    assert.ok(book.metadata.nativeSlicerDiagnostics.some(message => message.includes('缓存标识重复')))
  }
})

test('missing drawings, invalid geometry and disconnected sources never materialize pivot state', () => {
  for (const reason of ['absent', 'invalid', 'source', 'index', 'report', 'duplicate']) {
    const { book, pivot, input } = fixture()
    pivot.fields = pivot.fields.filter(field => field.sourceColumn !== 1)
    for (const field of pivot.fields) delete field.sourceFieldId
    input.views.shift()
    if (reason === 'absent') input.drawings.pop()
    if (reason === 'invalid') input.drawings[2].drawingGeometry = {}
    if (reason === 'source') input.caches[2].sourceName = 'Unknown'
    if (reason === 'index') input.caches[2].fieldIndex = -1
    if (reason === 'report') book.pivotTables.push({ ...structuredClone(pivot), id: 'duplicate' })
    if (reason === 'duplicate') input.caches[2].reports.push({ ...input.caches[2].reports[0] })
    const previous = structuredClone({ pivot, caches: book.pivotCaches })
    importNativeSlicerControls(book, input)
    assert.deepEqual(book.slicers.map(view => view.name), ['At Table'], reason)
    assert.deepEqual({ pivot, caches: book.pivotCaches }, previous, reason)
  }
})

test('ambiguous table and column identifiers cannot select an arbitrary Office table', () => {
  for (const duplicateTable of [true, false]) {
    const { book, table, input } = fixture()
    if (duplicateTable) book.tables.push({ ...structuredClone(table), id: 'duplicate' })
    else table.columns[1].officeColumnId = table.columns[0].officeColumnId
    importNativeSlicerControls(book, input)
    assert.deepEqual(book.slicers.map(view => view.name), ['Regions', 'Dates'])
    assert.equal(book.metadata.nativeSlicers.caches.length, 3)
  }
})

test('a shared native cache binds once if its first view lacks a drawing', () => {
  const { book, pivot, input } = fixture()
  pivot.fields = pivot.fields.filter(field => field.sourceColumn !== 1)
  input.views.unshift({ ...input.views[2], name: 'Unplaced' })
  input.views.push({ ...input.views[3], name: 'Second' })
  input.drawings.push({ ...input.drawings[2], name: 'Second', order: 4 })
  importNativeSlicerControls(book, input)
  assert.deepEqual(book.slicers.map(view => view.name), ['Regions', 'At Table', 'Dates', 'Second'])
  assert.equal(book.slicers[2].cacheId, book.slicers[3].cacheId)
  assert.equal(book.slicerCaches.length, 3)
  assert.equal(pivot.fields.filter(field => field.sourceColumn === 1 && field.area === 'hidden').length, 1)
})


test('case variants of a native revision GUID cannot both bind to the same control identity', () => {
  const { book, input } = fixture()
  input.views[0].uid = '{AA111111-2222-4333-8444-555555555555}'
  input.views[2].uid = input.views[0].uid.toLowerCase()
  importNativeSlicerControls(book, input)
  assert.deepEqual(book.slicers.map(view => view.name), ['At Table'])
  assert.equal(book.metadata.nativeSlicers.views[0].uid, input.views[0].uid)
})


test('cache comparisons distinguish an exclusive timeline end from an inclusive between condition', () => {
  for (const [operator, exclusive] of [['lessThan', true], ['lessThanOrEqual', false]]) {
    const { book, input } = fixture()
    Object.assign(input.caches[2].timelineState, { field: 1, useWholeDay: false,
      comparison: { and: true, operators: ['greaterThanOrEqual', operator], values: [46023.5, 46024] } })
    importNativeSlicerControls(book, input)
    const timeline = book.slicerCaches.find(cache => cache.type === 'timeline')
    if (exclusive) {
      assert.deepEqual(timeline.timelineDateRange, { startDate: 46023.5, endDate: 46024, useWholeDay: false })
      assert.equal(timeline.timelineDateCondition, undefined)
    } else {
      assert.deepEqual(timeline.timelineDateCondition, { operator: 'between', expected: [46023.5, 46024], useWholeDay: false })
      assert.equal(timeline.timelineDateRange, undefined)
    }
  }
})

test('native date comparisons keep their arity and Excel day 60 even with a clock', () => {
  for (const operator of ['equal', 'notEqual', 'olderThan', 'olderThanOrEqual', 'newerThan', 'newerThanOrEqual', 'notBetween']) {
    const { book, input } = fixture()
    book.date1904 = false
    input.caches[2].timelineState = { filterType: 'date' + operator[0].toUpperCase() + operator.slice(1), useWholeDay: false,
      selection: { start: '1900-02-29T12:00:00', end: '1900-03-01T06:00:00' } }
    importNativeSlicerControls(book, input)
    assert.deepEqual(book.slicerCaches.find(cache => cache.type === 'timeline').timelineDateCondition,
      { operator, expected: operator === 'notBetween' ? [60.5, 61.25] : 60.5, useWholeDay: false })
  }
})

test('invalid timeline comparisons and fields stay unbound without changing a report', () => {
  for (const patch of [{ field: 2 }, { comparison: { and: false, operators: ['greaterThanOrEqual', 'lessThan'], values: [5, 7] } },
    { comparison: { and: true, operators: ['greaterThanOrEqual', 'lessThan'], values: [5, 5] } }]) {
    const { book, input, pivot } = fixture()
    pivot.fields = pivot.fields.filter(field => field.sourceColumn !== 1)
    Object.assign(input.caches[2].timelineState, patch)
    importNativeSlicerControls(book, input)
    assert.deepEqual(book.slicers.map(view => view.name), ['Regions', 'At Table'])
    assert.equal(pivot.fields.some(field => field.sourceColumn === 1), false)
    assert.deepEqual(book.metadata.nativeSlicers, input)
  }
})

test('timeline pair ordering preserves each bound and comparison without editing the native cache', () => {
  for (const outside of [false, true]) {
    const { book, input } = fixture()
    const cache = input.caches[2]
    cache.timelineState = { filterType: outside ? 'dateNotBetween' : 'dateBetween', useWholeDay: false,
      comparison: { and: !outside, operators: outside ? ['greaterThan', 'lessThan'] : ['lessThan', 'greaterThanOrEqual'], values: [11.25, 10.5] } }
    const original = structuredClone(cache)
    importNativeSlicerControls(book, input)
    const timeline = book.slicerCaches.find(item => item.type === 'timeline')
    if (outside) assert.deepEqual(timeline.timelineDateCondition, { operator: 'notBetween', expected: [10.5, 11.25], useWholeDay: false })
    else assert.deepEqual(timeline.timelineDateRange, { startDate: 10.5, endDate: 11.25, useWholeDay: false })
    assert.deepEqual(cache, original)
  }
})

test('invalid native predicates cannot silently bind as an unfiltered control', () => {
  for (const reason of ['unsupported', 'unreadable', 'duplicate', 'conflict', 'missing-flag']) {
    const { book, input } = fixture()
    const cache = input.caches[0], [first, second] = cache.memberStates
    if (reason === 'unsupported') cache.unsupportedFilter = true
    if (reason === 'unreadable') delete first.value
    if (reason === 'duplicate') second.index = first.index
    if (reason === 'conflict') second.value = first.value
    if (reason === 'missing-flag') delete first.selected
    input.caches[2].unsupportedFilter = true
    importNativeSlicerControls(book, input)
    assert.deepEqual(book.slicers.map(view => view.name), ['At Table'], reason)
    assert.deepEqual(book.metadata.nativeSlicers, input)
  }
})

test('repeated typed cache members coalesce without collapsing a date into its numeric serial', () => {
  const { book, input } = fixture()
  book.date1904 = false
  input.caches[0].memberStates = ['n', 'n', 'd', 's'].map((kind, index) => ({ index, selected: index < 3,
    value: kind === 'd' ? { kind: 'date', value: '1900-02-29' } : { kind: kind === 's' ? 'string' : 'number', value: '60' } }))
  importNativeSlicerControls(book, input)
  assert.deepEqual(book.slicerCaches.find(cache => cache.name === 'Regions').recordSelection,
    { mode: 'include', values: [{ type: 'number', value: 60 }, { type: 'date', value: 60 }] })
})

test('native cache UIDs are independent of model IDs and collisions quarantine both source parts', () => {
  for (const collision of [false, true]) {
    const { book, input } = fixture()
    const uid = '{AB111111-2222-4333-8444-555555555555}'
    input.caches[0].uid = uid
    if (collision) input.caches[2].uid = uid.toLowerCase()
    importNativeSlicerControls(book, input)
    if (collision) assert.deepEqual(book.slicers.map(view => view.name), ['At Table'])
    else {
      assert.equal(book.slicerCaches[0].id, 'office-slicer-cache:' + input.caches[0].partPath)
      assert.equal(book.slicers[0].cacheId, book.slicerCaches[0].id)
    }
    assert.equal(book.metadata.nativeSlicers.caches[0].uid, uid)
  }
})


test('unbound source follows the rejected view, not subsequent removal of a bound control', () => {
  const { book, input } = fixture()
  input.views.forEach((item, i) => { item.partPath = `views/${i}.xml` })
  input.parts = [...input.views, ...input.caches].map(({ partPath: path }, i) => ({ path, owner: i < 3 ? 'sheet' : 'book', xml: '<part/>' }))
  input.drawings.forEach(item => { item.xml = '<anchor/>' })
  input.extensions = ['book', 'sheet', 'other'].map(owner => ({ owner, xml: '<ext/>' }))
  input.styles = [{ owner: 'styles', xml: '<style/>' }]
  input.caches[2].unsupportedFilter = true
  importNativeSlicerControls(book, input)
  assert.deepEqual(book.slicers.map(view => view.name), ['Regions', 'At Table'])
  book.slicers.splice(0, 1)
  assert.deepEqual(book.metadata.nativeSlicerUnbound, { parts: [2, 5], drawings: [2], extensions: [0, 1], styles: [0] })
  const valid = fixture()
  importNativeSlicerControls(valid.book, { ...input, caches: valid.input.caches })
  assert.equal(valid.book.metadata.nativeSlicerUnbound, undefined)
})

test('orphan extension and missing compatibility resources survive apart from editable controls', () => {
  const { book, input } = fixture()
  input.parts = []
  input.drawings.forEach((item, index) => Object.assign(item, { owner: index === 2 ? 'broken' : 'live', xml: '<anchor/>' }))
  input.extensions = [{ owner: 'lost', xml: '<ext/>' }, { owner: 'live', xml: '<ext/>' }]
  input.detachedExtensions = [0]
  input.drawingDependencies = { broken: { missingContentTypes: ['xl/media/missing.bin'] } }
  importNativeSlicerControls(book, input)
  assert.equal(book.slicers.length, 3)
  assert.deepEqual(book.metadata.nativeSlicerUnbound, { parts: [], drawings: [2], extensions: [0], styles: [] })
  assert.equal(book.metadata.nativeSlicerDiagnostics.length, 2)
})

test('whole-day custom filter pairs preserve strict and inclusive edges in either order', () => {
  for (const outside of [true, false]) for (const reversed of [true, false]) {
    for (const lowerInclusive of [true, false]) for (const upperInclusive of [true, false]) {
      const { book, input } = fixture()
      const terms = [[(outside ? 'lessThan' : 'greaterThan') + (lowerInclusive ? 'OrEqual' : ''), 59.75],
        [(outside ? 'greaterThan' : 'lessThan') + (upperInclusive ? 'OrEqual' : ''), 62.25]]
      if (reversed) terms.reverse()
      input.caches[2].timelineState = { filterType: outside ? 'dateNotBetween' : 'dateBetween', useWholeDay: true,
        comparison: { and: !outside, operators: terms.map(term => term[0]), values: terms.map(term => term[1]) } }
      importNativeSlicerControls(book, input)
      const model = book.slicerCaches.find(item => item.type === 'timeline')
      if (outside) {
        const expected = !lowerInclusive && !upperInclusive ? [59.75,62.25] : [lowerInclusive ? 60 : 59, upperInclusive ? 61 : 62]
        assert.deepEqual(model.timelineDateCondition, { operator: 'notBetween', expected, useWholeDay: true })
      } else assert.deepEqual(model.timelineDateRange, { startDate: lowerInclusive ? 59 : 60, endDate: upperInclusive ? 63 : 62, useWholeDay: true })
    }
  }
})

test('empty whole days and empty exact intervals cannot be widened into a display selection', () => {
  for (const [useWholeDay, values] of [[true, [59.5,60.75]], [false, [1, 1 + Number.EPSILON]]]) {
    const { book, input } = fixture()
    Object.assign(input.caches[2].timelineState, { useWholeDay,
      comparison: { and: true, operators: ['greaterThan', 'lessThan'], values } })
    importNativeSlicerControls(book, input)
    assert.equal(book.slicerCaches.some(item => item.type === 'timeline'), false)
  }
})

test('precise timeline edges retain both operators under swapping, including serial zero and negative instants', () => {
  for (const outside of [true, false]) for (const swapped of [true, false]) for (const lo of [true, false]) for (const hi of [true, false]) {
    for (const [first, last] of [[59.5,60.75], [-2,-1], [0,2]]) {
      const { book, input } = fixture()
      const terms = [[(outside ? 'lessThan' : 'greaterThan') + (lo ? 'OrEqual' : ''), first],
        [(outside ? 'greaterThan' : 'lessThan') + (hi ? 'OrEqual' : ''), last]]
      if (swapped) terms.reverse()
      input.caches[2].timelineState = { filterType: outside ? 'dateNotBetween' : 'dateBetween', useWholeDay: false,
        comparison: { and: !outside, operators: terms.map(term => term[0]), values: terms.map(term => term[1]) } }
      importNativeSlicerControls(book, input)
      const model = book.slicerCaches.find(item => item.type === 'timeline')
      const match = model.timelineDateCondition ? compileTimelineSerialCondition(model.timelineDateCondition)
        : compileTimelineSerialRange(model.timelineDateRange)
      for (const serial of [first - .25, first, first === 0 ? Number.MIN_VALUE : first + 1e-13, (first + last) / 2, last - 1e-13, last, last + .25]) {
        const expected = outside ? (lo ? serial <= first : serial < first) || (hi ? serial >= last : serial > last)
          : (lo ? serial >= first : serial > first) && (hi ? serial <= last : serial < last)
        assert.equal(match(serial), expected, JSON.stringify({ terms, serial, outside }))
      }
    }
  }
})

test('native timeline selection retains the fraction below a millisecond when the predicate is absent', () => {
  const { book, input } = fixture()
  book.date1904 = true
  input.caches[2].timelineState = { filterType: 'dateBetween', useWholeDay: false,
    selection: { start: '1904-01-01T00:00:00.000125', end: '1904-01-01T00:00:00.000250' } }
  importNativeSlicerControls(book, input)
  const model = book.slicerCaches.find(cache => cache.type === 'timeline')
  assert.deepEqual(model.timelineDateCondition, { operator: 'between', expected: [.000125 / 86400, .000250 / 86400], useWholeDay: false })
})

test('missing timeline cache keeps only its surviving relationship, view and drawing while other controls stay bound', () => {
  const { book, input } = fixture()
  const absent = input.caches.pop().partPath
  input.views.forEach((view, index) => { view.partPath = `views/${index}.xml` })
  input.drawings.forEach(item => { item.xml = '<anchor/>' })
  input.parts = [...input.views, ...input.caches].map(({ partPath: path }, i) => ({ path, owner: i < 3 ? 'sheet' : 'book', xml: '<part/>' }))
  const xml = `<Relationship Id="rId9" Target="${absent}" Type="timelineCache"/>`
  input.parts.push({ owner: 'book', path: '_rels/book.rels', missingTarget: absent, relationshipId: 'rId9', relationshipType: 'timelineCache', xml })
  input.extensions = ['book', 'sheet', 'other'].map(owner => ({ owner, xml: '<ext/>' }))
  importNativeSlicerControls(book, input)
  assert.deepEqual(book.slicers.map(item => item.name), ['Regions', 'At Table'])
  assert.deepEqual(book.metadata.nativeSlicerUnbound, { parts: [2,5], drawings: [2], extensions: [0,1], styles: [] })
  assert.equal(book.metadata.nativeSlicers.parts[5].xml, xml)
  assert.ok(book.metadata.nativeSlicerDiagnostics.some(message => message.includes(absent)))
})

test('detached timeline parts and unnamed anchors stay separate from live slicers', () => {
  const { book, input } = fixture()
  input.views.pop()
  input.views.forEach((view, index) => { view.partPath = `views/${index}.xml` })
  input.drawings[2].name = ''
  input.drawings.forEach(item => { item.xml = '<anchor/>' })
  input.parts = [...input.views, ...input.caches].map(({ partPath: path }, i) => ({ path, owner: i < 2 ? 'sheet' : 'book', xml: '<part/>' }))
  input.parts.push({ owner: 'sheet', path: 'xl/timelines/timeline1.xml', detached: true, relationshipId: 'rId3',
    relationshipType: 'timeline', xml: '<timelines/>' })
  input.extensions = ['book', 'sheet'].map(owner => ({ owner, xml: '<ext/>' }))
  importNativeSlicerControls(book, input)
  assert.deepEqual(book.slicers.map(item => item.name), ['Regions', 'At Table'])
  assert.deepEqual(book.metadata.nativeSlicerUnbound, { parts: [4,5], drawings: [2], extensions: [0,1], styles: [] })
  assert.ok(book.metadata.nativeSlicerDiagnostics.some(message => message.includes('xl/timelines/timeline1.xml')))
})


test('native timeline custom predicates resolve mixed serial and ISO operands in workbook time before the display selection', () => {
  for (const [date1904, initial, limit, serial] of [
    [false, '1900-02-29T12:00:00', 61.25, 60.5],
    [true, '1904-01-02T00:00:00+06:00', 2.25, .75],
    [true, '1904-01-01T00:00:00.000125Z', 1, .000125 / 86400],
  ]) {
    const { book, input } = fixture()
    book.date1904 = date1904
    const state = input.caches[2].timelineState
    Object.assign(state, { useWholeDay: false, comparison: {
      and: true, operators: ['lessThan', 'greaterThanOrEqual'], values: [limit, initial] } })
    const preserved = structuredClone(state)
    importNativeSlicerControls(book, input)
    const cache = book.slicerCaches.find(cache => cache.type === 'timeline')
    assert.deepEqual(cache.timelineDateRange, { startDate: serial, endDate: limit, useWholeDay: false })
    assert.deepEqual(state, preserved)
  }
})

test('unreadable timeline clock operands stay unbound even when the calendar selection is valid', () => {
  for (const invalid of ['01/01/2026', '2026-02-29', '2026-01-01T24:00:01', '1900-02-29T12:00:00+01:00', '60.25', null]) {
    const { book, input } = fixture()
    input.caches[2].timelineState.comparison = {
      and: true, operators: ['greaterThanOrEqual', 'lessThan'], values: [invalid, 50000] }
    importNativeSlicerControls(book, input)
    assert.equal(book.slicerCaches.some(cache => cache.type === 'timeline'), false)
    assert.deepEqual(book.metadata.nativeSlicers, input)
  }
})


test('whole-day native bounds recover an explicit report author mode without widening the filter', () => {
  for (const mode of ['range', 'condition', 'ordinary', 'conflict', 'different']) {
    const { book, input, pivot } = fixture()
    const field = pivot.fields.find(item => item.sourceColumn === 1 && item.area !== 'value')
    const expected = [46023.25, 46054.75]
    const condition = { operator: 'between', useWholeDay: true, expected: [...expected] }
    const range = { startDate: 46023.25, endDate: 46054.75, useWholeDay: true }
    if (mode === 'range') field.timelineDateRange = range
    else if (mode !== 'ordinary') field.timelineDateCondition = condition
    if (mode === 'ordinary' || mode === 'conflict') field.dateFilter = { operator: 'dateBetween', expected: [...expected], useWholeDay: mode !== 'conflict' }
    if (mode === 'different') condition.expected[1]++
    input.caches[2].timelineState.comparison = { and: true, operators: ['lessThanOrEqual', 'greaterThanOrEqual'], values: [46054, 46023] }
    importNativeSlicerControls(book, input)
    const cache = book.slicerCaches.find(item => item.type === 'timeline')
    if (mode === 'condition') {
      assert.deepEqual(cache.timelineDateCondition, condition); assert.equal(cache.timelineDateRange, undefined)
      condition.expected[0]++
      assert.deepEqual(cache.timelineDateCondition.expected, expected)
    } else {
      assert.equal(cache.timelineDateCondition, undefined)
      assert.deepEqual(cache.timelineDateRange, mode === 'range' ? range : { startDate: 46023, endDate: 46055, useWholeDay: true })
    }
  }
})
