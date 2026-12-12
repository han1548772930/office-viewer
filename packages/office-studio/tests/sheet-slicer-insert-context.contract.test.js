import assert from 'node:assert/strict'
import { test } from 'vitest'
import { connectionFixtureIds as ids, slicerConnectionsWorkbook } from './fixtures/slicer-connections-fixture.js'
import { slicerDialogPlacement, resolveExplicitSlicerSource, slicerResolvedTarget, resolveSheetSlicerInsertSource, sameSheetSlicerInsertSource } from '../src/features/sheet-workbench/sheet-slicer-insert-context.ts'
import { readSlicerPanelSourceFields } from '../src/features/slicer/slicer-panel-state.ts'
import { createSheetSlicerFromInfo } from '../src/features/slicer/slicer-public-control.ts'
import { resolveSheetSlicerSource } from '../src/features/slicer/slicer-public-info.ts'
import { setSlicerItems } from '../src/features/slicer/slicer-engine.ts'

function at(row, column) { return { startRow: row, endRow: row, startCol: column, endCol: column } }
const source = (model, ranges, drawings = []) => resolveSheetSlicerInsertSource(model, ids.host, ranges, drawings, 'local-user')

test('pivot insertion follows the single range start while table insertion requires full containment', () => {
  const model = slicerConnectionsWorkbook(), pivot = model.pivotTables.find(item => item.id === ids.primary), before = JSON.stringify(model)
  const { startRow, startCol, endRow, endCol } = pivot.outputRange
  assert.deepEqual(source(model, [{ startRow, startCol, endRow: endRow + 3, endCol: endCol + 3 }]),
    { kind: 'pivot', id: ids.primary, sheetId: ids.host })
  assert.deepEqual(source(model, [at(1, 8)]), { kind: 'table', id: 'connection-table', sheetId: ids.host })
  assert.equal(source(model, [{ startRow: 1, endRow: 10, startCol: 8, endCol: 10 }]), undefined)
  assert.equal(JSON.stringify(model), before)
})

test('missing, multiple and invalid cell selections do not resolve a source from another report', () => {
  const model = slicerConnectionsWorkbook()
  for (const ranges of [[], [at(0, 0)], [at(1, 8), at(2, 8)], [at(-1, 0)], [at(1000, 0)], [at(1.5, 8)]]) {
    assert.equal(source(model, ranges), undefined)
  }
})

test('a uniquely focused linked or owned pivot chart takes priority over unrelated cell selections', () => {
  const model = slicerConnectionsWorkbook()
  assert.deepEqual(source(model, [at(1, 8)], [{ kind: 'chart', id: ids.linked }]),
    { kind: 'pivot', id: ids.primary, sheetId: ids.host })
  assert.deepEqual(source(model, [at(1, 8)], [{ kind: 'chart', id: ids.owned }]),
    { kind: 'ownedPivotChart', id: ids.owned, sheetId: ids.host })
})

test('mixed drawings, ordinary charts and stale chart identities never fall through to an underlying table', () => {
  const model = slicerConnectionsWorkbook()
  model.charts.push({ ...structuredClone(model.charts[0]), id: 'ordinary', ownedPivot: undefined, pivotTableId: undefined })
  for (const drawings of [[{ kind: 'shape', id: 'missing' }], [{ kind: 'chart', id: 'missing' }],
    [{ kind: 'chart', id: 'ordinary' }], [{ kind: 'chart', id: ids.owned }, { kind: 'chart', id: ids.linked }]]) {
    assert.equal(source(model, [at(1, 8)], drawings), undefined)
  }
})

test('hidden source data revokes pivot insertion before fields are disclosed', () => {
  const model = slicerConnectionsWorkbook(), pivot = model.pivotTables.find(item => item.id === ids.primary)
  model.sheets.find(sheet => sheet.id === ids.source).worksheetProtection = {
    id: 'source-view', permissionId: 'source-view', unitType: 'worksheet', ownerUserId: 'owner',
    allowedUserIds: [], editState: 'onlyMe', viewState: 'noOneElseCanView',
  }
  assert.equal(source(model, [at(pivot.anchor.row, pivot.anchor.col)]), undefined)
  assert.equal(source(model, [at(1, 8)], [{ kind: 'chart', id: ids.owned }]), undefined)
})

test('raw pivot source fields remain available without row, column or filter placements', () => {
  const model = slicerConnectionsWorkbook(), pivot = model.pivotTables.find(item => item.id === ids.primary)
  pivot.fields = pivot.fields.filter(field => field.sourceColumn === 0)
  const fields = readSlicerPanelSourceFields(model, { kind: 'pivot', id: ids.primary, sheetId: ids.host })
  assert.deepEqual(fields.map(({ id, available }) => [id, available]), [['0', true], ['1', true], ['2', true]])
  assert.ok(fields.find(field => field.id === '1').controls.includes('timeline'))
  assert.deepEqual(fields.find(field => field.id === '2').controls, ['slicer'])
  const table = readSlicerPanelSourceFields(model, { kind: 'table', id: 'connection-table', sheetId: ids.host })
  assert.ok(table.every(field => field.available && field.controls.length === 1 && field.controls[0] === 'slicer'))
})

test('a normal value source creates a working slicer through the existing public candidate chain', () => {
  const model = slicerConnectionsWorkbook(), pivot = model.pivotTables.find(item => item.id === ids.primary)
  const measures = structuredClone(pivot.fields.filter(field => field.area === 'value'))
  const dataSource = resolveSheetSlicerSource(model, '2', { unitId: model.id, subUnitId: ids.host, pivotTableId: ids.primary })
  const view = createSheetSlicerFromInfo(model, ids.host, 'amount-source-control', 'slicer', { dataSource, settings: {} })
  assert.equal(view.sourceFieldId, '2')
  assert.deepEqual(pivot.fields.filter(field => field.area === 'value'), measures)
  setSlicerItems(model, view, ['10'])
  assert.deepEqual(view.selectedItems, ['10'])
  const output = model.sheets.find(sheet => sheet.id === ids.host)
  const values = pivot.generatedCellKeys.map(key => output.cells[key]?.value).filter(value => typeof value === 'number')
  assert.ok(values.length > 0 && values.every(value => value === 10))
})

test('source identity distinguishes report kinds and sheets and retains missing-source rejection', () => {
  const first = { kind: 'pivot', id: 'same', sheetId: 'one' }
  assert.equal(sameSheetSlicerInsertSource(first, { ...first }), true)
  assert.equal(sameSheetSlicerInsertSource(first, { ...first, kind: 'ownedPivotChart' }), false)
  assert.equal(sameSheetSlicerInsertSource(first, { ...first, sheetId: 'two' }), false)
  assert.equal(sameSheetSlicerInsertSource(first, undefined), false)
  assert.equal(sameSheetSlicerInsertSource(undefined, undefined), true)
})

test('explicit targets resolve to readable source identities and normalize linked chart selections', () => {
  const model = slicerConnectionsWorkbook(), host = { unitId: model.id, subUnitId: ids.host }
  const table = { ...host, kind: 'table', tableId: 'connection-table' }
  const pivot = { ...host, kind: 'pivotTable', pivotTableId: ids.primary }
  const chart = { ...host, kind: 'pivotChart', pivotChartId: ids.owned }
  const linked = { ...chart, pivotChartId: ids.linked }
  const resolve = target => resolveExplicitSlicerSource(model, target, 'local-user')
  for (const [target, normalized] of [[table, table], [pivot, pivot], [linked, pivot], [chart, { ...chart, kind: 'ownedPivotChart' }]]) {
    assert.deepEqual(slicerResolvedTarget(model.id, resolve(target)), normalized)
    assert.equal(resolve({ ...target, unitId: 'stale' }), undefined)
    assert.equal(resolve({ ...target, subUnitId: ids.other }), undefined)
  }
  model.sheets.find(sheet => sheet.id === ids.source).worksheetProtection = {
    id: 'hidden', permissionId: 'hidden', unitType: 'worksheet', ownerUserId: 'owner',
    allowedUserIds: [], editState: 'onlyMe', viewState: 'noOneElseCanView',
  }
  for (const target of [pivot, linked, chart]) assert.equal(resolve(target), undefined)
  assert.deepEqual(slicerResolvedTarget(model.id, resolve(table)), table)
})

test('dialog positions center the drawing in the unfrozen pane and fall back for unavailable views', () => {
  const geometry = { headerWidth: 50, headerHeight: 24, frozenWidth: 80, frozenHeight: 20, sheetOriginX: 40, sheetOriginY: 10 }
  const view = { width: 1250, height: 824, scrollLeft: 200, scrollTop: 100, zoom: 2 }
  assert.deepEqual(slicerDialogPlacement('slicer', view, geometry), { position: { x: 370, y: 130 }, size: { width: 220, height: 280 } })
  assert.deepEqual(slicerDialogPlacement('timeline', view, geometry), { position: { x: 270, y: 200 }, size: { width: 420, height: 140 } })
  assert.deepEqual(slicerDialogPlacement('timeline', { ...view, width: 220, scrollLeft: 0 }, geometry).position, { x: 0, y: 200 })
  for (const invalid of [undefined, { ...view, zoom: 0 }, { ...view, height: 60 }, { ...view, scrollTop: NaN }]) {
    assert.deepEqual(slicerDialogPlacement('slicer', invalid, geometry).position, { x: 200, y: 200 })
  }
})
