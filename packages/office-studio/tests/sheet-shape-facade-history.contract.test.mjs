// Deferred shared-host and actual worksheet command/history contracts.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { FShape, FConnectorShape } from '../src/api/shapes.ts'
import { getWorksheetShape } from '../src/api/sheet-shapes.ts'
import { createSheetRangeProtectionRule } from '../src/features/sheet-protection/range-protection.ts'
import { SHEET_SHAPE_COMMANDS } from '../src/api/sheet-shape-commands.ts'
import { SHEET_DRAWING_GROUP_COMMAND_IDS } from '../src/features/drawing-groups/index.ts'
import { bindSheetDrawingSelection } from '../src/api/sheet-drawing-selection.ts'
import { normalizeShapeRenderInput } from '../src/features/sheet-shapes/sheet-shape-model.ts'
import { sheetShapeDocumentPlainText } from '../src/features/sheet-shapes/sheet-shape-text-edit.ts'
import { json, sheetShapeWorkbook, shapeRef } from './fixtures/sheet-shape-model-fixture.mjs'

const near = (actual, expected) => assert.ok(Math.abs(actual - expected) < 1e-6, `${actual} != ${expected}`)
function hostFixture() {
  const shapes = new Map(sheetShapeWorkbook().sheets[0].shapes.map(shape => [shape.id, normalizeShapeRenderInput(shape)])), writes = []
  const host = { hostType: 1, unitId: 'document-host', subUnitId: 'document-host', userId: () => 'editor',
    read: id => shapes.has(id) ? json(shapes.get(id)) : null, list: () => [...shapes.values()].map(json),
    patch(id, patch) { writes.push(json(patch)); const next = { ...shapes.get(id), ...patch }; delete next.clear; for (const key of patch.clear ?? []) delete next[key]; shapes.set(id, normalizeShapeRenderInput(next)); return true },
    remove: id => shapes.delete(id), arrange: () => true, convertSmartArt: () => false,
    handle: id => shapes.has(id) ? id === 'connector' ? new FConnectorShape(host, id) : new FShape(host, id) : null,
  }
  return { host, shapes, writes, shape: host.handle('first'), connector: host.handle('connector') }
}
function studioFixture(t, model = sheetShapeWorkbook()) {
  const studio = new OfficeStudio({ workbook: model, currentUserId: 'editor' }), api = FOffice.newAPI(studio), workbook = api.getActiveWorkbook()
  api.setActiveKind('workbook')
  let selection = { sheetId: 'data', refs: [shapeRef('first')] }
  const binding = bindSheetDrawingSelection(studio, model.id, () => selection, next => { selection = json(next) })
  t.onTestFinished(() => { binding.dispose(); studio.dispose() })
  return { studio, api, workbook, model: () => studio.getWorkbookModel(model.id), count: () => studio.editor.history.units[model.id]?.undo.length ?? 0,
    shape: id => getWorksheetShape(studio, model.id, 'data', id), selection: () => selection }
}

test('one shared host supports document identities without inventing a worksheet owner', () => {
  const f = hostFixture(); assert.equal(f.shape.getHostType(), 1); assert.equal(f.shape.unitId, 'document-host')
  f.shape.setSolidFill('#ABCDEF'); assert.equal(f.shapes.get('first').shapeData.fill.color, '#ABCDEF')
  assert.equal(f.shapes.get('first').sheetId, undefined); assert.equal(f.writes.length, 1)
})

test('update applies position, rotation and both flips through exactly one host patch', () => {
  const f = hostFixture(); f.shape.update({ transform: { left: 280, top: 260, width: 240, height: 130, rotation: 35, flipX: true, flipY: true }, name: 'Updated' })
  const transform = f.shape.getTransform(); near(transform.left, 280); near(transform.top, 260); near(transform.width, 240); near(transform.height, 130); near(transform.rotation, 35)
  assert.equal(transform.flipX, true); assert.equal(transform.flipY, true); assert.equal(f.writes.length, 1); assert.equal(f.shape.getName(), 'Updated')
})

test('connector endpoint reads, free setters and route interior points obey host-world coordinates', () => {
  const f = hostFixture(), endpoint = f.connector.getStartEndpoint()
  assert.deepEqual(endpoint.binding, { shapeId: 'first', cxnIndex: 0 }); assert.ok(endpoint.point.x >= 80)
  f.connector.setStartPoint({ x: 350, y: 440 }); assert.equal(f.connector.getStartEndpoint().binding, null)
  near(f.connector.getStartEndpoint().point.x, 350); near(f.connector.getStartEndpoint().point.y, 440)
  f.connector.setRoutePoints([{ x: 360, y: 470 }, { x: 400, y: 470 }])
  assert.deepEqual(f.connector.getRoutePoints(), [{ x: 360, y: 470 }, { x: 400, y: 470 }])
  assert.deepEqual(f.connector.getEndEndpoint().binding, { shapeId: 'second', cxnIndex: 2 })
})

test('unbinding a transformed target preserves visual coordinates and fixed arrow enums', () => {
  const f = hostFixture(), before = f.connector.getEndEndpoint().point
  f.connector.unbindEnd(); assert.deepEqual(f.connector.getEndEndpoint(), { point: before, binding: null })
  assert.deepEqual(f.connector.getEndArrow(), { type: 1, size: 3 }); f.connector.setStartArrow(3, 1)
  assert.deepEqual(f.connector.getStartArrow(), { type: 3, size: 1 })
})

test('ITextStyle mutates actual rich runs, keeps linked text and preserves unknown public style', () => {
  const f = hostFixture(); f.shapes.get('first').shapeData.text = { text: '甲乙', runs: [{ text: '甲', hyperlink: 'https://example.test/a' }, { text: '乙', italic: true }] }
  f.shape.getText().setTextStyle({ ff: 'Aptos', fs: 18, bl: 1, cl: { rgb: '#123456' }, customAuthoredStyle: { retain: true } })
  const text = f.shapes.get('first').shapeData.text
  assert.equal(sheetShapeDocumentPlainText(text.document), '甲乙'); assert.equal(text.document.blocks[0].runs[0].href, 'https://example.test/a')
  for (const run of text.document.blocks[0].runs) { assert.equal(run.bold, true); assert.equal(run.fontFamily, 'Aptos'); assert.equal(run.fontSize, 18); assert.equal(run.color, '#123456'); assert.equal(run.metadata.univerTextStyle.customAuthoredStyle.retain, true) }
  assert.equal(f.writes.length, 1)
})

test('public text-box enums map to the same author fields and preserve omitted padding sides', () => {
  const f = hostFixture(); f.shape.getText().setTextBoxOptions({ textDirection: 'vert270', autoFitType: 'normAutoFit', textWrap: 'none', padding: { left: 12 } })
  assert.deepEqual(f.shape.getText().getTextBoxOptions(), { textDirection: 'vert270', autoFitType: 'normAutoFit', textWrap: 'none', padding: { left: 12, top: 4, right: 4, bottom: 4 } })
})

test('removed live handles return absent snapshots and never retain detached stale owners', () => {
  const f = hostFixture(); f.shape.remove(); assert.equal(f.shape.getSnapshot(), null); assert.equal(f.shape.getTransform(), null); assert.equal(f.shape.getShapeData(), null)
})

test('worksheet transform/update is one undoable edit and public placement keeps fixed discriminators', t => {
  const f = studioFixture(t), shape = f.shape('first'), before = json(f.model()), count = f.count()
  shape.update({ transform: { left: 270, top: 180, rotation: 30, flipY: true }, description: 'Actual alternative text' })
  assert.equal(f.count(), count + 1); assert.equal(shape.getDescription(), 'Actual alternative text')
  const after = json(f.model()); f.workbook.undo(); assert.deepEqual(json(f.model()), before); f.workbook.redo(); assert.deepEqual(json(f.model()), after)
  assert.equal(shape.setPlacement({ kind: '0', bounds: { left: 320, top: 240, width: 180, height: 100 } }), true)
  assert.equal(shape.getPlacement().kind, '0'); assert.ok(shape.getPlacement().from.row > 0)
})

test('deleting a target detaches surviving connectors in the same transaction and undo restores bindings', t => {
  const f = studioFixture(t), connector = f.shape('connector'), endpoint = connector.getStartEndpoint().point, before = json(f.model()), count = f.count()
  assert.equal(f.shape('first').remove(), true); assert.equal(f.count(), count + 1)
  assert.equal(f.model().sheets[0].shapes.some(shape => shape.id === 'first'), false)
  assert.deepEqual(connector.getStartEndpoint(), { point: endpoint, binding: null })
  const after = json(f.model()); f.workbook.undo(); assert.deepEqual(json(f.model()), before); f.workbook.redo(); assert.deepEqual(json(f.model()), after)
})

test('an incoming connector route outside its saved frame cannot bypass a protected range', t => {
  const model = sheetShapeWorkbook(), sheet = model.sheets[0]
  sheet.shapes[2].shapeData.connector.route = [{ x: 1700, y: 700 }]
  sheet.rangeProtectionRules = [createSheetRangeProtectionRule({ id: 'route-protected', permissionId: 'route-protected', editState: 'onlyMe', viewState: 'othersCanView' }, [{ startRow: 20, endRow: 50, startCol: 18, endCol: 30 }], 'peer')]
  const f = studioFixture(t, model), before = json(f.model()), count = f.count()
  assert.throws(() => f.shape('first').setAbsolutePosition(90, 90), /权限|保护/)
  assert.deepEqual(json(f.model()), before); assert.equal(f.count(), count)
})

test('shared drawing removal also checks the connector route before committing', t => {
  const model = sheetShapeWorkbook(), sheet = model.sheets[0]
  sheet.shapes[2].shapeData.connector.route = [{ x: 1700, y: 700 }]
  sheet.rangeProtectionRules = [createSheetRangeProtectionRule({ id: 'route-protected', permissionId: 'route-protected', editState: 'onlyMe', viewState: 'othersCanView' }, [{ startRow: 20, endRow: 50, startCol: 18, endCol: 30 }], 'peer')]
  const f = studioFixture(t, model), before = json(f.model()), count = f.count()
  assert.throws(() => f.studio.executeCommandSync(SHEET_DRAWING_GROUP_COMMAND_IDS.remove, { unitId: model.id, sheetId: 'data', selection: [shapeRef('first')] }), /权限|保护/)
  assert.deepEqual(json(f.model()), before); assert.equal(f.count(), count)
})

test('stale revision and input getter failures leave model and history intact', t => {
  const f = studioFixture(t), before = json(f.model()), count = f.count(); let reads = 0
  assert.throws(() => f.studio.executeCommandSync(SHEET_SHAPE_COMMANDS.update, { unitId: 'shape-contract', sheetId: 'data', shapeId: 'first', expectedRevision: 100, patch: { name: 'Stale' } }))
  assert.throws(() => f.shape('first').update(Object.defineProperty({}, 'transform', { enumerable: true, get() { reads++; return { rotation: 5 } } })))
  assert.equal(reads, 0); assert.deepEqual(json(f.model()), before); assert.equal(f.count(), count)
})
