// Shared command/export/import contracts use the production Facade and shape serializers.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { cloneModel } from '../src/domain/serialization.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { applyImportedSheetShapes, applyImportedNativeDrawingAnchors } from '../src/parser/workbookShapes.ts'
import { workbookWithOfficeShapeGeometry } from '../src/features/sheet-drawings/sheet-shape-office-export.ts'
import { workbookWithPublicSheetImages, SHEET_DRAWING_PLUGIN } from '../src/features/sheet-images/sheet-image-public.ts'
import { SHEET_SHAPE_PLUGIN } from '../src/features/sheet-shapes/sheet-shape-public.ts'
import { workbookFromInput } from '../src/api/model-utils.ts'
import { SHEET_SHAPE_COMMANDS } from '../src/api/sheet-shape-commands.ts'
import { setSheetDrawingSelection } from '../src/api/sheet-drawing-selection.ts'
import { freehandStrokeGeometry, FREEHAND_GEOMETRY_GUIDE, isFreehandGeometry } from '../src/features/drawing-groups/freehand-stroke.ts'
import { SHEET_DRAWING_GROUP_COMMAND_IDS } from '../src/features/drawing-groups/drawing-group-commands.ts'

function fixture() {
  const workbook = createBlankWorkbook(); workbook.id = 'shape-io'; const sheet = workbook.sheets[0]
  sheet.shapes = [{ id: 'shape', sheetId: sheet.id, name: 'Frame', geometry: { width: 120, height: 80, matrix: { a: 1, b: 0, c: 0, d: 1, e: 32, f: 48 } },
    source: { kind: 'preset', preset: 'roundRect', adjustments: { adj: 12500 } },
    shapeData: { version: 1, fill: { kind: 'solid', color: '#00AAFF' }, text: { text: '中文😀', fontSize: 16 } } }]
  return { workbook, sheet }
}
function studioFixture(t) {
  const { workbook } = fixture(), studio = new OfficeStudio({ workbook, currentUserId: 'editor' }), api = FOffice.newAPI(studio)
  api.setActiveKind('workbook'); t.onTestFinished(() => studio.dispose())
  return { studio, api, workbook: api.getActiveWorkbook(), current: () => studio.getWorkbookModel(workbook.id) }
}
test('native package worksheet IDs are rebound to the new canonical document ID', () => {
  const { sheet } = fixture(), source = cloneModel(sheet.shapes); source[0].sheetId = 'office-sheet-72'
  applyImportedSheetShapes(sheet, source); assert.equal(sheet.shapes[0].sheetId, sheet.id); assert.equal(source[0].sheetId, 'office-sheet-72')
})
test('freehand uses editable vector geometry, normal shape history, and a retained native ink marker', t => {
  const { studio, workbook, current } = studioFixture(t), sheetId = current().sheets[0].id
  const stroke = freehandStrokeGeometry([{ x: 120.25, y: 60.5 }, { x: 150.75, y: 85.25 }], {
    tool: 'highlighter', color: '#22c55e', width: 8,
  })
  assert.equal(isFreehandGeometry(stroke.source), true)
  assert.equal(stroke.shapeData.stroke.fill.opacity, 0.38)
  assert.equal(stroke.source.geometry.paths[0].commands[1].kind, 'line')
  assert.equal(studio.executeCommandSync(SHEET_SHAPE_COMMANDS.insert, {
    unitId: workbook.id, sheetId, create: { ...stroke, id: 'ink', name: 'Highlight' },
  }), true)
  const native = workbookWithOfficeShapeGeometry(current()).sheets[0].shapes.find(shape => shape.id === 'ink')
  assert.ok(native.officeShapeGeometry.guides.some(guide => guide.name === FREEHAND_GEOMETRY_GUIDE.name))
  assert.equal(studio.executeCommandSync(SHEET_DRAWING_GROUP_COMMAND_IDS.remove, {
    unitId: workbook.id, sheetId, selection: [{ kind: 'shape', id: 'ink' }],
  }), true)
  assert.deepEqual(current().sheets[0].shapes.map(shape => shape.id), ['shape'])
  assert.equal(workbook.undo(), workbook)
  assert.equal(isFreehandGeometry(current().sheets[0].shapes.find(shape => shape.id === 'ink').source), true)
})
test('native shape accessors are rejected before source identity is read', () => {
  const { sheet } = fixture(); let reads = 0
  const source = [Object.defineProperty({}, 'sheetId', { enumerable: true, get() { reads++; return sheet.id } })]
  assert.throws(() => applyImportedSheetShapes(sheet, source)); assert.equal(reads, 0)
})
test('SVG export evaluates in a detached DTO and does not change the source or persisted snapshots', () => {
  const { workbook, sheet } = fixture(); sheet.shapes[0].source = { kind: 'path', path: 'M0 0 C10 0 50 80 120 80Z', viewBox: { left: 0, top: 0, width: 120, height: 80 } }
  const before = cloneModel(workbook), exported = workbookWithOfficeShapeGeometry(workbook)
  assert.ok(exported.sheets[0].shapes[0].officeShapeGeometry.paths[0].commands.some(command => command.kind === 'cubic'))
  assert.deepEqual(workbook, before); assert.equal(workbookWithPublicSheetImages(workbook).sheets[sheet.id].shapes[0].officeShapeGeometry, undefined)
})
test('shear produces a real transformed native path and an explicit text limitation', () => {
  const { workbook, sheet } = fixture(); sheet.shapes[0].geometry.matrix.c = .5
  const shape = workbookWithOfficeShapeGeometry(workbook).sheets[0].shapes[0]
  assert.equal(shape.officeShapeTransform.matrix.c, 0); assert.ok(shape.officeShapeGeometry.paths[0].commands.length)
  assert.ok(shape.officeShapeUnmapped.includes('SHEET_SHAPE_NATIVE_TEXT_AFFINE_UNMAPPED')); assert.equal(shape.geometry.matrix.c, .5)
})
test('public shape content and its drawing frame use the fixed separate resources', () => {
  const { workbook, sheet } = fixture(), snapshot = workbookWithPublicSheetImages(workbook)
  const shapes = JSON.parse(snapshot.resources.find(resource => resource.name === SHEET_SHAPE_PLUGIN).data)[sheet.id]
  const drawings = JSON.parse(snapshot.resources.find(resource => resource.name === SHEET_DRAWING_PLUGIN).data)[sheet.id]
  assert.equal(shapes[0].id, 'shape'); assert.equal(shapes[0].geometry, undefined); assert.equal(drawings.data.shape.drawingType, 1)
  const reopened = workbookFromInput(snapshot); assert.deepEqual(reopened.sheets[0].shapes, workbook.sheets[0].shapes)
})
test('retained native group anchors stay separate from canonical editable shape ownership', () => {
  const { sheet } = fixture(), value = [{ version: 1, anchorXml: '<xdr:absoluteAnchor/>', resources: [], nativeIdToShapeId: {} }]
  applyImportedNativeDrawingAnchors(sheet, value); assert.equal(sheet.shapes.length, 1); assert.deepEqual(sheet.metadata.nativeDrawingAnchors, value)
  value[0].anchorXml = 'changed'; assert.equal(sheet.metadata.nativeDrawingAnchors[0].anchorXml, '<xdr:absoluteAnchor/>')
})
test('Before cannot change shape rotation, reopen the same workbook or redirect object selection', t => {
  for (const mutate of [({ params }) => { params.rotation = 90 }, (_, state) => { state.api.disposeUnit(state.workbook.id); state.api.createWorkbook(fixture().workbook) }, (_, state) => { setSheetDrawingSelection(state.studio, state.workbook.id, state.current().sheets[0].id, []) }]) {
    const state = studioFixture(t), sheet = state.current().sheets[0]
    setSheetDrawingSelection(state.studio, state.workbook.id, sheet.id, [{ kind: 'shape', id: 'shape' }])
    state.api.addEvent(state.api.Event.BeforeCommandExecute, event => { if (event.id === SHEET_SHAPE_COMMANDS.rotate) mutate(event, state) })
    assert.throws(() => state.studio.executeCommandSync(SHEET_SHAPE_COMMANDS.rotate, { unitId: state.workbook.id, subUnitId: sheet.id, rotation: 30 }), /已改变/)
    assert.equal(state.current().sheets[0].shapes[0].geometry.matrix.a, 1)
  }
})
test('nested shape command accessors are refused before Before listeners execute', t => {
  const state = studioFixture(t); let reads = 0, before = 0
  const patch = Object.defineProperty({}, 'name', { enumerable: true, get() { reads++; return 'unsafe' } })
  state.api.addEvent(state.api.Event.BeforeCommandExecute, () => before++)
  assert.throws(() => state.studio.executeCommandSync(SHEET_SHAPE_COMMANDS.update, { unitId: state.workbook.id, shapeId: 'shape', patch }))
  assert.equal(reads, 0); assert.equal(before, 0)
})
test('SmartArt export adds actual detached presentation objects without another author owner', () => {
  const { workbook, sheet } = fixture(), parent = sheet.shapes[0]
  parent.shapeData = { version: 1, smartArt: { version: 1, viewport: { width: 120, height: 80 }, layout: { id: 'single-node', category: 'process' }, direction: 'ltr', rootNodeIds: ['a'],
    nodes: { a: { id: 'a', role: 'node', childIds: [], text: { text: 'Actual node' } } }, presentationOrder: ['pa'],
    presentationShapes: { pa: { id: 'pa', role: 'node', dataNodeIds: ['a'], source: { preset: 'roundRect' }, geometry: { left: 0, top: 0, width: 120, height: 80 }, data: { version: 1, text: { text: 'Actual node' } } } } } }
  const before = cloneModel(workbook), exported = workbookWithOfficeShapeGeometry(workbook).sheets[0].shapes[0]
  assert.equal(exported.officeSmartArtShapes[0].shapeData.text.text, 'Actual node'); assert.equal(exported.officeSmartArtShapes[0].geometry.matrix.e, 32)
  assert.deepEqual(workbook, before); assert.equal(workbook.sheets[0].shapes.length, 1); assert.equal(workbook.sheets[0].shapes[0].officeSmartArtShapes, undefined)
})
