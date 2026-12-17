// Deferred model contracts. No shape implementation, test runner or Canvas has been executed.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { drawingAffinePoint, drawingAffineFrame } from '../src/domain/drawing-affine.ts'
import { shapeAffineTransform, shapeWithAffineTransform } from '../src/features/sheet-shapes/shape-affine-transform.ts'
import { shapeAdjustmentHandles, shapeWithAdjustmentValues } from '../src/features/sheet-shapes/shape-adjustments.ts'
import { sheetShapeGeometry, evaluateSheetShapeGuide } from '../src/features/sheet-shapes/sheet-shape-geometry.ts'
import { parseSheetShapeSvgPath } from '../src/features/sheet-shapes/sheet-shape-svg.ts'
import { prepareSheetShapeNativeGeometry } from '../src/features/sheet-shapes/sheet-shape-native.ts'
import { resolveSheetShapeConnection, resolveSheetShapeConnectorRoute, detachSheetShapeConnections } from '../src/features/sheet-shapes/sheet-shape-connectors.ts'
import { sheetClipboardObjectAxes } from '../src/features/sheet-workbench/sheet-clipboard-object-geometry.ts'
import { sheetShapeDrawingGeometry } from '../src/features/sheet-shapes/sheet-shape-placement.ts'
import { patchSheetShape } from '../src/features/sheet-shapes/sheet-shape-authoring.ts'
import { sheetShapeKeepRatio, sheetShapeRatioPatch } from '../src/features/sheet-drawings/sheet-drawing-panel.ts'
import { sheetShapePlacementFromPublic, sheetShapePlacementToPublic } from '../src/features/sheet-shapes/sheet-shape-public-placement.ts'
import { editSheetShapeText, formatSheetShapeText, patchSheetShapeText, sheetShapeDocumentPlainText } from '../src/features/sheet-shapes/sheet-shape-text-edit.ts'
import { json, sheetShapeWorkbook } from './fixtures/sheet-shape-model-fixture.js'
import { createSheetDrawingScene } from '../src/features/sheet-drawings/sheet-drawing-host.ts'
import { pickSheetDrawing } from '../src/features/sheet-drawings/sheet-drawing-viewport.ts'
import { SpreadsheetGeometry } from '../src/rendering/spreadsheet/layout.ts'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'

const near = (actual, expected) => assert.ok(Math.abs(actual - expected) < 1e-6, `${actual} != ${expected}`)
const pointNear = (actual, expected) => { near(actual.x, expected.x); near(actual.y, expected.y) }

test('a shape lock survives transforms and JSON reopen, keeping an explicit unlock distinct from the default', () => {
  const book = sheetShapeWorkbook(), sheet = book.sheets[0], axes = sheetClipboardObjectAxes(book, sheet)
  const original = { ...sheet.shapes[0], metadata: { source: 'import' } }
  assert.equal(sheetShapeKeepRatio(original), undefined)
  const locked = patchSheetShape(original, sheetShapeRatioPatch(original, true), axes)
  const moved = patchSheetShape(locked, { geometry: { ...locked.geometry, matrix: { ...locked.geometry.matrix, e: 91 } } }, axes)
  const reopened = json(moved)
  assert.equal(sheetShapeKeepRatio(reopened), true)
  assert.equal(reopened.metadata.source, 'import')
  assert.equal(sheetShapeKeepRatio(patchSheetShape(reopened, sheetShapeRatioPatch(reopened, false), axes)), false)
  assert.equal(sheetShapeKeepRatio(original), undefined)
})

test('resizing a rotated/sheared/reflected shape retains one local coordinate basis and source', () => {
  const shape = sheetShapeWorkbook().sheets[0].shapes[0]; shape.geometry.matrix = { a: 1, b: .3, c: .25, d: -1, e: 70, f: 90 }
  const before = json(shape), changed = shapeWithAffineTransform(shape, { left: 120, top: 240, width: 300, height: 180, rotation: 25, flipX: true, flipY: false })
  assert.equal(changed.geometry.width, shape.geometry.width); assert.equal(changed.geometry.height, shape.geometry.height)
  const transform = shapeAffineTransform(changed); near(transform.left, 120); near(transform.top, 240); near(transform.width, 300); near(transform.height, 180)
  assert.equal(transform.rotation, 25); assert.equal(transform.flipX, true); assert.equal(transform.flipY, false)
  assert.deepEqual(changed.source, before.source); assert.deepEqual(shape, before)
  const m = changed.geometry.matrix; assert.ok(Math.abs(m.a * m.c + m.b * m.d) > .01, 'authored shear remains')
})

test('transform orientation hints cease to apply after a different host changes the matrix', () => {
  const shape = shapeWithAffineTransform(sheetShapeWorkbook().sheets[0].shapes[0], { rotation: 0, flipX: true })
  assert.equal(shapeAffineTransform(shape).flipX, true)
  shape.geometry.matrix.a = 1; shape.geometry.matrix.b = 0; shape.geometry.matrix.c = 0; shape.geometry.matrix.d = 1
  assert.deepEqual({ rotation: shapeAffineTransform(shape).rotation, flipX: shapeAffineTransform(shape).flipX, flipY: shapeAffineTransform(shape).flipY }, { rotation: 0, flipX: false, flipY: false })
})

test('positive grid-axis scaling keeps the same authored reflection decomposition', () => {
  const shape = shapeWithAffineTransform(sheetShapeWorkbook().sheets[0].shapes[0], { rotation: 27, flipX: true, flipY: false }), m = shape.geometry.matrix
  m.a *= 2; m.b *= 2; m.c *= 3; m.d *= 3
  const transform = shapeAffineTransform(shape); assert.equal(transform.rotation, 27); assert.equal(transform.flipX, true); assert.equal(transform.flipY, false)
})

test('nested accessors and non-finite transform values are rejected before invocation', () => {
  const shape = sheetShapeWorkbook().sheets[0].shapes[0]; let reads = 0
  assert.throws(() => shapeWithAffineTransform(shape, Object.defineProperty({}, 'left', { enumerable: true, get() { reads++; return 1 } })))
  assert.equal(reads, 0); assert.throws(() => shapeWithAffineTransform(shape, { rotation: Infinity })); assert.throws(() => shapeWithAffineTransform(shape, { width: 0 }))
})

test('roundRect adjustments are clamped to the actual guide range and expose fixed public fields', () => {
  const shape = sheetShapeWorkbook().sheets[0].shapes[0], changed = shapeWithAdjustmentValues(shape, { adj: 75000 }), handles = shapeAdjustmentHandles(changed)
  assert.equal(changed.source.adjustments.adj, 50000); assert.equal(handles[0].currentAdjustValues.adj, 50000)
  assert.equal(handles[0].type, 'ahXY'); assert.equal(handles[0].gdRefX, 'adj'); assert.equal(handles[0].resolvedMaxX, 50000)
  assert.ok(Number.isFinite(handles[0].resolvedPos.x)); assert.equal(shape.source.adjustments, undefined)
})

test('polar adjustment handles retain angle/radius references and current values', () => {
  const shape = sheetShapeWorkbook().sheets[0].shapes[0]; shape.source = { kind: 'preset', preset: 'blockArc' }
  const handle = shapeAdjustmentHandles(shape).find(handle => handle.gdRefR === 'adj3')
  assert.equal(handle.type, 'ahPolar'); assert.equal(handle.gdRefAng, 'adj2'); assert.equal(handle.currentAdjustValues.adj3, 25000)
  assert.equal(handle.resolvedMinR, 0); assert.equal(handle.resolvedMaxR, 50000); assert.deepEqual(handle.resolvedCenter, { x: 80, y: 50 })
})

test('unknown adjustment names cannot create a second geometry authority', () => {
  const shape = sheetShapeWorkbook().sheets[0].shapes[0]
  assert.throws(() => shapeWithAdjustmentValues(shape, { unknown: 2 }), /调整参数/)
  assert.throws(() => shapeWithAdjustmentValues(shape, { adj: NaN }))
})

test('guide operators keep DrawingML angular units, condition and zero-division semantics', () => {
  const evaluate = formula => evaluateSheetShapeGuide(formula, Number)
  near(evaluate('sin 10 5400000'), 10); near(evaluate('cos 10 10800000'), -10); near(evaluate('at2 0 1'), 5400000)
  assert.equal(evaluate('pin 0 75000 50000'), 50000); assert.equal(evaluate('?: 0 10 20'), 20); assert.equal(evaluate('*/ 9 2 0'), 0)
  assert.throws(() => evaluate('script 1 2 3')); assert.throws(() => evaluate('sin 10'))
})

test('SVG endpoint elliptical arcs become numeric cubic geometry without markup execution', () => {
  const definition = parseSheetShapeSvgPath('M10 30 a20 10 25 0 1 40 0 l0 20 z', { left: 0, top: 0, width: 80, height: 60 })
  assert.ok(definition.paths[0].commands.some(command => command.kind === 'cubic'))
  assert.equal(definition.paths[0].commands.at(-1).kind, 'close')
  assert.throws(() => parseSheetShapeSvgPath('<script>alert(1)</script>', { left: 0, top: 0, width: 80, height: 60 }))
})

test('native custom-geometry expansion sets explicit path coordinate extents', () => {
  const shape = sheetShapeWorkbook().sheets[0].shapes[0]
  shape.source = { kind: 'path', path: 'M0 0C20 0 80 100 160 100Z', viewBox: { left: 0, top: 0, width: 160, height: 100 } }
  const before = json(shape), output = prepareSheetShapeNativeGeometry(shape)
  assert.equal(output.officeShapeGeometry.paths[0].width, 160); assert.equal(output.officeShapeGeometry.paths[0].height, 100)
  assert.deepEqual(shape, before)
})

test('bound endpoints resolve transformed target sites and detach without jumping or mutating source', () => {
  const shapes = sheetShapeWorkbook().sheets[0].shapes, connector = shapes[2], before = json(shapes)
  shapes[0].geometry.matrix = { a: .8, b: .6, c: -.3, d: 1, e: 85, f: 65 }
  const endpoint = resolveSheetShapeConnection(shapes[0], connector.shapeData.connector.start.connectionIndex, { shapes }), route = resolveSheetShapeConnectorRoute(connector, connector.shapeData.connector, { shapes })
  pointNear(drawingAffinePoint(connector.geometry.matrix, route[0].x, route[0].y), endpoint)
  const snapshot = json(shapes), detached = detachSheetShapeConnections(shapes, new Set(['first']), { shapes }), surviving = detached.find(shape => shape.id === 'connector')
  assert.equal(surviving.shapeData.connector.start.shapeId, undefined)
  const after = resolveSheetShapeConnectorRoute(surviving, surviving.shapeData.connector, { shapes: detached })
  pointNear(drawingAffinePoint(surviving.geometry.matrix, after[0].x, after[0].y), endpoint)
  assert.deepEqual(shapes, snapshot); assert.deepEqual(shapes[2].shapeData.connector, before[2].shapeData.connector)
})

test('fixed public placement enum and bounds map through actual row and column axes', () => {
  const workbook = sheetShapeWorkbook(), sheet = workbook.sheets[0], axes = sheetClipboardObjectAxes(workbook, sheet)
  const placement = sheetShapePlacementFromPublic({ kind: '1', bounds: { left: 320, top: 240, width: 180, height: 100 } }, axes)
  assert.ok(placement.from.row > 0); assert.ok(placement.from.column > 0); assert.equal(sheetShapePlacementToPublic(placement).kind, '1')
  const geometry = sheetShapeDrawingGeometry({ ...sheet.shapes[0], placement }, axes), frame = drawingAffineFrame(geometry)
  near(frame.left, 320); near(frame.top, 240); near(frame.width, 180); near(frame.height, 100)
})

test('grapheme text replacement preserves untouched run styles and links', () => {
  const source = { text: '甲😀乙', runs: [{ text: '甲😀', bold: true, hyperlink: 'https://example.test/a' }, { text: '乙', color: '#FF0000' }] }, before = json(source)
  const changed = editSheetShapeText(source, '甲😀中乙')
  assert.equal(changed.text, '甲😀中乙'); assert.equal(changed.runs.at(-1).text, '乙'); assert.equal(changed.runs.at(-1).color, '#FF0000')
  assert.equal(changed.runs[0].hyperlink, 'https://example.test/a'); assert.deepEqual(source, before)
})

test('whole-shape text formatting uses real document runs and retains links and later paragraph styles', () => {
  const source = { text: '甲\n乙', runs: [{ text: '甲', hyperlink: 'https://example.test/a' }, { text: '\n乙', italic: true }] }
  const formatted = formatSheetShapeText(source, { fontSize: 18, bold: true, color: '#123456' }), changed = patchSheetShapeText(formatted, { italic: false, align: 'center' })
  assert.equal(sheetShapeDocumentPlainText(changed.document), '甲\n乙'); assert.equal(changed.fontSize, 24)
  assert.equal(changed.document.blocks[0].runs[0].href, 'https://example.test/a')
  for (const block of changed.document.blocks) { assert.equal(block.style.align, 'center'); for (const run of block.runs) { assert.equal(run.bold, true); assert.equal(run.italic, false); assert.equal(run.fontSize, 18) } }
  assert.equal(source.document, undefined)
})

test('connector content hits remain reachable outside an entirely off-screen author frame', () => {
  const workbook = sheetShapeWorkbook(), sheet = workbook.sheets[0]
  sheet.shapes[2].geometry.matrix.e = 3000; sheet.shapes[2].geometry.matrix.f = 3000
  const scene = createSheetDrawingScene(workbook, sheet.id), geometry = new SpreadsheetGeometry(toExcelWorkbookView(workbook).sheets[0]),
    viewport = { width: 1000, height: 700, zoom: 1, scrollLeft: 0, scrollTop: 0, headerWidth: geometry.headerWidth, headerHeight: geometry.headerHeight }, calls = []
  const result = pickSheetDrawing(scene, geometry, viewport, { x: geometry.headerWidth + 500, y: geometry.headerHeight + 400 }, { hit(ref, world) { calls.push({ ref, world }); return ref.id === 'connector' && world.x === 500 && world.y === 400 } })
  assert.equal(result.leaf.id, 'connector'); assert.equal(result.target.id, 'connector')
  assert.ok(calls.some(call => call.ref.id === 'connector' && call.world.x === 500 && call.world.y === 400))
})
