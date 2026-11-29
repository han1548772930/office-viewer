// Deferred public-source contracts. No import/export implementation has been run.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { sheetShapeToPublicDrawing, sheetShapeToPublicSnapshot, SHEET_SHAPE_PLUGIN } from '../src/features/sheet-shapes/sheet-shape-public.ts'
import { sheetShapeFromPublicSnapshot, importWorkbookSheetShapeResources } from '../src/features/sheet-shapes/sheet-shape-public-input.ts'
import { sheetShapeProjectionFingerprint } from '../src/features/sheet-shapes/sheet-shape-public-projection.ts'
import { sheetShapeDrawingGeometry } from '../src/features/sheet-shapes/sheet-shape-placement.ts'
import { sheetClipboardObjectAxes } from '../src/features/sheet-workbench/sheet-clipboard-object-geometry.ts'
import { drawingAffineFrame } from '../src/domain/drawing-affine.ts'
import { shapeAffineTransform } from '../src/features/sheet-shapes/shape-affine-transform.ts'
import { json, sheetShapeWorkbook } from './fixtures/sheet-shape-model-fixture.mjs'

function fixture() {
  const workbook = sheetShapeWorkbook(), sheet = workbook.sheets[0], shape = sheet.shapes[0]
  return { workbook, sheet, shape, content: sheetShapeToPublicSnapshot(shape), drawing: sheetShapeToPublicDrawing(workbook, sheet, shape) }
}
const frame = (shape, f) => drawingAffineFrame(sheetShapeDrawingGeometry(shape, sheetClipboardObjectAxes(f.workbook, f.sheet)))
const near = (actual, expected) => assert.ok(Math.abs(actual - expected) < 1e-6, `${actual} != ${expected}`)

test('the unchanged fixed projection alone authorizes exact affine and custom-source restoration', () => {
  const f = fixture(); f.shape.geometry.matrix.c = .4; f.shape.metadata = { authorUnknown: { retain: true } }
  f.content = sheetShapeToPublicSnapshot(f.shape); f.drawing = sheetShapeToPublicDrawing(f.workbook, f.sheet, f.shape)
  assert.deepEqual(sheetShapeFromPublicSnapshot(f.content, f.drawing, f.workbook, f.sheet), f.shape)
})

test('projection comparison sorts record keys while binding array order and UTF-16 contents', () => {
  assert.equal(sheetShapeProjectionFingerprint({ a: '甲😀', b: [1, 2] }), sheetShapeProjectionFingerprint({ b: [1, 2], a: '甲😀' }))
  assert.notEqual(sheetShapeProjectionFingerprint({ a: '甲😀', b: [1, 2] }), sheetShapeProjectionFingerprint({ a: '甲😀', b: [2, 1] }))
  assert.notEqual(sheetShapeProjectionFingerprint('😀'), sheetShapeProjectionFingerprint('😁'))
})

test('fixed fill edits supersede a stale extension and archive its previous author source', () => {
  const f = fixture(); f.content.shapeData.fill.color = '#CC2222'
  const imported = sheetShapeFromPublicSnapshot(f.content, f.drawing, f.workbook, f.sheet)
  assert.equal(imported.shapeData.fill.color, '#CC2222'); assert.equal(imported.metadata.publicShapePreviousAuthor.shapeData.fill.color, '#156082')
  assert.ok(imported.metadata.publicShapeProjectionDiagnostics.includes('SHEET_SHAPE_PUBLIC_PROJECTION_CHANGED'))
  near(frame(imported, f).left, 80); assert.equal(f.shape.shapeData.fill.color, '#156082')
})

test('a transform-only public edit updates markers and preserves its visible rotation/flip', () => {
  const f = fixture(); Object.assign(f.drawing.transform, { left: 310, top: 260, width: 220, height: 140, angle: 33, flipX: true })
  const imported = sheetShapeFromPublicSnapshot(f.content, f.drawing, f.workbook, f.sheet), actual = shapeAffineTransform({ ...imported, geometry: sheetShapeDrawingGeometry(imported, sheetClipboardObjectAxes(f.workbook, f.sheet)) })
  near(actual.left, 310); near(actual.top, 260); near(actual.width, 220); near(actual.height, 140); near(actual.rotation, 33)
  assert.equal(actual.flipX, true); assert.ok(imported.placement.from.row > 0); assert.ok(imported.placement.from.column > 0)
  assert.deepEqual(imported.shapeData, f.shape.shapeData)
})

test('a marker-only edit follows the changed marker even while the old public transform remains', () => {
  const f = fixture(), axes = sheetClipboardObjectAxes(f.workbook, f.sheet)
  f.drawing.axisAlignSheetTransform.from = { row: 9, column: 5, rowOffset: 7, columnOffset: 11 }
  const imported = sheetShapeFromPublicSnapshot(f.content, f.drawing, f.workbook, f.sheet), actual = frame(imported, f)
  near(actual.left, axes.columns.offset(5) + 11); near(actual.top, axes.rows.offset(9) + 7); near(actual.width, 160); near(actual.height, 100)
})

test('sheetTransform-only marker edits are not masked by an unchanged axisAlignSheetTransform', () => {
  const f = fixture(), axes = sheetClipboardObjectAxes(f.workbook, f.sheet)
  f.drawing.sheetTransform.from = { row: 4, column: 8, rowOffset: 3, columnOffset: 5 }
  const imported = sheetShapeFromPublicSnapshot(f.content, f.drawing, f.workbook, f.sheet), actual = frame(imported, f)
  near(actual.left, axes.columns.offset(8) + 5); near(actual.top, axes.rows.offset(4) + 3)
})

test('editing only an extension cannot reuse an old proof as an exact author identity', () => {
  const f = fixture(); f.drawing.officeSheetShape.shapeData.fill.color = '#FF00FF'
  const imported = sheetShapeFromPublicSnapshot(f.content, f.drawing, f.workbook, f.sheet)
  assert.equal(imported.shapeData.fill.color, '#156082'); assert.equal(imported.metadata.publicShapePreviousAuthor.shapeData.fill.color, '#FF00FF')
})

test('public resource edits replace same-ID canonical cache owners; explicit author authority stays separate', () => {
  const f = fixture(); f.content.shapeData.fill.color = '#778899'
  const resources = [{ name: SHEET_SHAPE_PLUGIN, data: JSON.stringify({ [f.sheet.id]: [f.content] }) }, { name: 'SHEET_DRAWING_PLUGIN', data: JSON.stringify({ [f.sheet.id]: { data: { first: f.drawing }, order: ['first'] } }) }]
  importWorkbookSheetShapeResources(f.workbook, resources)
  assert.equal(f.sheet.shapes.filter(shape => shape.id === 'first').length, 1); assert.equal(f.sheet.shapes[0].shapeData.fill.color, '#778899')
  const authoritative = fixture(); importWorkbookSheetShapeResources(authoritative.workbook, resources, { canonicalAuthoritative: true })
  assert.equal(authoritative.sheet.shapes[0].shapeData.fill.color, '#156082')
})

test('unresolved current public media cannot silently render an obsolete canonical owner', () => {
  const f = fixture(); f.content.shapeData.fill = { fillType: 5, fillImageSource: 'https://example.test/missing.png' }
  const resources = [{ name: SHEET_SHAPE_PLUGIN, data: JSON.stringify({ [f.sheet.id]: [f.content] }) }, { name: 'SHEET_DRAWING_PLUGIN', data: JSON.stringify({ [f.sheet.id]: { data: { first: f.drawing } } }) }]
  importWorkbookSheetShapeResources(f.workbook, resources)
  assert.equal(f.sheet.shapes.some(shape => shape.id === 'first'), false)
  assert.equal(f.sheet.shapes.some(shape => shape.id === 'connector'), false)
  assert.equal(f.sheet.metadata.sheetShapePublicUnresolved[0].code, 'SHEET_SHAPE_MEDIA_PREPARATION')
  assert.equal(f.sheet.metadata.sheetShapePublicPreviousAuthors.first.id, 'first')
  assert.equal(f.sheet.metadata.sheetShapePublicPreviousAuthors.connector.id, 'connector')
  assert.deepEqual(JSON.parse(resources[0].data)[f.sheet.id][0], f.content)
})

test('wrong extension owner IDs fail without consuming the fixed resource', () => {
  const f = fixture(); f.drawing.officeSheetShape.id = 'wrong'
  assert.throws(() => sheetShapeFromPublicSnapshot(f.content, f.drawing, f.workbook, f.sheet), /ID/)
})
