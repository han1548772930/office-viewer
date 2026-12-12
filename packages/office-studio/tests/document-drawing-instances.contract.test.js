import { matchesDocumentPrintDrawingInstance as matchesPrint } from '../src/features/document/printing/document-print-drawings.ts'
import { documentShapeProjectionForInstance } from '../src/features/document/controllers/document-shape-canvas.ts'
import { documentDrawingInstanceKey } from '../src/features/document/layout/document-drawing-group-layout.ts'
import { projectDocumentPrintSelection } from '../src/features/document/printing/document-print-selection.ts'
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { documentLayoutShapes } from '../src/features/document/layout/document-shape-layout.ts'
import { documentLayoutCharts } from '../src/features/document/layout/document-chart-layout.ts'
import { documentDrawingCanvasObjects, documentDrawingAtPoint, documentDrawingSelectionInstances, documentDrawingSelectedObjects } from '../src/features/document/controllers/document-drawing-canvas.ts'
import { documentChartHoverPlacement } from '../src/features/document/charts/document-chart-hover.ts'
import { createBlankDocument } from '../src/domain/model.ts'

function repeated() {
  const geometry = { width: 20, height: 12, matrix: { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 } }
  const placement = { wrappingStyle: 'inline', anchor: { paragraphId: 'p', runId: 'r' } }
  const group = { id: 'g', primaryId: 's', primaryRef: { kind: 'shape', id: 's' }, frame: geometry, placement,
    images: [], shapes: [{ id: 's', geometry, placement }], charts: [{ id: 'c', geometry, placement }, { id: 'hidden', geometry, placement, visible: false }] }
  const shapeAtom = { shapeId: 's', shape: group.shapes[0], group, box: { width: 20 } }
  const lines = [0, 1].map(column => ({ page: 1, column, tableCellId: 'cell', repeatedHeader: true,
    clip: { x: column * 100, y: 0, width: 10, height: 12 }, glyphs: [{ offset: 0, x: column * 100, y: 0, shapeAtom }] }))
  return { lines, images: [] }
}

test('a repeated group uses the clicked column for bounds, chart hover and nested member geometry', () => {
  const layout = repeated(), charts = documentLayoutCharts(layout), shapes = documentLayoutShapes(layout)
  assert.equal(charts.length, 2)
  assert.notEqual(charts[0].key, charts[1].key); assert.notEqual(shapes[0].key, shapes[1].key)
  assert.deepEqual(documentLayoutShapes(layout, [layout.lines[1]]).map(shape => shape.x), [100])
  const model = createBlankDocument(), objects = documentDrawingCanvasObjects(model, layout)
  const hit = documentDrawingAtPoint(objects, 105, 3)
  assert.equal(hit.ref.kind, 'group'); assert.equal(documentDrawingAtPoint(objects, 115, 3), undefined)
  const ordered = documentDrawingSelectionInstances(objects, new Map([['group:g', hit]]))
  assert.equal(documentDrawingSelectedObjects(ordered, [hit.ref])[0], hit)
  assert.equal(ordered.find(item => item.ref.kind === 'chart').x, 100)
  assert.equal(objects.find(item => item.ref.kind === 'chart').x, 0)
  const chart = ordered.find(item => item.ref.kind === 'chart')
  assert.equal(documentChartHoverPlacement(model, objects, charts, chart, { x: 105, y: 3 }).placement, charts[1])
  assert.equal(documentChartHoverPlacement(model, objects, charts, { ...chart, key: undefined }, { x: 105, y: 3 }), undefined)
})

test('printing uses physical bitmap ownership while accepting group members on another source line', () => {
  const layout = repeated(), [left, right] = layout.lines
  const group = left.glyphs[0].shapeAtom.group
  group.charts = []
  group.images = [{ id: 'photo' }]
  const photos = layout.lines.map(line => ({ page: line.page, drawingGroupId: 'g', blockId: 'photo', groupInstanceKey: documentDrawingInstanceKey(line, line.glyphs[0]) }))
  left.target = { blockId: 'p' }; left.start = 0; left.end = 1; left.glyphs[0].end = 1
  const secondary = { ...left, page: 2, target: { blockId: 'q' }, glyphs: [{ offset: 0, end: 1, imageAtom: { imageId: 'photo', group } }] }
  layout.pageContent = [{ lines: [], images: [], cells: [] }, { lines: [left], images: photos, cells: [] }, { lines: [secondary], images: [], cells: [] }]
  const plan = { cells: new Set(), blocks: new Set(), span: () => ({ start: 0, end: 1 }) }
  assert.deepEqual(projectDocumentPrintSelection(layout, plan).images, [photos[0]])
  assert.throws(() => projectDocumentPrintSelection(layout, { ...plan, span: target => target.blockId === 'p' ? plan.span() : undefined }), /组合绘图/)
  const drawings = { glyph: glyph => !!glyph.shapeAtom, image: () => true, assertPlaced() {} }
  assert.deepEqual(projectDocumentPrintSelection(layout, { ...plan, drawings }).images, [photos[0]])
  assert.equal(right.column, 1)
})

test('shape format geometry follows the clicked instance within its story and page', () => {
  const [left, right] = documentLayoutShapes(repeated()), host = { kind: 'story', story: 'header', sectionId: 'first' }
  const header = { ...left, host }, earlier = { ...left, key: 'first', page: 0 }
  const instances = [header, earlier, left, right]
  assert.equal(documentShapeProjectionForInstance(instances, 's', undefined, right), right)
  assert.equal(documentShapeProjectionForInstance(instances, 's', undefined, { page: 1, key: 'old' }), left)
  assert.equal(documentShapeProjectionForInstance(instances, 's', host, right), header)
  assert.equal(documentShapeProjectionForInstance(instances, 's', { ...host, story: 'footer' }, right), undefined)
  assert.equal(documentShapeProjectionForInstance(instances, 's'), earlier)
})

test('print capture preserves the selected occurrence of shapes, charts and mixed groups', () => {
  const [left, right] = repeated().lines
  const key = documentDrawingInstanceKey(right, right.glyphs[0])
  for (const id of ['shape:s', 'chart:c', 'group:g']) {
    const instances = new Map([[id, { page: right.page, key: id === 'group:g' ? key : `${id}:${key}` }]])
    assert.equal(matchesPrint(instances, id, right, right.glyphs[0]), true)
    assert.equal(matchesPrint(instances, id, left, left.glyphs[0]), false)
    assert.equal(matchesPrint(instances, id, { ...right, page: 3 }, right.glyphs[0]), false)
    assert.equal(matchesPrint(undefined, id, left, left.glyphs[0]), true)
  }
})
