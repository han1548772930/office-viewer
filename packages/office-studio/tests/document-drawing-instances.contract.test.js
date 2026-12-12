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
