import assert from 'node:assert/strict'
import { test, vi } from 'vitest'

const paths = vi.hoisted(() => ({ build: vi.fn() }))
vi.mock('../src/features/sheet-shapes/sheet-shape-geometry', () => ({ sheetShapeCanvasPath: (...args) => paths.build(...args) }))
import { documentShapeAtPoint } from '../src/features/document/controllers/document-shape-canvas.ts'

// Deferred contract drafts: author geometry and the retained raster share the
// exact hit outline. They do not establish a measured performance improvement.
function fixture() {
  const outline = {}, context = { save: vi.fn(), restore: vi.fn(), setTransform: vi.fn(), isPointInPath: vi.fn(() => true), isPointInStroke: vi.fn(() => false) }
  const shape = { x: 10, y: 20, width: 100, height: 50, layer: 0,
    geometry: { width: 100, height: 50, matrix: { a: 1, b: 0, c: 0, d: 1, e: 10, f: 20 } },
    shape: { id: 'shape', placement: {}, shapeData: { fill: { kind: 'solid' } } } }
  const raster = { canvas: { getContext: vi.fn(() => context) }, geometry: { paths: [{ commands: [], fill: 'evenodd', stroke: true }] }, hitPaths: [outline] }
  return { shape, raster, context, outline, sources: new Map([['shape', { shape, raster }]]) }
}

test('repeated shape hits use the retained outline and restore the raster drawing context', () => {
  paths.build.mockReset()
  const { shape, raster, context, outline, sources } = fixture()
  for (let i = 0; i < 20; i++) assert.equal(documentShapeAtPoint(sources, 35, 30), shape)
  assert.equal(paths.build.mock.calls.length, 0)
  assert.deepEqual(context.isPointInPath.mock.calls[0], [outline, 25, 10, 'evenodd'])
  assert.equal(context.save.mock.calls.length, 20); assert.equal(context.restore.mock.calls.length, 20)
  assert.equal(raster.canvas.getContext.mock.calls.length, 20)
})

test('clipping and host boundaries reject before touching a drawing context', () => {
  const { shape, raster, sources } = fixture()
  shape.clip = { x: 10, y: 20, width: 4, height: 4 }
  assert.equal(documentShapeAtPoint(sources, 35, 30), undefined)
  delete shape.clip; shape.host = { kind: 'note', noteKind: 'footnote', noteId: 'n' }
  assert.equal(documentShapeAtPoint(sources, 35, 30), undefined)
  assert.equal(raster.canvas.getContext.mock.calls.length, 0)
})

test('custom rasters without retained paths preserve the fallback and restore after failure', () => {
  const { raster, context, sources } = fixture(); delete raster.hitPaths
  paths.build.mockReset(); paths.build.mockReturnValue({})
  context.isPointInPath.mockImplementation(() => { throw new Error('detached context') })
  assert.throws(() => documentShapeAtPoint(sources, 35, 30), /detached context/)
  assert.equal(paths.build.mock.calls.length, 1); assert.equal(context.restore.mock.calls.length, 1)
})
