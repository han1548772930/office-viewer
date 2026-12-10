import assert from 'node:assert/strict'
import { afterEach, test, vi } from 'vitest'

const renderer = vi.hoisted(() => ({ sync: vi.fn(), async: vi.fn(), shapes: [] }))
vi.mock('../src/features/sheet-shapes/sheet-shape-renderer', () => ({
  renderSheetShapeRaster: (...args) => renderer.sync(...args),
  renderSheetShapeRasterAsync: (...args) => renderer.async(...args),
}))
vi.mock('../src/features/sheet-shapes/sheet-shape-media', () => ({ sheetShapePictureResources: () => [], sheetShapeMediaKey: () => '' }))
vi.mock('../src/features/document/layout/document-shape-layout', () => ({ documentLayoutShapes: () => renderer.shapes }))
vi.mock('../src/features/document/shapes/document-drawing-state', () => ({ documentDrawingEffectiveProperties: () => new Map() }))

import { DocumentShapeRasterOwner } from '../src/features/document/shapes/document-shape-raster.ts'

const geometry = { width: 20, height: 20, matrix: { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 } }
function appearance(effect) {
  return { key: 'body:shape:0', page: 0, geometry,
    shape: { id: 'shape', geometry, placement: {}, shapeData: { fill: { kind: 'solid', color: effect ? '#ff0000' : '#0000ff' }, effect } } }
}
const layout = { width: 200, height: 200, pages: [{ index: 0, x: 0, y: 0, width: 200, height: 200 }] }
const viewport = { zoom: 100, scrollLeft: 0, scrollTop: 0, width: 200, height: 200 }
function raster() { return { bytes: 16, dispose: vi.fn() } }
function deferred() {
  let resolve, reject
  const promise = new Promise((yes, no) => { resolve = yes; reject = no })
  return { promise, resolve, reject }
}
afterEach(() => { renderer.sync.mockReset(); renderer.async.mockReset(); renderer.shapes = [] })

test('a late effect raster cannot replace a newer synchronous appearance', async () => {
  const task = deferred(), previous = raster(), current = raster(), model = {}, owner = new DocumentShapeRasterOwner()
  let signal
  renderer.sync.mockImplementation(shape => {
    if (shape.shapeData.effect) throw new Error('DRAWINGML_ASYNC_REQUIRED: effect')
    return current
  })
  renderer.async.mockImplementation((_shape, options) => { signal = options.signal; return task.promise })
  renderer.shapes = [appearance(true)]
  owner.sync(model, layout, viewport)
  await Promise.resolve()
  renderer.shapes = [appearance(false)]
  owner.sync(model, layout, viewport)
  assert.equal(signal.aborted, true)
  assert.equal(owner.sources().get('body:shape:0').raster, current)
  task.resolve(previous)
  await task.promise; await Promise.resolve()
  assert.equal(previous.dispose.mock.calls.length, 1)
  assert.equal(owner.sources().get('body:shape:0').raster, current)
  owner.dispose()
  assert.equal(current.dispose.mock.calls.length, 1)
})

test('a superseded effect failure does not become the current print readiness error', async () => {
  const task = deferred(), current = raster(), failed = vi.fn(), owner = new DocumentShapeRasterOwner(() => {}, failed)
  renderer.sync.mockImplementation(shape => {
    if (shape.shapeData.effect) throw new Error('DRAWINGML_ASYNC_REQUIRED: effect')
    return current
  })
  renderer.async.mockReturnValue(task.promise)
  renderer.shapes = [appearance(true)]
  owner.sync({}, layout, viewport)
  await Promise.resolve()
  renderer.shapes = [appearance(false)]
  owner.sync({}, layout, viewport)
  task.reject(new Error('obsolete Worker failed'))
  await Promise.resolve(); await Promise.resolve(); await Promise.resolve()
  await owner.ready()
  assert.equal(failed.mock.calls.length, 0)
  assert.equal(owner.sources().get('body:shape:0').raster, current)
  owner.dispose()
})

test('clearing the document cancels and disposes an effect result that was already in flight', async () => {
  const task = deferred(), stale = raster(), owner = new DocumentShapeRasterOwner()
  let signal
  renderer.sync.mockImplementation(() => { throw new Error('DRAWINGML_ASYNC_REQUIRED: effect') })
  renderer.async.mockImplementation((_shape, options) => { signal = options.signal; return task.promise })
  renderer.shapes = [appearance(true)]
  owner.sync({}, layout, viewport)
  await Promise.resolve()
  owner.clear()
  task.resolve(stale)
  await task.promise; await Promise.resolve()
  assert.equal(signal.aborted, true)
  assert.equal(stale.dispose.mock.calls.length, 1)
  assert.equal(owner.sources().size, 0)
  owner.dispose()
})

function horizontalFixture(firstEffect = false) {
  renderer.shapes = [0, 1].map(index => ({ ...appearance(index === 0 && firstEffect), page: index, key: `body:shape:${index}`,
    shape: { ...appearance(index === 0 && firstEffect).shape, id: `shape-${index}` } }))
  return { width: 1100, height: 240, pageLayoutType: 'horizontal', pages: [
    { index: 0, x: 20, y: 20, width: 520, height: 200 }, { index: 1, x: 560, y: 20, width: 520, height: 200 },
  ] }
}

test('horizontal scrolling releases the first page raster and prepares only the current two-dimensional page', () => {
  const paper = horizontalFixture(), first = raster(), second = raster(), owner = new DocumentShapeRasterOwner()
  renderer.sync.mockImplementation(shape => shape.id === 'shape-0' ? first : second)
  owner.sync({}, paper, viewport)
  assert.deepEqual([...owner.sources().keys()], ['body:shape:0'])
  assert.deepEqual(renderer.sync.mock.calls.map(([shape]) => shape.id), ['shape-0'])
  owner.sync({}, paper, { ...viewport, scrollLeft: 630 })
  assert.deepEqual([...owner.sources().keys()], ['body:shape:1'])
  assert.equal(first.dispose.mock.calls.length, 1)
  assert.deepEqual(renderer.sync.mock.calls.map(([shape]) => shape.id), ['shape-0', 'shape-1'])
  owner.dispose(); assert.equal(second.dispose.mock.calls.length, 1)
})

test('leaving an effect page along X aborts its queued raster and disposes the late result', async () => {
  const paper = horizontalFixture(true), task = deferred(), stale = raster(), current = raster(), failed = vi.fn(), owner = new DocumentShapeRasterOwner(() => {}, failed)
  let signal
  renderer.sync.mockImplementation(shape => { if (shape.id === 'shape-0') throw new Error('DRAWINGML_ASYNC_REQUIRED: effect'); return current })
  renderer.async.mockImplementation((_shape, options) => { signal = options.signal; return task.promise })
  owner.sync({}, paper, viewport); await Promise.resolve()
  owner.sync({}, paper, { ...viewport, scrollLeft: 630 })
  assert.equal(signal.aborted, true)
  assert.deepEqual([...owner.sources().keys()], ['body:shape:1'])
  task.resolve(stale); await task.promise; await Promise.resolve()
  assert.equal(stale.dispose.mock.calls.length, 1)
  assert.equal(failed.mock.calls.length, 0)
  assert.equal(owner.sources().get('body:shape:1').raster, current)
  owner.dispose()
})

test('an explicit print page set remains authoritative instead of the current horizontal viewport', () => {
  const paper = horizontalFixture(), output = raster(), owner = new DocumentShapeRasterOwner()
  renderer.sync.mockReturnValue(output)
  owner.sync({}, paper, { ...viewport, scrollLeft: 630 }, undefined, { pages: new Set([0]) })
  assert.deepEqual([...owner.sources().keys()], ['body:shape:0'])
  assert.deepEqual(renderer.sync.mock.calls.map(([shape]) => shape.id), ['shape-0'])
  owner.dispose()
})
