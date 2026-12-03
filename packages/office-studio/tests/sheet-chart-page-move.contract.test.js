import assert from 'node:assert/strict'
import { test } from 'vitest'
import { drawingAffineBounds, drawingAffineFromFrame } from '../src/domain/drawing-affine.ts'
import { applyDrawingTransaction, planDrawingGroup, planDrawingMove } from '../src/features/drawing-groups/index.ts'
import { createSheetDrawingScene } from '../src/features/sheet-drawings/sheet-drawing-host.ts'
import { sheetDrawingMoveExtent } from '../src/features/sheet-drawings/sheet-drawing-move.ts'
import { sheetDrawingWorkbook, drawingRef as ref } from './fixtures/sheet-drawing-model-fixture.js'

// Pure production model/planner drafts; execution remains deferred to unified verification.
const near = (actual, expected) => assert.ok(Math.abs(actual - expected) < 1e-8, `${actual} != ${expected}`)
const ready = result => { assert.equal(result.status, 'ready', JSON.stringify(result)); return result.transaction }
const object = (scene, kind, id) => scene.objects.find(item => item.ref.kind === kind && item.ref.id === id)
function chartPage() {
  const book = sheetDrawingWorkbook(), sheet = book.sheets[0], child = book.charts[0]
  sheet.metadata = { ...sheet.metadata, officeChartSheet: { version: 1, primaryChartId: 'primary' } }
  child.position = { x: 44 + 369.5, y: 26 + 100 }
  book.charts.push({ ...structuredClone(child), id: 'primary', position: { x: 44 + 100, y: 26 + 60 }, size: { width: 300, height: 180 } })
  sheet.images[0].absolutePosition = { left: 120, top: 90 }
  return book
}

test('chart-page movement uses the primary author origin and size instead of the much larger grid skeleton', () => {
  const book = chartPage(), extent = sheetDrawingMoveExtent(book, 'data')
  assert.deepEqual(extent, { left: 100, top: 60, width: 300, height: 180, constrainAll: true })
  const before = createSheetDrawingScene(book, 'data'), selection = [ref('image', 'a'), ref('chart', 'c')]
  assert.equal(object(before, 'image', 'a').constrainMovement, false)
  const transaction = ready(planDrawingMove(before, { selection, direction: 1, step: 10, extent }))
  const after = applyDrawingTransaction(before, transaction).scene
  for (const selected of selection) {
    const first = object(before, selected.kind, selected.id), next = object(after, selected.kind, selected.id)
    near(next.geometry.matrix.e - first.geometry.matrix.e, 0.5)
    near(next.geometry.matrix.f, first.geometry.matrix.f)
  }
  near(drawingAffineBounds(object(after, 'chart', 'c').geometry).left + 30, 400)
  assert.equal(planDrawingMove(after, { selection, direction: 1, extent }).reason, 'at-boundary')
  assert.deepEqual(applyDrawingTransaction(after, transaction, { direction: 'backward' }).scene, before)
})

test('a rotated primary supplies its actual affine page footprint and reflected children retain their matrix bases', () => {
  const book = chartPage(), primary = book.charts.find(chart => chart.id === 'primary'), child = book.charts[0]
  primary.drawingGeometry = { width: 200, height: 100, matrix: { a: 0, b: 1, c: -1, d: 0, e: 420, f: 50 } }
  child.drawingGeometry = { width: 30, height: 20, matrix: { a: -1, b: 0.2, c: 0.3, d: 1, e: 350.25, f: 80 } }
  const extent = sheetDrawingMoveExtent(book, 'data')
  assert.deepEqual(extent, { left: 320, top: 50, width: 100, height: 200, constrainAll: true })
  const before = createSheetDrawingScene(book, 'data'), selected = ref('chart', 'c')
  const after = applyDrawingTransaction(before, ready(planDrawingMove(before, { selection: [selected], direction: 3, step: 10, extent }))).scene
  const first = object(before, 'chart', 'c').geometry, next = object(after, 'chart', 'c').geometry
  near(drawingAffineBounds(next).left, 320); near(next.matrix.e - first.matrix.e, -0.25)
  for (const field of ['a', 'b', 'c', 'd']) assert.equal(next.matrix[field], first.matrix[field])
  assert.deepEqual([next.width, next.height], [first.width, first.height])
})

test('a page with a negative authored origin keeps that origin instead of snapping child objects to grid zero', () => {
  const book = chartPage(), primary = book.charts.find(chart => chart.id === 'primary'), child = book.charts[0]
  primary.position = { x: 44 - 20, y: 26 - 40 }
  child.position = { x: 44 - 19.5, y: 26 - 20 }
  const extent = sheetDrawingMoveExtent(book, 'data')
  assert.deepEqual(extent, { left: -20, top: -40, width: 300, height: 180, constrainAll: true })
  const before = createSheetDrawingScene(book, 'data')
  const after = applyDrawingTransaction(before, ready(planDrawingMove(before, { selection: [ref('chart', 'c')], direction: 3, step: 10, extent }))).scene
  const first = object(before, 'chart', 'c').geometry, next = object(after, 'chart', 'c').geometry
  near(drawingAffineBounds(next).left, -20); near(next.matrix.e - first.matrix.e, -0.5)
  near(next.matrix.f, first.matrix.f)
})

test('an all-absolute nested group receives one shared bounded delta and retains every descendant distance', () => {
  const book = chartPage(), sheet = book.sheets[0]
  sheet.images[0].absolutePosition = { left: 100.5, top: 80 }
  sheet.images[1].absolutePosition = { left: 130, top: 100 }
  sheet.shapes[0].geometry = drawingAffineFromFrame({ left: 170, top: 100, width: 20, height: 10 })
  sheet.shapes[0].placement = { kind: 'none', left: 170, top: 100, width: 20, height: 10 }
  let before = createSheetDrawingScene(book, 'data')
  before = applyDrawingTransaction(before, ready(planDrawingGroup(before, { selection: [ref('image', 'a'), ref('image', 'd')], groupId: 'inner' }))).scene
  before = applyDrawingTransaction(before, ready(planDrawingGroup(before, { selection: [ref('group', 'inner'), ref('shape', 'b')], groupId: 'outer' }))).scene
  const transaction = ready(planDrawingMove(before, { selection: [ref('group', 'outer')], direction: 3, step: 10, extent: sheetDrawingMoveExtent(book, 'data') }))
  const after = applyDrawingTransaction(before, transaction).scene
  assert.equal(transaction.geometryChanges.length, 3)
  for (const changed of transaction.geometryChanges) {
    near(changed.after.matrix.e - changed.before.matrix.e, -0.5)
    near(changed.after.matrix.f - changed.before.matrix.f, 0)
  }
  near(object(after, 'image', 'd').geometry.matrix.e - object(after, 'image', 'a').geometry.matrix.e,
    object(before, 'image', 'd').geometry.matrix.e - object(before, 'image', 'a').geometry.matrix.e)
  assert.deepEqual(after.state.groups.map(group => group.members), before.state.groups.map(group => group.members))
  assert.deepEqual(applyDrawingTransaction(after, transaction, { direction: 'backward' }).scene, before)
})

test('page rounding cannot cross a fractional boundary and an oversized selection is preserved without a corrective jump', () => {
  const book = chartPage(), extent = sheetDrawingMoveExtent(book, 'data')
  book.charts[0].position.x = 44 + 369.87654321
  let before = createSheetDrawingScene(book, 'data')
  const after = applyDrawingTransaction(before, ready(planDrawingMove(before, { selection: [ref('chart', 'c')], direction: 1, extent }))).scene
  const bounds = drawingAffineBounds(object(after, 'chart', 'c').geometry)
  near(bounds.left + bounds.width, 400)
  assert.ok(bounds.left + bounds.width <= 400, 'The chart cannot leave its page after six-decimal rounding.')
  book.charts[0].size = { width: 500, height: 20 }
  before = createSheetDrawingScene(book, 'data')
  const original = structuredClone(before), plan = planDrawingMove(before, { selection: [ref('chart', 'c')], direction: 3, extent })
  assert.equal(plan.status, 'noop'); assert.equal(plan.reason, 'at-boundary'); assert.deepEqual(before, original)
})

test('ordinary grids retain skeleton bounds and free None anchors; broken chart pages never fall back to the grid', () => {
  const grid = sheetDrawingWorkbook()
  assert.deepEqual(sheetDrawingMoveExtent(grid, 'data'), { width: 2000, height: 2000 })
  const before = createSheetDrawingScene(grid, 'data')
  const after = applyDrawingTransaction(before, ready(planDrawingMove(before, { selection: [ref('image', 'a')], direction: 3, step: 10,
    extent: sheetDrawingMoveExtent(grid, 'data') }))).scene
  near(object(after, 'image', 'a').geometry.matrix.e - object(before, 'image', 'a').geometry.matrix.e, -10)
  const page = chartPage(); page.charts = page.charts.filter(chart => chart.id !== 'primary')
  assert.throws(() => sheetDrawingMoveExtent(page, 'data'), error => error.code === 'not-found')
  const bad = chartPage(); bad.charts.find(chart => chart.id === 'primary').size.width = 0
  assert.throws(() => sheetDrawingMoveExtent(bad, 'data'), error => error.code === 'invalid-geometry')
  for (const extent of [{ left: NaN, top: 0, width: 300, height: 180 }, { left: 0, top: Infinity, width: 300, height: 180 },
    { left: Number.MAX_VALUE, width: Number.MAX_VALUE, height: 180 }, { width: 300, height: 180, constrainAll: 'true' },
    { width: 300, height: 180, left: null }]) {
    assert.equal(planDrawingMove(before, { selection: [ref('chart', 'c')], direction: 1, extent }).reason, 'invalid-input')
  }
})
