import assert from 'node:assert/strict'
import { test } from 'vitest'
import { placeRotationHandle, type IRotationHandleLayout, type IRotationHandleObstacle } from '../src/rendering/drawing-transformer-rotation.ts'
import { drawingAffineFromFrame, multiplyDrawingAffine } from '../src/domain/drawing-affine.ts'
import { sheetDrawingToolbarObstacle } from '../src/components/spreadsheet/use-sheet-drawing-toolbar-obstacles.ts'

// Deferred shared placement contracts; no browser or runtime acceptance has run.
const rect = (left: number, top: number, right: number, bottom: number): IRotationHandleObstacle => ({
  x: (left + right) / 2, y: (top + bottom) / 2, radius: 0, bounds: { left, top, right, bottom },
})
const layout = (obstacles: readonly IRotationHandleObstacle[] = []): IRotationHandleLayout => ({
  bounds: { left: 0, top: 0, right: 600, bottom: 600 }, radius: 22, artworkRadius: 10,
  preferred: { center: { x: 300, y: 400 }, attachment: { x: 300, y: 360 }, side: 'bottom' },
  opposite: { center: { x: 300, y: 200 }, attachment: { x: 300, y: 240 }, side: 'top' },
  corners: [{ x: 260, y: 240 }, { x: 340, y: 240 }, { x: 340, y: 360 }, { x: 260, y: 360 }], obstacles,
})
const near = (actual: number, expected: number) => assert.ok(Math.abs(actual - expected) < 1e-7, `${actual} != ${expected}`)

test('wide DOM hosts obstruct their actual rectangle while preserving a nearby opposite candidate', () => {
  const result = placeRotationHandle(layout([rect(0, 390, 600, 410)]))!
  assert.equal(result.side, 'top'); assert.equal(result.adjusted, true); assert.deepEqual(result.center, { x: 300, y: 200 })
  assert.equal(placeRotationHandle(layout([{ x: 300, y: 400, radius: 20 }]))?.side, 'top', 'existing circular shape controls retain their protocol')
})

test('rectangle clearance uses artwork plus four CSS pixels on edges and rounded corners', () => {
  assert.equal(placeRotationHandle(layout([rect(0, 414, 600, 440)]))?.side, 'bottom')
  assert.equal(placeRotationHandle(layout([rect(0, 413.99, 600, 440)]))?.side, 'top')
  assert.equal(placeRotationHandle(layout([rect(314, 380, 340, 420)]))?.side, 'bottom')
  assert.equal(placeRotationHandle(layout([rect(313.99, 380, 340, 420)]))?.side, 'top')
  assert.equal(placeRotationHandle(layout([rect(310, 410, 330, 430)]))?.side, 'bottom', 'a diagonal gap over 14px is sufficient')
  assert.equal(placeRotationHandle(layout([rect(309, 409, 330, 430)]))?.side, 'top')
})

test('retained sides recheck moving DOM hosts and return after a host is hidden', () => {
  const before = layout([rect(0, 390, 600, 410)])
  assert.equal(placeRotationHandle({ ...before, previousSide: 'bottom' })?.side, 'top')
  assert.equal(placeRotationHandle({ ...layout(), previousSide: 'top' })?.side, 'bottom')
  const edge = { ...layout([rect(280, 180, 320, 220)]), preferred: { ...before.preferred, center: { x: 300, y: 560 } } }
  assert.equal(placeRotationHandle({ ...edge, previousSide: 'top' })?.side, 'bottom', 'hysteresis cannot retain a blocked opposite side')
})

test('blocked direct candidates use padded rectangle edge candidates and preserve full target pane bounds', () => {
  const obstacles = [rect(280, 385, 320, 415), rect(280, 185, 320, 215)], result = placeRotationHandle(layout(obstacles))!
  assert.equal(result.side, 'inset'); assert.equal(result.adjusted, true)
  assert.ok(result.center.x >= 30 && result.center.x <= 570 && result.center.y >= 30 && result.center.y <= 570)
  for (const obstacle of obstacles) {
    const bounds = obstacle.bounds!, x = Math.max(bounds.left, Math.min(bounds.right, result.center.x)), y = Math.max(bounds.top, Math.min(bounds.bottom, result.center.y))
    assert.ok(Math.hypot(result.center.x - x, result.center.y - y) >= 14 - 1e-7)
  }
  assert.equal(placeRotationHandle(layout([rect(0, 0, 600, 600)])), undefined)
})

test('hidden zero-area and malformed DOM hosts never poison valid placement candidates', () => {
  const obstacles = [rect(300, 0, 300, 600), rect(0, 400, 600, 400), rect(400, 0, 300, 600), rect(NaN, 0, 600, 600),
    rect(0, 0, Infinity, 600), { x: NaN, y: 400, radius: 30 }, { x: 300, y: 400, radius: -1 }]
  assert.deepEqual(placeRotationHandle(layout(obstacles)), placeRotationHandle(layout()))
})

test('measured toolbar rectangles cancel embedding rotation, shear, reflection and CSS scale exactly once', () => {
  for (const matrix of [
    { a: 1, b: 0, c: 0, d: 1, e: 120, f: 90 },
    { a: 0, b: 1.5, c: -1.25, d: 0, e: 1500, f: 60 },
    { a: -1.2, b: .3, c: .2, d: 1.5, e: 1500, f: 60 },
  ]) {
    const host = { width: 1000, height: 800, matrix }, local = drawingAffineFromFrame({ left: 12.25, top: 24.5, width: 481.5, height: 33.25 }),
      toolbar = { ...local, matrix: multiplyDrawingAffine(matrix, local.matrix) }, result = sheetDrawingToolbarObstacle(host, toolbar)!
    near(result.bounds!.left, 12.25); near(result.bounds!.top, 24.5); near(result.bounds!.right, 493.75); near(result.bounds!.bottom, 57.75)
    assert.equal(result.radius, 0)
  }
  const host = drawingAffineFromFrame({ left: 0, top: 0, width: 800, height: 600 }), toolbar = drawingAffineFromFrame({ left: 100, top: 100, width: 300, height: 34 })
  assert.equal(sheetDrawingToolbarObstacle(host, { ...toolbar, width: 0 }), undefined)
  assert.equal(sheetDrawingToolbarObstacle(host, { ...toolbar, width: NaN }), undefined)
  assert.equal(sheetDrawingToolbarObstacle(host, { ...toolbar, height: Infinity }), undefined)
  assert.equal(sheetDrawingToolbarObstacle({ ...host, height: 0 }, toolbar), undefined)
  assert.equal(sheetDrawingToolbarObstacle({ ...host, matrix: { ...host.matrix, a: 0 } }, toolbar), undefined)
  assert.equal(sheetDrawingToolbarObstacle(host, { ...toolbar, matrix: { ...toolbar.matrix, e: NaN } }), undefined)
})
