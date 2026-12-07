import assert from 'node:assert/strict'
import { test } from 'vitest'
import { chartObjectMenuPosition } from '../src/features/charts/chart-object-menu-placement.ts'
import { chartDrawingViewportBounds } from '../src/features/charts/chart-drawing-affine.ts'

const viewport = { x: 44, y: 26, width: 956, height: 674 }
const containsControl = (point, clip = viewport) => {
  assert.ok(point)
  assert.ok(point.x >= clip.x && point.y >= clip.y)
  assert.ok(point.x + 32 <= clip.x + clip.width && point.y + 24 <= clip.y + clip.height)
}

test('the default origin leaves the complete menu below the worksheet headers', () => {
  const point = chartObjectMenuPosition({ x: 0, y: 0, width: 480, height: 300 }, viewport)
  assert.deepEqual(point, { x: 440, y: 34 }); containsControl(point)
})
test('an unclipped chart keeps its existing top/right padding', () => {
  assert.deepEqual(chartObjectMenuPosition({ x: 100, y: 100, width: 420, height: 280 }, viewport), { x: 480, y: 108 })
})
test('scroll clipping follows the visible edge instead of an offscreen object corner', () => {
  const point = chartObjectMenuPosition({ x: -220, y: -140, width: 420, height: 280 }, viewport)
  assert.deepEqual(point, { x: 160, y: 34 }); containsControl(point)
})
test('a chart larger than the viewport retains a complete reachable menu', () => {
  const point = chartObjectMenuPosition({ x: 80, y: 50, width: 2000, height: 1600 }, viewport)
  assert.deepEqual(point, { x: 960, y: 58 }); containsControl(point)
})
test('a narrow visible sliver floats the control within the viewport', () => {
  const point = chartObjectMenuPosition({ x: 996, y: 690, width: 420, height: 280 }, viewport)
  assert.deepEqual(point, { x: 960, y: 676 }); containsControl(point)
})
test('affine charts use projected bounds while the menu keeps its UI pixel size', () => {
  const chart = { position: { x: 100, y: 90 }, size: { width: 480, height: 300 },
    drawingGeometry: { width: 360, height: 200, matrix: { a: 0.8, b: 0.6, c: -0.6, d: 0.8, e: 120, f: 70 } } }
  for (const zoom of [50, 100, 175, 400]) {
    const bounds = chartDrawingViewportBounds(chart, { x: 0, y: 0, ...chart.size }, { zoom, scrollLeft: 80, scrollTop: 50 })
    containsControl(chartObjectMenuPosition(bounds, viewport))
  }
})
test('fully clipped or zero-area charts have no viewport menu anchor', () => {
  for (const bounds of [{ x: -500, y: 30, width: 420, height: 280 }, { x: 1100, y: 20, width: 420, height: 280 },
    { x: 80, y: 710, width: 420, height: 280 }, { x: 100, y: 100, width: 0, height: 280 }]) {
    assert.equal(chartObjectMenuPosition(bounds, viewport), undefined)
  }
})
test('invalid geometry and viewports too small for a library control are rejected', () => {
  const chart = { x: 100, y: 100, width: 420, height: 280 }
  assert.equal(chartObjectMenuPosition({ ...chart, x: NaN }, viewport), undefined)
  assert.equal(chartObjectMenuPosition(chart, { x: 100, y: 100, width: 31, height: 23 }), undefined)
})

test('pivot menu occupies the side between field rows and stays reachable after scroll clipping', () => {
  assert.deepEqual(chartObjectMenuPosition({ x: 100, y: 100, width: 420, height: 280 }, viewport, 'center'), { x: 480, y: 228 })
  for (const bounds of [{ x: -220, y: -140, width: 420, height: 280 }, { x: 996, y: 690, width: 420, height: 280 }]) {
    containsControl(chartObjectMenuPosition(bounds, viewport, 'center'))
  }
})
