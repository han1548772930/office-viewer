import assert from 'node:assert/strict'
import { test } from 'vitest'
import { chartLinearGradient, chartPathGradient, chartColorChannels } from '../src/features/charts/chart-color.ts'
import { chartColorForMode, patchChartGradientStop } from '../src/features/charts/chart-color-editing.ts'
import { createChartColorPaint } from '../src/features/charts/chart-gradient.ts'
import { chartGradientLinearVector, chartGradientTiles } from '../src/features/charts/chart-gradient-space.ts'
import { appendChartGradient, appendChartGradientLine } from '../src/features/charts/chart-gradient-geometry.ts'

const tileRect = { left: .5, top: 0, right: 0, bottom: 0 }
const stops = [{ offset: 0, color: 'red', opacity: .5 }, { offset: 1, color: 'blue', opacity: .5 }]
const bounds = { x: 0, y: 0, width: 100, height: 40 }
const triangles = [[{ x: 0, y: 0 }, { x: 100, y: 0 }, { x: 100, y: 40 }], [{ x: 0, y: 0 }, { x: 100, y: 40 }, { x: 0, y: 40 }]]
const linear = extra => chartLinearGradient({ start: { x: 0, y: 0 }, end: { x: 1, y: 0 }, stops, ...extra })

test('tile authoring detaches fields and retains them when changing modes or stops', () => {
  const original = linear({ tileRect, flip: 'xy', scaled: false }), copy = linear(original)
  copy.tileRect.left = .25
  assert.equal(original.tileRect.left, .5)
  const radial = chartColorForMode(original, 'circle')
  assert.deepEqual(radial.tileRect, tileRect)
  assert.equal(radial.flip, 'xy')
  assert.deepEqual(patchChartGradientStop(radial, 0, { opacity: .25 }).tileRect, tileRect)
  for (const extra of [{ scaled: 'false' }, { flip: 'z' }, { tileRect: { ...tileRect, right: .5 } },
    { tileRect: { ...tileRect, top: Infinity } }, { tileRect: { ...tileRect, native: true } }]) assert.throws(() => linear(extra))
})

test('negative tile indices mirror alternating neighbors and preserve positive area outside the mark', () => {
  const paint = createChartColorPaint(linear({ tileRect: { left: .75, top: 0, right: 0, bottom: 0 }, flip: 'x' }))
  const tiles = [...chartGradientTiles(paint, bounds, bounds, 8)]
  assert.deepEqual(tiles.map(tile => tile.bounds.x), [0, 25, 50, 75])
  assert.deepEqual(tiles.map(tile => tile.flipX), [true, false, true, false])
  const outset = [...chartGradientTiles(createChartColorPaint(linear({ tileRect: { left: -.25, top: 0, right: -.25, bottom: 0 } })), bounds, bounds, 8)]
  assert.equal(outset.length, 1)
  assert.deepEqual(outset[0].bounds, { x: -25, y: 0, width: 150, height: 40 })
})

test('unscaled diagonal stays at forty-five degrees in wide and tall marks', () => {
  const source = chartLinearGradient({ start: { x: 0, y: 0 }, end: { x: 1, y: 1 }, scaled: false, stops })
  for (const frame of [{ x: 0, y: 0, width: 200, height: 100 }, { x: 7, y: 11, width: 100, height: 200 }]) {
    const { start, vector } = chartGradientLinearVector(createChartColorPaint(source), frame)
    assert.ok(Math.abs(vector.x - vector.y) < 1e-8)
    assert.ok(Math.abs(start.x + vector.x / 2 - (frame.x + frame.width / 2)) < 1e-8)
    assert.ok(Math.abs(start.y + vector.y / 2 - (frame.y + frame.height / 2)) < 1e-8)
    assert.ok(Math.abs(vector.x - 150) < 1e-8)
  }
  const scaled = chartGradientLinearVector(createChartColorPaint({ ...source, scaled: true }), { x: 0, y: 0, width: 200, height: 100 })
  assert.equal(scaled.vector.x / scaled.vector.y, 2)
})

test('tiled fills partition the actual mark without overlapping alpha or partial publication on budget failure', () => {
  for (const color of [linear({ tileRect, flip: 'x' }), chartPathGradient({ path: 'rect', focus: { left: .5, top: .5, right: .5, bottom: .5 }, tileRect, flip: 'xy', stops })]) {
    const commands = []
    appendChartGradient(commands, triangles, createChartColorPaint(color, 1, bounds))
    const area = commands.reduce((sum, { points: [a, b, c] }) => sum + Math.abs((b.x - a.x) * (c.y - a.y) - (b.y - a.y) * (c.x - a.x)) / 2, 0)
    assert.ok(Math.abs(area - 4000) < 1e-6)
    assert.ok(commands.every(command => chartColorChannels(command.fill)[3] === .5))
    assert.ok(commands.every(command => command.points.every(point => point.x <= 50 + 1e-8) || command.points.every(point => point.x >= 50 - 1e-8)))
  }
  const existing = [{ kind: 'rect', x: 1, y: 1, width: 1, height: 1, fill: 'red' }]
  assert.throws(() => appendChartGradient(existing, triangles, createChartColorPaint(linear({ tileRect: { left: .999999, top: 0, right: 0, bottom: 0 } }), 1, bounds)), RangeError)
  assert.equal(existing.length, 1)
})

test('horizontal tiled strokes use their real width and transformed label tiles preserve area', () => {
  const commands = [], paint = createChartColorPaint(linear({ tileRect, flip: 'x' }), 1, { x: 0, y: 10, width: 100, height: 0 })
  appendChartGradientLine(commands, { x: 0, y: 10 }, { x: 100, y: 10 }, 4, paint)
  assert.ok(commands.length > 4)
  assert.ok(commands.every(command => command.points.every(point => point.y >= 8 && point.y <= 12)))
  const transformed = [], rotation = { a: 0, b: 1, c: -1, d: 0, e: 150, f: 40 }
  appendChartGradient(transformed, triangles.map(triangle => triangle.map(point => ({ x: 150 - point.y, y: 40 + point.x }))),
    { ...createChartColorPaint(linear({ tileRect, flip: 'x' }), 1, bounds), transform: rotation })
  assert.ok(transformed.every(command => command.points.every(point => point.x >= 110 - 1e-8 && point.x <= 150 + 1e-8 && point.y >= 40 - 1e-8 && point.y <= 140 + 1e-8)))
})
