import assert from 'node:assert/strict'
import { test } from 'vitest'
import { chartPathGradient, chartColorChannels, validateChartColor } from '../src/features/charts/chart-color.ts'
import { chartColorForMode, patchChartGradientStop } from '../src/features/charts/chart-color-editing.ts'
import { chartNullableValues } from '../src/features/charts/chart-cartesian-api.ts'
import { mergeChartOptions, validateChartOptions } from '../src/features/charts/chart-options.ts'
import { chartPathGradientPosition } from '../src/features/charts/chart-path-gradient.ts'
import { chartMarkerPathPaint, createChartColorPaint } from '../src/features/charts/chart-gradient.ts'
import { chartPointStyle } from '../src/features/charts/chart-derived.ts'
import { chartCandlestickStyle } from '../src/features/charts/chart-candlestick.ts'
import { chartRect, chartLine } from '../src/features/charts/chart-geometry.ts'
import { appendChartGradient, CHART_GRADIENT_COMMAND_BUDGET } from '../src/features/charts/chart-gradient-geometry.ts'
import { chartEChartsOption } from '../src/features/charts/echarts-option.ts'
import { drawChartData } from '../src/features/charts/chart-draw.ts'

// Deferred contracts for the Office path-paint extension; no benchmark claim.
const focus = { left: .5, top: .5, right: .5, bottom: .5 }
const path = (kind = 'circle', rectangle = focus) => chartPathGradient({ path: kind, focus: rectangle,
  stops: [{ offset: 0, color: 'red', opacity: .5 }, { offset: 1, color: 'blue' }] })
const bounds = { x: 0, y: 0, width: 100, height: 100 }
const position = (point, kind = 'circle', rectangle = focus, triangles) => chartPathGradientPosition(point, kind, rectangle, bounds, triangles)

test('path author DTO detaches focus and stops and stays atomic across nullable patches, merge and JSON persistence', () => {
  const raw = path('rect'), before = structuredClone(raw), copy = chartPathGradient(raw)
  copy.focus.left = .2; copy.stops[0].opacity = .1
  assert.deepEqual(raw, before)
  const patch = chartNullableValues({ color: raw })
  const merged = mergeChartOptions({ allSeriesStyle: { color: '#fff' } }, { allSeriesStyle: patch })
  assert.deepEqual(JSON.parse(JSON.stringify(merged)).allSeriesStyle.color, raw)
  assert.doesNotThrow(() => validateChartOptions(merged))
  assert.equal(chartColorForMode(raw, 'gradient').type, 'linear-gradient')
  assert.equal(chartColorForMode(raw, 'shape').path, 'shape')
  assert.equal(patchChartGradientStop(raw, 1, { opacity: .25 }).stops[1].opacity, .25)
})

test('invalid focus, inverted rectangles, getters, foreign fields and unsafe percentages reject before author publication', () => {
  for (const value of [{ ...path(), path: 'diamond' }, { ...path(), focus: { ...focus, left: Infinity } },
    { ...path(), focus: { ...focus, left: .75 } }, { ...path(), focus: { ...focus, left: 30000 } },
    { ...path(), focus: { ...focus, foreign: true } }, { ...path(), start: { x: 0, y: 0 } }]) {
    assert.throws(() => validateChartColor(value), error => error instanceof TypeError || error instanceof RangeError)
  }
  const getter = path()
  Object.defineProperty(getter.focus, 'left', { get() { throw new Error('must not execute') } })
  assert.throws(() => validateChartColor(getter), TypeError)
  assert.throws(() => validateChartColor({ ...path(), path: { toString() { throw new Error('must not coerce') } } }), TypeError)
})

test('path symbols retain typed point paint while an authored solid marker or stock point replaces the inherited fill', () => {
  const gradient = path('rect'), inherited = { color: gradient, point: { color: '#00ff00', size: 12 } }
  assert.equal(chartMarkerPathPaint(chartPointStyle(inherited, 0, 'scatter')), undefined)
  const point = chartPointStyle({ ...inherited, dataPoints: { 0: { color: gradient } } }, 0, 'scatter')
  assert.equal(point.point.color, undefined)
  assert.equal(chartMarkerPathPaint(point).path, 'rect')
  const stock = { options: { allSeriesStyle: { color: gradient, dataPoints: { 0: { color: '#00ff00' } } } } }
  assert.equal(chartCandlestickStyle(stock, 1, 0, 'rising').nativePathPaint, undefined)
  assert.equal(chartCandlestickStyle(stock, 1, 1, 'falling').nativePathPaint.path, 'rect')
})

test('rectangular focus regions, ellipse boundaries and authored shape rays retain distinct observable fields', () => {
  assert.equal(position({ x: 50, y: 50 }), 1)
  assert.equal(position({ x: 0, y: 50 }), 0)
  assert.equal(position({ x: 25, y: 50 }), .5)
  assert.equal(position({ x: 25, y: 25 }, 'rect'), .5)
  assert.ok(position({ x: 25, y: 25 }, 'circle') < .3)
  const rectangle = { left: .25, top: .25, right: .25, bottom: 0 }
  assert.equal(position({ x: 30, y: 75 }, 'rect', rectangle), 1)
  assert.equal(position({ x: 12.5, y: 75 }, 'rect', rectangle), .5)
  const shape = [[{ x: 50, y: 0 }, { x: 100, y: 50 }, { x: 50, y: 100 }],
    [{ x: 50, y: 0 }, { x: 50, y: 100 }, { x: 0, y: 50 }]]
  assert.equal(position({ x: 75, y: 25 }, 'shape', focus, shape), 0)
  assert.ok(position({ x: 75, y: 25 }, 'rect') > 0)
  assert.equal(position({ x: 25, y: 25 }, 'shape'), position({ x: 25, y: 25 }, 'rect'))
})

test('actual shared polygon paint interpolates center and outer alpha without overlapping fill area or changing author stops', () => {
  const author = path(), before = structuredClone(author), commands = []
  chartRect(commands, bounds, '#fff', undefined, bounds, undefined, createChartColorPaint(author, .5, bounds))
  assert.ok(commands.length > 20)
  assert.ok(commands.every(command => command.kind === 'polygon' && command.points.length === 3))
  const colors = new Set(commands.map(command => command.fill))
  assert.ok(colors.size > 10)
  const alphas = commands.map(command => chartColorChannels(command.fill)[3])
  assert.ok(Math.min(...alphas) <= .26); assert.ok(Math.max(...alphas) >= .49)
  const area = commands.reduce((sum, { points: [a, b, c] }) => sum + Math.abs((b.x - a.x) * (c.y - a.y) - (b.y - a.y) * (c.x - a.x)) / 2, 0)
  assert.ok(Math.abs(area - 10000) < 1e-6)
  assert.deepEqual(author, before)
})

test('patterned dashed strokes paint the actual outline interior with independent foreground/background alpha', () => {
  const pattern = { preset: 'diagCross', foregroundColor: 'rgba(255,0,0,.5)', backgroundColor: 'rgba(0,0,255,.25)' }
  const commands = []
  chartLine(commands, { x: 0, y: 10 }, { x: 80, y: 10 }, { width: 8, opacity: .5, dashType: 'dashed', fillPattern: pattern }, '#000', bounds)
  assert.ok(commands.length > 5); assert.ok(commands.every(command => command.kind === 'polygon'))
  assert.deepEqual(new Set(commands.map(command => chartColorChannels(command.fill)[3])), new Set([.25, .125]))
  assert.ok(commands.every(command => command.points.every(point => point.y >= 6 - 1e-6 && point.y <= 14 + 1e-6)))
  const unchanged = [{ kind: 'rect', x: 0, y: 0, width: 1, height: 1, fill: '#fff' }]
  const full = Array(CHART_GRADIENT_COMMAND_BUDGET).fill(unchanged[0])
  assert.throws(() => appendChartGradient(full, [[{ x: 0, y: 0 }, { x: 100, y: 0 }, { x: 0, y: 100 }]], createChartColorPaint(path())), RangeError)
  assert.equal(full.length, CHART_GRADIENT_COMMAND_BUDGET)
})

for (const type of ['column', 'line', 'area', 'pie', 'scatter', 'radar']) test(`${type} sends Office path colors through real shared geometry and ECharts graphic output`, () => {
  const chart = { id: 'path', sheetId: 'sheet', type, categoryField: 0, valueFields: [1], source: { orientation: 'columns', range: { startRow: 0, startCol: 0, endRow: 3, endCol: 1 } },
    position: { x: 0, y: 0 }, size: { width: 220, height: 160 }, legend: { visible: false, position: 'bottom' }, xAxis: { scaleType: 'linear' }, yAxis: { scaleType: 'linear' },
    options: { autoGradientFill: false, allSeriesStyle: { color: path('rect'), point: { size: 8 } }, radar: { fill: true } } }
  const data = { categories: ['A', 'B', 'C'], series: [{ field: 1, name: 'Values', values: [4, 8, 6], xValues: [1, 2, 3] }] }
  const scene = drawChartData(data, chart)
  assert.ok(new Set(scene.filter(command => command.kind === 'polygon').map(command => command.fill)).size > 5)
  const option = chartEChartsOption({ id: 'book', sheets: [] }, chart, {}, { preparedData: data })
  assert.ok(Array.isArray(option.graphic?.elements) && option.graphic.elements.length > 0)
})
