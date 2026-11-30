import assert from 'node:assert/strict'
import { test } from 'vitest'
import { chartGraphicCommandBatches } from '../src/features/charts/echarts-polygon-batch.ts'
const polygon = (x, fill = '#123456', extra = {}) => ({ kind: 'polygon', points: [{ x, y: 0 }, { x: x + .5, y: 0 }, { x, y: .5 }], fill, ...extra })
test('batched native paths preserve all vertices and original paint order without changing author commands', () => {
  const source = Array.from({ length: 108_000 }, (_, index) => polygon(index)), snapshot = JSON.stringify(source)
  const batches = chartGraphicCommandBatches(source)
  assert.equal(batches.length, 4)
  assert.deepEqual(batches.flatMap(batch => batch.polygons), source.map(command => command.points.map(point => [point.x, point.y])))
  assert.deepEqual(batches.map(batch => batch.index), [0, 32768, 65536, 98304])
  assert.equal(JSON.stringify(source), snapshot)
})
test('color, clip, text and mark boundaries retain distinct native paths and small polygons keep their original shape', () => {
  const clip = { x: 0, y: 0, width: 100, height: 100 }
  const source = [...Array.from({ length: 16 }, (_, x) => polygon(x)), ...Array.from({ length: 16 }, (_, x) => polygon(x, '#abcdef')),
    { kind: 'text', x: 0, y: 0, text: 'label', color: '#123456', font: '12px Arial' },
    ...Array.from({ length: 16 }, (_, x) => polygon(x, '#abcdef', { clip })), polygon(25, '#abcdef')]
  const result = chartGraphicCommandBatches(source)
  assert.deepEqual(result.map(batch => batch.index), [0, 16, 32, 33, 49])
  assert.deepEqual(result.map(batch => batch.polygons?.length), [16, 16, undefined, 16, undefined])
  assert.deepEqual(result[3].command.clip, clip)
  const marks = [{ kind: 'gridLine', axisId: 'xAxis' }, { kind: 'gridLine', axisId: 'yAxis' }]
  const marked = marks.flatMap(chartCanvasElement => Array.from({ length: 16 }, (_, x) => polygon(x, '#123456', { chartCanvasElement })))
  const paths = chartGraphicCommandBatches(marked)
  assert.equal(paths.length, 2)
  assert.deepEqual(paths.map(path => path.command.chartCanvasElement), marks)
})
