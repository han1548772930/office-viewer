// Deferred contracts: no runtime/type/browser/Office/performance acceptance in this phase.
import assert from 'node:assert/strict'
import { onTestFinished, test, vi } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { drawingAffineFromFrame, drawingAffinePoint } from '../src/domain/drawing-affine.ts'
import { chartCanvasCommandElement, chartCanvasContentPoint } from '../src/features/charts/chart-element-interaction.ts'
import { DocumentChartHitIndex } from '../src/features/document/charts/document-chart-hit.ts'
import { prepareDocumentChartContent } from '../src/features/document/charts/document-chart-content.ts'
import { documentChartHoverPlacement } from '../src/features/document/charts/document-chart-hover.ts'
import { DocumentChartRenderOwner } from '../src/features/document/charts/document-chart-render-owner.ts'
import { DocumentChartSettingsComputer } from '../src/features/document/charts/document-chart-settings.ts'
import { normalizeDocumentCharts, setDocumentChartAtom } from '../src/features/document/charts/document-chart-model.ts'
import { documentChartRenderInput } from '../src/features/document/charts/document-chart-render.ts'
import { projectChartRecords } from '../src/features/charts/chart-record-projection.ts'
import { measureCanvasTextBounds } from '../src/rendering/spreadsheet/text-metrics.ts'
import { documentShapeAtPoint } from '../src/features/document/controllers/document-shape-canvas.ts'
import { layoutDocument } from '../src/features/document/layout/document-layout.ts'
import { documentLayoutCharts } from '../src/features/document/layout/document-chart-layout.ts'
import { sceneFromDocument } from '../src/features/document/rendering/document-scene.ts'
import { collapsedSelection, createRun } from '../src/features/document/model/document-model.ts'
import { sunburstFixture } from './fixtures/chart-sunburst-fixtures.js'
import { CHART_WATERFALL_GLOBAL_SERIES } from '../src/features/charts/chart-statistics.ts'

const content = title => ({ title, lines: ['Value: 7'] }), frame = { x: 0, y: 0, width: 500, height: 360 }
const input = (type = 'column', options) => ({ id: 'chart', type, position: { x: 0, y: 0 }, size: { width: 500, height: 360 },
  categoryField: 0, valueFields: [1], legend: { visible: false, position: 'bottom' }, xAxis: { scaleType: 'linear' }, yAxis: { scaleType: 'linear' }, options })
const source = () => ({ categories: ['North', 'South'], series: [{ field: 1, name: 'Sales', values: [12, 24], formattedValues: ['$12.00', '$24.00'] }] })
const commandPoint = command => command.kind === 'rect' ? { x: command.x + command.width / 2, y: command.y + command.height / 2 }
  : command.kind === 'polygon' ? { x: command.points.reduce((sum, point) => sum + point.x, 0) / command.points.length, y: command.points.reduce((sum, point) => sum + point.y, 0) / command.points.length }
    : command.kind === 'line' ? { x: (command.x1 + command.x2) / 2, y: (command.y1 + command.y2) / 2 } : { x: command.x, y: command.y }
function dataCommand(value, index = 0, predicate = () => true) {
  const result = value.commands.find(command => { const content = chartCanvasContentPoint(command), point = chartCanvasCommandElement(command);
    return (content?.kind === 'point' && content.dataIndex === index || point?.kind === 'dataPoint' && point.dataIndex === index) && predicate(command) })
  assert.ok(result, 'Expected a real data command'); return result
}
function chartFixture() {
  const model = createBlankDocument(); model.id = 'hover-owner'
  const paragraph = model.blocks[0]; setDocumentChartAtom(paragraph.runs[0], 'c')
  const { position: _position, size: _size, options: _options, ...presentation } = input()
  const chart = normalizeDocumentCharts([{ ...presentation, id: 'c', revision: 0, data: { fields: ['Region', 'Sales'], records: [['North', 12], ['South', 24]] },
    geometry: drawingAffineFromFrame({ left: 0, top: 0, width: 500, height: 360 }), placement: { wrappingStyle: 'inline', anchor: { paragraphId: paragraph.id, runId: paragraph.runs[0].id } } }], model)[0]
  model.charts = [chart]
  return { model, chart, paragraph }
}

test('omitted chart axes default to linear and preserve an explicit log axis on reopen', () => {
  const { xAxis, yAxis, ...chart } = chartFixture().chart
  const normalized = normalizeDocumentCharts([chart])[0]
  assert.deepEqual(normalized.xAxis, { scaleType: 'linear' })
  assert.deepEqual(normalized.yAxis, { scaleType: 'linear' })
  const reopened = normalizeDocumentCharts([{ ...chart, yAxis: { scaleType: 'log', logBase: 2 } }])[0]
  assert.deepEqual(reopened.yAxis, { scaleType: 'log', logBase: 2 })
  const input = documentChartRenderInput(normalized)
  assert.ok(prepareDocumentChartContent(projectChartRecords(chart.data, input), input).commands.length)
})

test('the command index rejects a polygon bounding-box corner and honors reverse draw order and clipped hollow marks', () => {
  const index = new DocumentChartHitIndex(frame), base = { kind: 'rect', x: 10, y: 10, width: 80, height: 80, fill: '#f00' }
  index.add(base, () => content('base'))
  index.add({ kind: 'polygon', points: [{ x: 10, y: 10 }, { x: 90, y: 10 }, { x: 10, y: 90 }], fill: '#00f' }, () => content('triangle'))
  assert.equal(index.hit({ x: 80, y: 80 }).content.title, 'base')
  assert.equal(index.hit({ x: 20, y: 20 }).content.title, 'triangle')
  index.add({ ...base, fill: 'transparent', stroke: '#000', strokeWidth: 4, clip: { x: 10, y: 10, width: 40, height: 80 } }, () => content('border'))
  assert.equal(index.hit({ x: 10, y: 50 }).content.title, 'border')
  assert.equal(index.hit({ x: 50, y: 50 }).content.title, 'triangle')
  assert.equal(index.hit({ x: 90, y: 50 }).content.title, 'base')
})
test('affine command hit uses the inverse and local/scene clipping while singular commands are rejected', () => {
  const index = new DocumentChartHitIndex(frame), matrix = { a: -1, b: .2, c: .35, d: 1, e: 150, f: 60 },
    shape = { kind: 'rect', x: 0, y: 0, width: 80, height: 50, fill: '#f00', matrix, localClip: { x: 0, y: 0, width: 30, height: 50 } }
  index.add(shape, () => content('affine'))
  assert.equal(index.hit(drawingAffinePoint(matrix, 20, 20)).content.title, 'affine')
  assert.equal(index.hit(drawingAffinePoint(matrix, 60, 20)), undefined)
  assert.doesNotThrow(() => index.add({ ...shape, matrix: { ...matrix, a: 0, b: 0 } }, () => content('invalid')))
  assert.equal(index.hit({ x: Number.NaN, y: 0 }), undefined)
})
test('a ring sector leaves its hole and unused half empty, including an exact boundary', () => {
  const index = new DocumentChartHitIndex(frame)
  index.add({ kind: 'sector', center: { x: 100, y: 100 }, inner: 20, outer: 50, start: 0, end: Math.PI }, () => content('ring'))
  assert.equal(index.hit({ x: 100, y: 100 }), undefined); assert.equal(index.hit({ x: 100, y: 70 }), undefined)
  assert.equal(index.hit({ x: 150, y: 100 }).content.title, 'ring'); assert.equal(index.hit({ x: 100, y: 130 }).content.title, 'ring')
})
test('text commands cache fitted ink bounds and inverse rotation before any pointer query', () => {
  const command = { kind: 'text', text: 'Hg字', font: 'italic 24px Arial', x: 150, y: 120, color: '#000', align: 'center', baseline: 'middle', maxWidth: 32, rotation: 90 },
    bounds = measureCanvasTextBounds(command), center = { x: bounds.x + bounds.width / 2, y: bounds.y + bounds.height / 2 }, index = new DocumentChartHitIndex(frame),
    rotated = { x: command.x - (center.y - command.y), y: command.y + center.x - command.x }
  index.add(command, () => content('text'))
  Object.defineProperty(command, 'font', { get() { throw new Error('Text was remeasured during hover') } })
  assert.equal(index.hit(rotated).content.title, 'text')
  assert.equal(index.hit({ x: command.x + 100, y: command.y }), undefined)
  assert.ok(bounds.width <= 40); assert.ok(bounds.height > 0)
})
test('ordinary data hover preserves source display, returns transient geometry and leaves content unchanged', () => {
  const data = source(), chart = input(), before = structuredClone({ data, chart }), prepared = prepareDocumentChartContent(data, chart), command = dataCommand(prepared), hit = prepared.contentAt(commandPoint(command))
  assert.deepEqual(hit.content, { title: 'North', lines: ['Sales: $12.00'] })
  assert.ok(hit.commands.length); assert.ok(hit.commands.every(command => command.drawingOverlay === true))
  assert.deepEqual({ data, chart }, before); assert.equal(prepared.contentAt({ x: 0, y: 0 }).content, undefined)
  assert.ok(prepared.estimatedInteractionBytes > 0)
})

test('content preparation refuses aborted and over-budget frames before any hover result can publish', () => {
  const controller = new AbortController(); controller.abort()
  const data = source(); Object.defineProperty(data, 'categories', { get() { throw new Error('Aborted source was read') } })
  assert.throws(() => prepareDocumentChartContent(data, input(), {}, undefined, { signal: controller.signal }), error => error.code === 'COMPUTE_CANCELLED')
  assert.throws(() => prepareDocumentChartContent(source(), input(), {}, undefined, { memoryBudgetBytes: 1 }), error => error.code === 'COMPUTE_MEMORY_LIMIT')
})

test('content preparation rechecks the owner after memory-reservation callbacks and accounts for retained facts and targets', () => {
  const reservations = [], prepared = prepareDocumentChartContent(source(), input(), {}, undefined, { reserveMemory: bytes => reservations.push(bytes) })
  assert.ok(reservations.length > 1); assert.ok(reservations.at(-1) > reservations[0])
  assert.ok(reservations.at(-1) > prepared.estimatedInteractionBytes)
  let stale = false
  const marker = new Error('Current owner changed while admitting the frame')
  assert.throws(() => prepareDocumentChartContent(source(), input(), {}, undefined, {
    reserveMemory: () => { stale = true }, assertCurrent: () => { if (stale) throw marker },
  }), error => error === marker)
})
test('series hit uses the current line positions and never scans or formats raw values during pointer moves', () => {
  const data = source(), prepared = prepareDocumentChartContent(data, input('line', { series: { 1: { point: { shape: 'none' } } } })),
    segment = prepared.commands.find(command => command.kind === 'line' && chartCanvasCommandElement(command)?.kind === 'mark')
  assert.ok(segment)
  const expected = prepared.contentAt(commandPoint(segment)).content
  assert.ok(expected)
  const fail = () => { throw new Error('Source re-read during hover') }
  data.series[0].values = new Proxy(data.series[0].values, { get: fail }); data.records = new Proxy([], { get: fail })
  for (let index = 0; index < 20; index++) assert.deepEqual(prepared.contentAt(commandPoint(segment)).content, expected)
})
test('compound pie aggregate facts use the displayed aggregate and labels retain their pie author edit target', () => {
  const data = { categories: ['A', 'B', 'C', 'D'], series: [{ field: 1, name: 'Sales', values: [20, 10, 5, 3] }] },
    prepared = prepareDocumentChartContent(data, input('pieOfPie')), aggregate = prepared.commands.find(command => chartCanvasCommandElement(command)?.directEdit?.kind === 'pieAggregateStyle')
  assert.ok(aggregate)
  const point = chartCanvasContentPoint(aggregate), aggregatePoint = prepared.layout.series[0].points.find(item => item.categoryIndex === point.dataIndex)
  assert.ok(aggregatePoint)
  const tooltip = prepared.contentAt(aggregatePoint).content
  assert.equal(tooltip.title, aggregatePoint.category); assert.ok(tooltip.lines.some(line => line.includes(String(aggregatePoint.value))))
  const label = prepared.commands.find(command => command.kind === 'text' && chartCanvasCommandElement(command)?.directEdit?.kind === 'pieStyle')
  assert.ok(label); assert.equal(chartCanvasContentPoint(label).kind, 'point')
})
test.each(['column3D', 'pie3D', 'line3D'])('the %s painter retains face/point identities after depth sorting without identifying axes', type => {
  const prepared = prepareDocumentChartContent(source(), input(type)), marks = prepared.commands.filter(command => chartCanvasContentPoint(command))
  assert.ok(marks.length)
  const hits = marks.map(command => prepared.contentAt(commandPoint(command)).content).filter(Boolean)
  assert.ok(hits.length); assert.ok(hits.every(hit => ['North', 'South'].includes(hit.title) && hit.lines.some(line => /^Sales: \$?(12|24)(\.00)?$/.test(line))))
  assert.ok(marks.every(command => chartCanvasCommandElement(command) === undefined), 'Content metadata must preserve author edit routing')
  assert.equal(chartCanvasCommandElement(prepared.commands[0]), undefined)
})
test('candle and gauge marks preserve actual sample identities and OHLC facts', () => {
  const data = { categories: ['Monday'], series: [{ field: 1, name: 'Price', values: [14] }], candles: [{ categoryIndex: 0, open: 12, high: 18, low: 10, close: 14 }] },
    candles = prepareDocumentChartContent(data, input('candlestick')), candle = dataCommand(candles)
  assert.deepEqual(candles.contentAt(commandPoint(candle)).content.lines, ['开盘: 12', '最高: 18', '最低: 10', '收盘: 14'])
  const gauge = prepareDocumentChartContent(source(), input('gauge')), marker = dataCommand(gauge, 1)
  assert.equal(gauge.contentAt(commandPoint(marker)).content.title, 'South')
  assert.equal(chartCanvasCommandElement(marker), undefined); assert.equal(chartCanvasCommandElement(candle), undefined)
})
test('point and dedicated pie/gauge formats resolve before hover and keep unbounded gauge observations', () => {
  const ordinary = prepareDocumentChartContent(source(), input('column', { series: { 1: { dataPoints: { 0: { label: { format: '0.0' } } } } } }))
  assert.deepEqual(ordinary.contentAt(commandPoint(dataCommand(ordinary))).content.lines, ['Sales: 12.0'])
  const pie = prepareDocumentChartContent(source(), input('pie', { pie: { sliceStyles: { 0: { label: { format: '0.000' } } } } })), point = pie.layout.series[0].points[0]
  assert.deepEqual(pie.contentAt(point).content.lines, ['Sales: 12.000'])
  const data = source(); data.series[0].values[1] = 240
  const gauge = prepareDocumentChartContent(data, input('gauge', { gauge: { max: 100, detail: { format: '0.00' } } })), marker = dataCommand(gauge, 1)
  assert.deepEqual(gauge.contentAt(commandPoint(marker)).content.lines, ['Sales: 240.00'])
})
test('box summary uses five statistics and an outlier retains its original source index and display', () => {
  const data = { categories: ['a', 'b', 'c', 'd', 'e', 'outlier'], series: [{ field: 1, name: 'Samples', values: [1, 2, 3, 4, 5, 100], formattedValues: ['1', '2', '3', '4', '5', '$100.00'] }] },
    statistics = { preparedData: data, boxplots: [{ field: 1, seriesPosition: 0, statistics: { min: 1, q1: 2, median: 3.5, q3: 4.5, max: 5, outliers: [100], outlierSourceIndices: [5] } }] },
    prepared = prepareDocumentChartContent(data, input('boxplot'), {}, statistics), outlier = dataCommand(prepared, 5),
    summary = prepared.commands.find(command => command.kind === 'rect' && chartCanvasCommandElement(command)?.directEdit?.kind === 'seriesStyle')
  assert.deepEqual(prepared.contentAt(commandPoint(outlier)).content, { title: 'outlier', lines: ['Samples: $100.00', '异常值'] })
  assert.deepEqual(prepared.contentAt(commandPoint(summary)).content.lines, ['最小值: 1', '第一四分位数: 2', '中位数: 3.5', '第三四分位数: 4.5', '最大值: 5'])
})
test('Pareto sorted bars and the cumulative line report their distinct derived values', () => {
  const data = { categories: ['Small', 'Large'], series: [{ field: 1, name: 'Sales', values: [2, 8] }] },
    prepared = prepareDocumentChartContent(data, input('pareto')), bar = prepared.commands.find(command => command.kind === 'rect' && chartCanvasCommandElement(command)?.directEdit?.kind === 'paretoStyle'),
    last = prepared.layout.series[1].points.at(-1)
  assert.deepEqual(prepared.contentAt(commandPoint(bar)).content, { title: 'Large', lines: ['Sales: 8'] })
  assert.deepEqual(prepared.contentAt(last).content, { title: 'Small', lines: ['累计百分比: 100%'] })
})
test.each(['treemap', 'sunburst'])('%s residual command reports its owning semantic node and keeps label edit identities independent', type => {
  const fixture = sunburstFixture(), chart = { ...fixture.chart, type }, prepared = prepareDocumentChartContent(fixture.data, chart),
    nodes = type === 'treemap' ? prepared.layout.treemap : prepared.layout.sunburst,
    residualIndex = nodes.findIndex(node => node.renderNode[type === 'treemap' ? 'isTreemapResidual' : 'isSunburstResidual']),
    command = prepared.commands.find(command => { const point = chartCanvasContentPoint(command); return point?.kind === 'hierarchy' && point.layoutIndex === residualIndex && command.kind !== 'text' })
  assert.ok(residualIndex >= 0); assert.ok(command)
  const hit = prepared.contentAt(commandPoint(command)).content
  assert.equal(hit.title, 'South'); assert.ok(hit.lines.includes('自身数值: 3')); assert.ok(hit.lines.includes('子节点合计: 6'))
  assert.equal(chartCanvasCommandElement(command), undefined); assert.ok(!JSON.stringify(hit).includes('residual:'))
})
test('waterfall facts follow Rust source positions, roles and the global synthetic subtotal', () => {
  const data = { categories: ['Start', 'Cost'], series: [{ field: 1, name: 'Profit', values: [12, -4] }] },
    chart = input('waterfall'), statistics = { preparedData: data, waterfallLayout: { stackType: 'arrangement', useSubtotal: true, sourceCategoryCount: 2, seriesFields: [1], cumulative: 8,
      points: [{ seriesPosition: 0, dataPointIndex: 0, categoryIndex: 0, start: 0, end: 12, value: 12, role: 'change', synthetic: false },
        { seriesPosition: 0, dataPointIndex: 1, categoryIndex: 1, start: 12, end: 8, value: -4, role: 'change', synthetic: false },
        { seriesPosition: CHART_WATERFALL_GLOBAL_SERIES, dataPointIndex: 2, categoryIndex: 2, start: 0, end: 8, value: 8, role: 'total', synthetic: true }], connectors: [] } },
    prepared = prepareDocumentChartContent(data, chart, {}, statistics), negative = prepared.commands.find(command => command.kind === 'rect' && chartCanvasCommandElement(command)?.directEdit?.part === 'negative'),
    subtotal = prepared.commands.find(command => command.kind === 'rect' && chartCanvasCommandElement(command)?.directEdit?.part === 'subtotal')
  assert.deepEqual(prepared.contentAt(commandPoint(negative)).content, { title: 'Cost', lines: ['Profit: -4'] })
  assert.deepEqual(prepared.contentAt(commandPoint(subtotal)).content.lines, ['小计: 8'])
})
test('malformed or absent content metadata cannot acquire a current derived identity', () => {
  for (const point of [{ kind: 'point', sourcePosition: -1, dataIndex: 0 }, { kind: 'point', sourcePosition: 0, dataIndex: NaN },
    { kind: 'hierarchy', mode: 'other', layoutIndex: 0 }, { kind: 'hierarchy', mode: 'sunburst', layoutIndex: 1.5 }])
    assert.equal(chartCanvasContentPoint({ kind: 'rect', ...frame, fill: '#fff', chartCanvasContentPoint: point }), undefined)
})
test('hover resolves only the selected physical chart instance and rejects clipping and a covering group member', () => {
  const model = createBlankDocument(), geometry = drawingAffineFromFrame({ left: 70, top: 80, width: 200, height: 100 }, 20),
    object = { ref: { kind: 'chart', id: 'c' }, key: 'page-2-chart', geometry, page: 2, ...frame },
    placement = { ...object, chart: { id: 'c' }, key: object.key, clip: { x: 0, y: 0, width: 400, height: 400 } },
    point = drawingAffinePoint(geometry.matrix, 30, 30)
  const local = documentChartHoverPlacement(model, [object], [placement], object, point).point
  assert.ok(Math.abs(local.x - 30) < 1e-9); assert.ok(Math.abs(local.y - 30) < 1e-9)
  assert.equal(documentChartHoverPlacement(model, [object], [{ ...placement, key: 'other-instance' }], object, point), undefined)
  assert.equal(documentChartHoverPlacement(model, [object], [{ ...placement, clip: { x: 0, y: 0, width: 1, height: 1 } }], object, point), undefined)
  model.drawingState = { version: 1, revision: 0, groups: [{ id: 'g', members: [object.ref, { kind: 'shape', id: 'cover' }], frame: geometry }], rootOrder: [{ kind: 'group', id: 'g' }] }
  const group = { ...object, ref: { kind: 'group', id: 'g' } }, cover = { ...object, ref: { kind: 'shape', id: 'cover' }, key: undefined, groupId: 'g' }
  assert.equal(documentChartHoverPlacement(model, [{ ...object, groupId: 'g' }, cover, group], [placement], group, point), undefined)
})

test('content picking includes nonselectable painted shapes while preserving selectable picking, clipping and real path misses', () => {
  const outline = {}, context = { save: vi.fn(), restore: vi.fn(), setTransform: vi.fn(),
    isPointInPath: vi.fn((_path, x) => x <= 40), isPointInStroke: vi.fn(() => false) },
    shape = { x: 20, y: 30, width: 80, height: 60, layer: 0, geometry: drawingAffineFromFrame({ left: 20, top: 30, width: 80, height: 60 }),
      shape: { id: 'cover', selectable: false, placement: { wrappingStyle: 'inFrontOfText' }, shapeData: { fill: { kind: 'solid' } } } },
    raster = { canvas: { getContext: () => context }, geometry: { paths: [{ fill: 'nonzero', stroke: false, commands: [] }] }, hitPaths: [outline] },
    sources = new Map([['cover', { shape, raster }]])
  assert.equal(documentShapeAtPoint(sources, 40, 50), undefined)
  assert.equal(context.isPointInPath.mock.calls.length, 0)
  assert.equal(documentShapeAtPoint(sources, 40, 50, undefined, false, true), shape)
  assert.equal(context.isPointInPath.mock.calls[0][0], outline)
  assert.equal(documentShapeAtPoint(sources, 90, 50, undefined, false, true), undefined)
  shape.clip = { x: 0, y: 0, width: 1, height: 1 }
  assert.equal(documentShapeAtPoint(sources, 40, 50, undefined, false, true), undefined)
  assert.equal(context.save.mock.calls.length, context.restore.mock.calls.length)
  assert.equal(shape.shape.selectable, false)
})

test('only the addressed physical chart receives hover commands and printing excludes that transient scene', () => {
  const { model, chart, paragraph } = chartFixture(), layout = layoutDocument(model, { measure: text => [...text].length * 7 }),
    placed = documentLayoutCharts(layout)[0], viewport = { width: 1200, height: 1000, scrollLeft: 0, scrollTop: 0, zoom: 135 },
    frame = prepareDocumentChartContent(projectChartRecords(chart.data, documentChartRenderInput(chart)), documentChartRenderInput(chart)),
    hover = frame.contentAt(commandPoint(dataCommand(frame))), options = { selection: collapsedSelection({ blockId: paragraph.id, offset: 0 }),
      focused: false, caretVisible: false, composing: false, images: new Map(), charts: new Map([[chart.id, frame.commands]]),
      chartHover: { key: placed.key, commands: hover.commands } }
  assert.ok(hover.commands.length)
  const overlays = scene => scene.commands.filter(command => command.drawingOverlay === true)
  const current = overlays(sceneFromDocument(model, layout, viewport, options))
  assert.equal(current.length, hover.commands.length)
  assert.ok(current.every(command => command.drawingRef.id === chart.id && command.matrix && command.clip))
  assert.equal(overlays(sceneFromDocument(model, layout, viewport, { ...options, chartHover: { ...options.chartHover, key: 'different-instance' } })).length, 0)
  assert.equal(overlays(sceneFromDocument(model, layout, viewport, { ...options, printing: true })).length, 0)
})
test('the render owner rejects old-user, changed-permission and disposed hover caches without waiting for new work', async () => {
  const { model, chart } = chartFixture()
  let calls = 0
  const spy = vi.spyOn(DocumentChartSettingsComputer.prototype, 'prepare').mockImplementation(async chart => { calls++; return { data: projectChartRecords(chart.data, documentChartRenderInput(chart)), statistics: {} } }),
    owner = new DocumentChartRenderOwner(() => {}, message => { throw new Error(message) }), permission = { documentId: model.id, userId: 'a' }
  onTestFinished(() => { owner.dispose(); spy.mockRestore() })
  owner.sync(model, [chart], permission); await owner.ready()
  const commands = owner.sources().get(chart.id), painted = commands.find(command => chartCanvasCommandElement(command)?.kind === 'dataPoint'), point = commandPoint(painted)
  assert.ok(owner.contentAt(chart.id, point).content)
  permission.userId = 'b'; owner.sync(model, [chart], permission)
  assert.equal(owner.contentAt(chart.id, point), undefined); assert.equal(owner.sources().size, 0)
  await owner.ready(); assert.equal(calls, 2); assert.notEqual(owner.sources().get(chart.id), commands)
  permission.defaultAllow = false
  assert.equal(owner.contentAt(chart.id, point), undefined); assert.equal(owner.sources().size, 0)
  owner.dispose(); assert.equal(owner.contentAt(chart.id, point), undefined)
})

test('a preparation already in flight cannot publish after its permission user changes in place', async () => {
  const { model, chart } = chartFixture(), permission = { documentId: model.id, userId: 'a' }
  let release
  const spy = vi.spyOn(DocumentChartSettingsComputer.prototype, 'prepare').mockImplementation(() => new Promise(resolve => { release = resolve })), errors = [],
    owner = new DocumentChartRenderOwner(() => {}, message => errors.push(message))
  onTestFinished(() => { owner.dispose(); spy.mockRestore() })
  owner.sync(model, [chart], permission); permission.userId = 'b'
  release({ data: projectChartRecords(chart.data, documentChartRenderInput(chart)), statistics: {} })
  await assert.rejects(owner.ready(), /来源已变化/)
  assert.equal(owner.sources().size, 0); assert.equal(owner.contentAt(chart.id, { x: 100, y: 100 }), undefined)
  assert.equal(errors.length, 1)
})

test('the owner evicts older frames before admitting new hover indices instead of permanently rejecting a fitting frame', async () => {
  const { model, chart, paragraph } = chartFixture(), run = createRun(''); setDocumentChartAtom(run, 'other'); paragraph.runs.push(run)
  const other = { ...chart, id: 'other', placement: { ...chart.placement, anchor: { paragraphId: paragraph.id, runId: run.id } } }, errors = [],
    spy = vi.spyOn(DocumentChartSettingsComputer.prototype, 'prepare').mockImplementation(async chart => ({ data: projectChartRecords(chart.data, documentChartRenderInput(chart)), statistics: {} })),
    owner = new DocumentChartRenderOwner(() => {}, message => errors.push(message), 5 * 1024 * 1024)
  model.charts = [chart, other]; onTestFinished(() => { owner.dispose(); spy.mockRestore() })
  owner.sync(model, [chart], { documentId: model.id, userId: 'a' }); await owner.ready()
  assert.ok(owner.sources().has(chart.id))
  owner.sync(model, [chart, other], { documentId: model.id, userId: 'a' })
  await assert.rejects(owner.ready(), /缓存预算/)
  assert.equal(owner.sources().has(chart.id), false); assert.ok(owner.sources().has(other.id))
  assert.ok(owner.estimatedBytes <= 5 * 1024 * 1024); assert.ok(errors.some(message => message.includes('缓存预算')))
})
