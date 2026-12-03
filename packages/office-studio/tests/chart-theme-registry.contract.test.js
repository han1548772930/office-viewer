import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { ChartThemeRegistry } from '../src/features/charts/chart-theme-registry.ts'
import { chartNativeTheme } from '../src/features/charts/chart-native-theme.ts'
import { chartAxisGridLine, chartAxisSplitAreas } from '../src/features/charts/chart-axis-bands.ts'
import { chartEChartsOption } from '../src/features/charts/echarts-option.ts'
import { chartEChartsMarkerStyle } from '../src/features/charts/echarts-style.ts'
import { chartSeriesStyle, chartMarkerBorder, mergeChartOptions, validateChartAxis, validateChartOptions } from '../src/features/charts/chart-options.ts'
import { chartPointStyle } from '../src/features/charts/chart-derived.ts'
import { drawChartData } from '../src/features/charts/chart-draw.ts'
import { resolveChartAreaLineStyle } from '../src/features/charts/chart-line-and-area.ts'

function content() {
  const axis = type => ({ type, name: type, axisLineShow: true, axisLineColor: '#123456', axisTickShow: false,
    axisTickColor: '#234567', axisLabelShow: true, axisLabelColor: '#345678', splitLineShow: true,
    splitLineColor: ['#456789', '#56789a'], splitAreaShow: true, splitAreaColor: ['#6789ab', '#789abc'] })
  return { seriesCnt: '4', backgroundColor: '#ffffff', titleColor: '#112233', subtitleColor: '#223344',
    textColorShow: true, textColor: '#334455', markTextColor: '#445566', color: ['#ff0000', '#00ff00'],
    borderColor: '#556677', borderWidth: '2', visualMapColor: ['#0000ff', '#ff0000'], legendTextColor: '#667788',
    kColor: '#ff0000', kColor0: '#00ff00', kBorderColor: '#aa0000', kBorderColor0: '#00aa00', kBorderWidth: '3',
    lineWidth: '5', symbolSize: '11', symbol: 'emptyTriangle', symbolBorderWidth: '2', lineSmooth: true,
    graphLineWidth: '4', graphLineColor: '#778899', mapLabelColor: '#8899aa', mapLabelColorE: '#99aabb',
    mapBorderColor: '#aabbcc', mapBorderColorE: '#bbccdd', mapBorderWidth: '1', mapBorderWidthE: '2',
    mapAreaColor: '#ccddee', mapAreaColorE: '#ddeeff', axes: ['category', 'value', 'time', 'log'].map(axis), axisSeperateSetting: true,
    toolboxColor: '#123456', toolboxEmphasisColor: '#234567', tooltipAxisColor: '#345678', tooltipAxisWidth: '7',
    timelineLineColor: '#456789', timelineLineWidth: '3', timelineItemColor: '#56789a', timelineItemColorE: '#6789ab',
    timelineCheckColor: '#789abc', timelineCheckBorderColor: '#89abcd', timelineItemBorderWidth: '2',
    timelineControlColor: '#9abcde', timelineControlBorderColor: '#abcdef', timelineControlBorderWidth: '4', timelineLabelColor: '#bcdef0',
    datazoomBackgroundColor: '#123456', datazoomDataColor: '#234567', datazoomFillColor: '#345678', datazoomHandleColor: '#456789',
    datazoomHandleWidth: '80%', datazoomLabelColor: '#56789a' }
}
function fixture(type = 'linePercentStacked') {
  const workbook = createBlankWorkbook(), sheet = workbook.sheets[0]
  for (const [row, values] of [['Region', 'Sales'], ['East', 10], ['West', 20]].entries()) for (const [col, value] of values.entries())
    sheet.cells[`${row}:${col}`] = createCell(row, col, value)
  const chart = { id: 'theme', type, theme: 'all-fields', sheetId: sheet.id, source: { range: { startRow: 0, endRow: 2, startCol: 0, endCol: 1 }, orientation: 'columns' },
    position: { x: 0, y: 0 }, size: { width: 420, height: 280 }, title: 'Sales', legend: { visible: false, position: 'bottom' },
    categoryField: 0, valueFields: [1], xAxis: { scaleType: 'linear' }, yAxis: { scaleType: 'linear' } }
  const registry = new ChartThemeRegistry(); registry.registerTheme('all-fields', { version: 1, themeName: 'all-fields', theme: content() })
  return { workbook, chart, registry }
}

test('native theme adapts all registered component families and numeric string widths without altering the source', () => {
  const source = content(), before = structuredClone(source), theme = chartNativeTheme(source)
  assert.equal(theme.line.lineStyle.width, 5); assert.equal(theme.scatter.itemStyle.borderWidth, 2)
  assert.equal(theme.candlestick.itemStyle.borderWidth, 3); assert.equal(theme.graph.lineStyle.width, 4)
  assert.equal(theme.tooltip.axisPointer.crossStyle.width, 7); assert.deepEqual(theme.categoryAxis.splitLine.lineStyle.color, source.axes[0].splitLineColor)
  assert.deepEqual(theme.logAxis.splitArea.areaStyle.color, source.axes[3].splitAreaColor)
  assert.equal(theme.map.emphasis.itemStyle.borderWidth, 2); assert.equal(theme.geo.itemStyle.areaColor, source.mapAreaColor)
  assert.equal(theme.map.emphasis.itemStyle.areaColor, source.mapAreaColorE)
  assert.equal(theme.toolbox.emphasis.iconStyle.borderColor, source.toolboxEmphasisColor)
  assert.equal(theme.timeline.controlStyle.borderWidth, 4); assert.equal(theme.timeline.checkpointStyle.borderColor, source.timelineCheckBorderColor)
  assert.equal(theme.dataZoom.handleSize, '80%'); assert.equal(theme.dataZoom.dataBackground.areaStyle.color, source.datazoomDataColor)
  assert.deepEqual(source, before)
})

test('every line/area family resolves smoothness, independent markers and guide widths into both adapters', () => {
  for (const type of ['line', 'lineStacked', 'linePercentStacked', 'line3D', 'area', 'areaStacked', 'areaPercentStacked', 'area3D']) {
    const { workbook, chart, registry } = fixture(type), before = structuredClone(chart), resolved = registry.resolve(chart)
    const style = chartSeriesStyle(resolved.chart, 1, 0, resolved.theme.palette)
    assert.equal(style.border.width, 5); assert.equal(chartMarkerBorder(style).width, 2)
    assert.equal(resolveChartAreaLineStyle(resolved.chart), 'smooth'); assert.equal(resolved.chart.options.axisPointer.indicatorLineWidth, 7)
    const native = chartEChartsOption(workbook, resolved.chart, resolved.theme)
    if (native.axisPointer) assert.equal(native.axisPointer.lineStyle.width, 7)
    const data = { categories: ['East', 'West'], series: [{ field: 1, name: 'Sales', values: [10, 20] }] }
    assert.ok(drawChartData(data, resolved.chart, resolved.theme).some(command => command.kind === 'line' && command.width === 2))
    assert.deepEqual(chart, before); registry.dispose()
  }
})

test('authored nested marker and data-point borders inherit separately from the series line', () => {
  const options = mergeChartOptions({ allSeriesStyle: { border: { color: '#ff0000', width: 5 }, point: { border: { width: 2, color: '#00ff00' } } } },
    { series: { 1: { point: { border: { color: '#0000ff' } }, dataPoints: { 0: { border: { width: 4 } } } } } })
  const style = chartSeriesStyle({ options }, 1, 0)
  assert.deepEqual(chartMarkerBorder(style), { color: '#0000ff', width: 2 })
  const point = chartPointStyle(style, 0, 'line')
  assert.equal(chartMarkerBorder(point).width, 4); assert.equal(chartEChartsMarkerStyle(point).borderWidth, 4)
  assert.equal(style.border.width, 5)
  for (const invalid of [{ axisPointer: { indicatorLineWidth: -1 } }, { allSeriesStyle: { point: { border: { width: Infinity } } } }])
    assert.throws(() => validateChartOptions(invalid))
})

test('alternating grid lines and split areas retain explicit overrides, clipping and axis direction', () => {
  const axis = { scaleType: 'linear', gridLine: { colors: ['#ff0000', '#00ff00'] }, splitArea: { visible: true, colors: ['#0000ff', '#ffffff'], opacity: 0.5 } }
  assert.equal(chartAxisGridLine(axis, 1).color, '#00ff00')
  assert.equal(chartAxisGridLine({ ...axis, gridLine: { ...axis.gridLine, color: '#123456' } }, 1).color, '#123456')
  const plot = { x: 10, y: 20, width: 100, height: 60 }, commands = chartAxisSplitAreas(axis, [1, 0.5, 0.5, -1, NaN], plot, 'y')
  assert.deepEqual(commands.map(command => [command.y, command.height, command.clip]), [[20, 30, plot], [50, 30, plot]])
  assert.equal(commands[0].fill, 'rgba(0, 0, 255, 0.5)'); assert.equal(chartAxisSplitAreas({ ...axis, splitArea: { ...axis.splitArea, visible: false } }, [], plot, 'x').length, 0)
  validateChartAxis(axis); assert.throws(() => validateChartAxis({ ...axis, splitArea: { colors: ['invalid color'] } }))
})

test('time and secondary axes resolve their own theme, and the right-axis bands reach both render adapters', () => {
  const { workbook, chart, registry } = fixture('line'), definition = content()
  definition.axes[2].axisLineColor = '#abcdef'; definition.axes[2].splitLineShow = false
  definition.symbol = 'circle'
  registry.registerTheme('all-fields', { version: 1, themeName: 'all-fields', theme: definition })
  workbook.sheets[0].cells['1:0'].value = '2026-01-01'
  workbook.sheets[0].cells['2:0'].value = '2026-01-03'
  chart.options = { mapping: { useDateAxis: true }, series: { 1: { rightAxis: true } } }
  const before = structuredClone(chart), resolved = registry.resolve(chart)
  assert.equal(resolved.chart.xAxis.line.color, '#abcdef'); assert.equal(resolved.chart.xAxis.gridLine.visible, false)
  assert.equal(resolved.chart.options.rightYAxis.line.color, definition.axes[1].axisLineColor)
  const option = chartEChartsOption(workbook, resolved.chart, resolved.theme)
  assert.equal(option.yAxis[1].splitLine.show, true)
  assert.deepEqual(option.yAxis[1].splitArea.areaStyle.color, definition.axes[1].splitAreaColor)
  const canvasChart = { ...resolved.chart, xAxis: { ...resolved.chart.xAxis, splitArea: { visible: false } },
    yAxis: { ...resolved.chart.yAxis, splitArea: { visible: false } }, options: { ...resolved.chart.options, mapping: undefined } }
  const data = { categories: ['East', 'West'], series: [{ field: 1, name: 'Sales', values: [10, 20] }] }
  assert.ok(drawChartData(data, canvasChart, resolved.theme).some(command => command.kind === 'rect' && command.fill === 'rgba(103, 137, 171, 1)'))
  assert.deepEqual(chart, before); registry.dispose()
})

test('projected 3D category, value and depth planes reuse alternating band and grid styles', () => {
  const { chart, registry } = fixture('column3D'), resolved = registry.resolve(chart)
  assert.deepEqual(resolved.chart.options.depthAxis.splitArea.colors, content().axes[0].splitAreaColor)
  const data = { categories: ['East', 'West'], series: [{ field: 1, name: 'Sales', values: [10, 20] }] }
  const commands = drawChartData(data, resolved.chart, resolved.theme)
  assert.ok(commands.some(command => command.kind === 'polygon' && command.fill === 'rgba(103, 137, 171, 1)'))
  assert.ok(commands.some(command => command.kind === 'line' && command.color === 'rgba(86, 120, 154, 1)'))
  const disabled = { ...resolved.chart, xAxis: { ...resolved.chart.xAxis, splitArea: { visible: false } },
    yAxis: { ...resolved.chart.yAxis, splitArea: { visible: false } },
    options: { ...resolved.chart.options, depthAxis: { ...resolved.chart.options.depthAxis, splitArea: { visible: false } } } }
  assert.equal(drawChartData(data, disabled, resolved.theme).some(command => command.kind === 'polygon' && command.fill === 'rgba(103, 137, 171, 1)'), false)
  registry.dispose()
})

test('marker option merging creates no empty border when neither author nor theme supplied one', () => {
  const options = mergeChartOptions({ allSeriesStyle: { point: { size: 7 } } }, { series: { 1: { point: { shape: 'circle' } } } })
  const style = chartSeriesStyle({ options }, 1, 0), point = chartPointStyle(style, 0, 'line')
  assert.equal(Object.hasOwn(options.series[1].point, 'border'), false)
  assert.equal(Object.hasOwn(style.point, 'border'), false); assert.equal(Object.hasOwn(point.point, 'border'), false)
})
