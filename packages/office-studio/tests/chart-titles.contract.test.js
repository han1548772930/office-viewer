import { describe, test, afterAll, beforeAll } from 'vitest'
import assert from 'node:assert/strict'
import { createChartDefinition, updateChartDefinition } from '../src/features/charts/chart-engine.ts'
import { chartEChartsOption, chartGraphics } from '../src/features/charts/echarts-option.ts'
import { drawDerivedChartData } from '../src/features/charts/chart-draw.ts'
import { deriveChartData } from '../src/features/charts/chart-derived.ts'
import { chartPlotFrame, layoutDerivedChartData } from '../src/features/charts/chart-layout.ts'
import { chartTitleControls, chartTitleFontControls, chartAxisControls } from '../src/features/charts/chart-settings-controls.ts'
import { chartTitleCommands, chartTitleFont, chartTitleGeometry, chartTitlePatch } from '../src/features/charts/chart-titles.ts'
import { createChartHeatmapScale } from '../src/features/charts/chart-heatmap.ts'
import { createChartHeatmapLegend } from '../src/features/charts/chart-heatmap-draw.ts'
import { chartAxisTitleCommand, chartAxisTitleFont, chartRectangularAxisTitleCommands } from '../src/features/charts/chart-axis-title.ts'
import { normalizeChartColor } from '../src/features/charts/chart-color.ts'
import { cloneChartDraftConfig } from '../src/features/charts/chart-settings-draft.ts'
import { chartTitleAuthorContextMatches, chartTitleDragLayout, chartTitleGraphicLayouts, chartTitleOutlineCommands, clipChartTitlePolygon, createChartTitleTargets, hitChartTitle } from '../src/features/charts/chart-title-interaction.ts'
import { resolve } from 'node:path'
import { createServer } from 'vite'

describe('titles', () => {
  // Drafts for the later verification phase; no runner or browser has executed.
  const workbook = { sheets: [{ id: 'sheet', cells: {} }] }
  const source = { categories: ['North', 'South'], series: [{ field: 1, name: 'Revenue', values: [4, 7] }, { field: 2, name: 'Costs', values: [2, 3] }] }
  function model(patch = {}) {
    return { id: 'title-chart', sheetId: 'sheet', type: 'line', revision: 0,
      source: { range: { startRow: 0, startCol: 0, endRow: 2, endCol: 2 }, orientation: 'columns' },
      position: { x: 0, y: 0 }, size: { width: 520, height: 360 }, categoryField: 0, valueFields: [1, 2],
      title: 'Main', subtitle: 'Sub', legend: { visible: true, position: 'bottom' },
      xAxis: { scaleType: 'linear' }, yAxis: { scaleType: 'linear' }, ...patch }
  }
  const elements = option => (option.graphic?.elements ?? []).flatMap(function flatten(element) { return element.children ? element.children.flatMap(flatten) : [element] })

  test('title specs preserve explicit clears, detach flat fonts and reject invalid fields before changing a candidate', () => {
    const value = { text: 'New', fontSize: 18, color: '#123456', family: 'Georgia', bold: false, italic: true, position: 'left', alignment: 'right' }
    const patch = chartTitlePatch(value)
    value.family = 'Arial'
    assert.equal(patch.options.titleStyle.family, 'Georgia')
    assert.equal(patch.title, 'New'); assert.equal(Object.hasOwn(patch.options.titleStyle, 'text'), false)
    assert.deepEqual(chartTitlePatch('Text'), { title: 'Text' })
    assert.deepEqual(chartTitlePatch({ text: undefined }), { title: undefined })
    assert.deepEqual(chartTitlePatch(undefined), { title: undefined, options: { titleStyle: undefined } })
    assert.deepEqual(chartTitlePatch(undefined, 'subtitle'), { subtitle: undefined, options: { subtitleStyle: undefined } })
    for (const bad of [null, [], { text: 1 }, { visible: 'yes' }, { position: 'middle' }, { alignment: 'start' }, { family: {} }, { color: '#ggg' }]) assert.throws(() => chartTitlePatch(bad))
    assert.throws(() => chartTitlePatch({ fontSize: 0 }), RangeError)
    assert.throws(() => chartTitlePatch({ position: 'left' }, 'subtitle'), TypeError)
    assert.throws(() => chartTitlePatch('x'.repeat(100_001)), TypeError)
  })

  test('legacy string snapshots support independent object patches and full title clears without erasing subtitle or appearance', () => {
    const legacy = createChartDefinition(workbook, 'sheet', model({ options: { appearance: { font: { family: 'Georgia' } }, titleStyle: { fontSize: 18, color: '#123456' } } }), 'title-chart')
    const before = structuredClone(legacy), moved = updateChartDefinition(workbook, legacy, chartTitlePatch({ position: 'bottom', alignment: 'right' }))
    assert.equal(moved.title, 'Main'); assert.equal(moved.subtitle, 'Sub'); assert.equal(moved.options.titleStyle.fontSize, 18)
    const replaced = updateChartDefinition(workbook, moved, chartTitlePatch('Replacement'))
    assert.equal(replaced.options.titleStyle.position, 'bottom')
    const cleared = updateChartDefinition(workbook, replaced, chartTitlePatch(undefined))
    assert.equal(cleared.title, undefined); assert.equal(cleared.options.titleStyle, undefined); assert.equal(cleared.subtitle, 'Sub')
    assert.equal(cleared.options.appearance.font.family, 'Georgia')
    assert.deepEqual(legacy, before)
  })

  test('all four title positions reserve the matching edge, place the subtitle inward and Hide removes both texts and reservation', () => {
    const bare = chartPlotFrame(model({ title: undefined, subtitle: undefined }), source.series).plot
    for (const position of ['top', 'bottom', 'left', 'right']) {
      const chart = model({ options: { titleStyle: { position, alignment: 'left' }, subtitleStyle: { alignment: 'right' } } })
      const geometry = chartTitleGeometry(chart), frame = chartPlotFrame(chart, source.series), commands = chartTitleCommands(chart, '#334155')
      assert.ok(geometry.bands[position] > 0)
      assert.ok(commands.length >= 2)
      if (position === 'top') { assert.ok(frame.plot.y > bare.y); assert.ok(commands[0].y < commands.at(-1).y) }
      if (position === 'bottom') { assert.ok(frame.plot.height < bare.height); assert.ok(commands[0].y > commands.at(-1).y) }
      if (position === 'left') { assert.ok(frame.plot.x > bare.x); assert.ok(commands[0].x < commands.at(-1).x) }
      if (position === 'right') { assert.ok(frame.plot.width < bare.width); assert.ok(commands[0].x > commands.at(-1).x) }
      assert.ok(commands.every(command => command.clip.width === chart.size.width && Number.isFinite(command.x) && Number.isFinite(command.y)))
    }
    for (const titleStyle of [{ position: 'hide' }, { visible: false, position: 'left' }]) {
      const hidden = model({ options: { titleStyle } })
      assert.deepEqual(chartTitleCommands(hidden, '#334155'), [])
      assert.deepEqual(chartPlotFrame(hidden, source.series).plot, bare)
    }
  })

  test('settings expose inherited fonts, independent resets and restoration from hidden position without writing defaults into authors', () => {
    const chart = model({ options: { appearance: { font: { family: 'Georgia', fontSize: 20, color: '#123456', italic: true } },
      titleStyle: { visible: false, position: 'bottom', alignment: 'right', fontSize: 30 }, subtitleStyle: { alignment: 'left' } } })
    const fontControls = chartTitleFontControls('title'), size = fontControls.find(control => control.key === 'titleStyle.fontSize')
    assert.equal(size.read(chart), 30); size.reset(chart); assert.equal(size.read(chart), 20)
    assert.equal(chart.options.titleStyle.alignment, 'right'); assert.equal(chart.options.titleStyle.visible, false)
    assert.equal(fontControls.find(control => control.key === 'titleStyle.family').read(chart), 'Georgia')
    const controls = chartTitleControls('title'), position = controls.find(control => control.key === 'titleStyle.position')
    assert.equal(position.read(chart), 'hide'); position.write(chart, 'left'); assert.equal(chart.options.titleStyle.visible, true)
    position.reset(chart); assert.equal(chart.options.titleStyle.position, undefined); assert.equal(chart.options.titleStyle.alignment, 'right')
    controls.find(control => control.key === 'title').reset(chart)
    assert.equal(chart.title, undefined); assert.equal(chart.options.titleStyle, undefined); assert.equal(chart.subtitle, 'Sub')
    assert.equal(chart.options.subtitleStyle.alignment, 'left'); assert.equal(chartTitleFont(chart, 'title').family, 'Georgia')
  })

  test('native and shared Canvas title graphics use the same positions and styles, retaining heatmap color scale graphics', () => {
    const chart = model({ options: { titleStyle: { position: 'bottom', alignment: 'left', fontSize: 17, color: '#123456', italic: true }, subtitleStyle: { alignment: 'right' } } })
    const derived = deriveChartData(source, chart, { preparedData: source }), common = drawDerivedChartData(derived, chart).filter(command => command.kind === 'text' && ['Main', 'Sub'].includes(command.text))
    const native = chartEChartsOption(workbook, chart, {}, { preparedData: source }), graphics = elements(native).filter(element => element.type === 'text' && ['Main', 'Sub'].includes(element.style.text))
    assert.equal(native.title, undefined); assert.equal(graphics.length, 2)
    assert.deepEqual(graphics.map(element => [element.style.text, element.x, element.y, element.style.font, element.style.align, element.style.fill]), common.map(command => [command.text, command.x, command.y, command.font, command.align, command.color]))
    const shared = chartEChartsOption(workbook, { ...chart, options: { ...chart.options, allSeriesStyle: { label: { visible: true, position: 'insideEnd' } } } }, {}, { preparedData: source })
    assert.deepEqual(elements(shared).filter(element => element.type === 'text' && ['Main', 'Sub'].includes(element.style.text)).map(element => [element.x, element.y]), graphics.map(element => [element.x, element.y]))
    const heatmap = chartEChartsOption(workbook, { ...chart, type: 'heatmap' }, {}, { preparedData: source })
    assert.equal(elements(heatmap).filter(element => element.type === 'text' && ['Main', 'Sub'].includes(element.style.text)).length, 2)
    assert.ok(elements(heatmap).some(element => element.type === 'rect'))
  })

  test('text layout fits bounded rows without dropping author text, preserves code points and leaves manual plot rectangles exact', () => {
    const chart = model({ title: 'AB', subtitle: undefined, size: { width: 80, height: 50 }, legend: { visible: false, position: 'bottom' }, options: { titleStyle: { position: 'left', fontSize: 10 } } })
    assert.deepEqual(chartTitleGeometry(chart).entries[0].lines, ['A', 'B'])
    const long = { ...chart, title: 'ABC' }
    assert.deepEqual(chartTitleGeometry(long).entries[0].lines, ['A', '…']); assert.equal(long.title, 'ABC')
    const emoji = { ...chart, title: '😀A' }
    assert.deepEqual(chartTitleGeometry(emoji).entries[0].lines, ['😀', 'A'])
    const wrapped = model({ title: 'Long text '.repeat(500), subtitle: undefined, size: { width: 90, height: 70 } })
    const geometry = chartTitleGeometry(wrapped)
    assert.ok(geometry.entries[0].lines.length <= Math.floor((70 - 24) / geometry.entries[0].lineHeight))
    assert.equal(wrapped.title.length, 5000)
    const manual = { ...model(), options: { titleStyle: { position: 'left' }, plotArea: { left: 0.2, top: 0.3, width: 0.5, height: 0.4 } } }
    assert.deepEqual(chartPlotFrame(manual, source.series).plot, { x: 104, y: 108, width: 260, height: 144 })
  })

  test('continuous and piecewise heatmap legends keep bars/hits outside the title band on each matching edge', () => {
    for (const type of ['continuous', 'piecewise']) for (const position of ['top', 'bottom', 'left', 'right']) {
      const chart = model({ type: 'heatmap', legend: { visible: true, position }, options: { titleStyle: { position }, heatmap: { visualMapType: type } } })
      const layout = chartPlotFrame(chart, source.series), bands = chartTitleGeometry(chart).bands
      const scale = createChartHeatmapScale({ min: 0, max: 8 }, ['#ff0000', '#0000ff'], type), legend = createChartHeatmapLegend(chart, layout, scale, '#334155')
      const rectangles = legend.bar ? [legend.bar] : legend.pieces.map(piece => piece.hit)
      assert.ok(rectangles.length > 0)
      for (const rect of rectangles) {
        if (position === 'top') assert.ok(rect.y >= bands.top)
        if (position === 'bottom') assert.ok(rect.y + rect.height <= chart.size.height - bands.bottom)
        if (position === 'left') assert.ok(rect.x >= bands.left)
        if (position === 'right') assert.ok(rect.x + rect.width <= chart.size.width - bands.right)
      }
      assert.equal(legend.frame, layout.frame)
    }
  })
})

describe('axis titles', () => {
  // P12 implementation drafts only. Fixed wke physical-box behavior is static evidence.
  // No runner, browser, build, pixel comparison or Office sample has been executed.
  const source = () => ({ categories: ['A', 'B', 'C'], series: [{ field: 1, name: 'Units', values: [1, 3, 5] }, { field: 2, name: 'Rate', values: [2, 4, 6] }] })
  function model(type = 'line', patch = {}) {
    return { id: 'axis-title-draft', sheetId: 'sheet', type, revision: 0, categoryField: 0, valueFields: [1, 2],
      source: { orientation: 'columns', range: { startRow: 0, startCol: 0, endRow: 3, endCol: 2 } },
      position: { x: 0, y: 0 }, size: { width: 520, height: 360 }, legend: { visible: false, position: 'bottom' },
      xAxis: { scaleType: 'linear', title: 'Category title', titleAlignment: 'start' },
      yAxis: { scaleType: 'linear', title: 'Value title', titleAlignment: 'end' }, ...patch }
  }
  const texts = (option) => (option.graphic?.elements ?? []).flatMap(element => element.type === 'text' ? [element] : element.children?.filter(child => child.type === 'text') ?? [])
  const normalize = command => ({ text: command.text, x: command.x, y: command.y, rotation: -(command.rotation ?? 0) * Math.PI / 180,
    font: command.font, align: command.align, color: command.color, width: command.maxWidth })
  const nativeText = element => ({ text: element.style.text, x: element.x, y: element.y, rotation: element.rotation,
    font: element.style.font, align: element.style.align, color: normalizeChartColor(element.style.fill), width: element.style.width })

  test('physical horizontal start/end anchors ignore axis reversal and preserve either endpoint input order', () => {
    const chart = model(), first = { x: 30, y: 200 }, last = { x: 230, y: 200 }
    for (const [alignment, x, align] of [['start', 30, 'left'], ['center', 130, 'center'], ['end', 230, 'right']]) {
      const axis = { title: 'Physical', titleAlignment: alignment }, before = structuredClone(axis)
      const ordinary = chartAxisTitleCommand(chart, axis, first, last, 'navy')
      assert.deepEqual([ordinary.x, ordinary.y, ordinary.align, ordinary.maxWidth], [x, 200, align, 200])
      assert.deepEqual(chartAxisTitleCommand(chart, { ...axis, reverse: true }, first, last, 'navy'), ordinary)
      assert.deepEqual(chartAxisTitleCommand(chart, axis, last, first, 'navy'), ordinary)
      assert.deepEqual(axis, before)
    }
  })

  test('vertical start/end are top/bottom and rotated glyph alignment keeps text within the physical span', () => {
    const chart = model(), bottom = { x: 20, y: 200 }, top = { x: 20, y: 30 }
    for (const [rotation, startAlign, endAlign] of [[-90, 'right', 'left'], [90, 'left', 'right']]) {
      const start = chartAxisTitleCommand(chart, { title: 'Vertical', titleAlignment: 'start', reverse: true }, bottom, top, 'black', rotation)
      const end = chartAxisTitleCommand(chart, { title: 'Vertical', titleAlignment: 'end' }, bottom, top, 'black', rotation)
      assert.deepEqual([start.x, start.y, start.align, start.maxWidth], [20, 30, startAlign, 170])
      assert.deepEqual([end.x, end.y, end.align, end.maxWidth], [20, 200, endAlign, 170])
    }
  })

  test('rectangular titles bind horizontal Bar category/value/top-secondary to their real edges and omit inactive secondary axes', () => {
    const chart = model('bar-horizontal', { options: { rightYAxis: { scaleType: 'linear', title: 'Top rate', titleAlignment: 'end' } } })
    const layout = { frame: { x: 0, y: 0, width: 520, height: 360 }, plot: { x: 90, y: 90, width: 350, height: 160 }, horizontal: true, rightMin: 0, rightMax: 10 }
    const commands = chartRectangularAxisTitleCommands(chart, layout, '#64748b'), titles = Object.fromEntries(commands.map(command => [command.text, command]))
    assert.equal(titles['Category title'].y, layout.plot.y)
    assert.equal(titles['Category title'].rotation, -90)
    assert.equal(titles['Value title'].x, layout.plot.x + layout.plot.width)
    assert.equal(titles['Value title'].rotation, 0)
    assert.equal(titles['Top rate'].x, layout.plot.x + layout.plot.width)
    assert.ok(titles['Top rate'].y < layout.plot.y)
    assert.equal(titles['Top rate'].rotation, 0)
    assert.equal(chartRectangularAxisTitleCommands(chart, { ...layout, rightMin: undefined, rightMax: undefined }, 'black').length, 2)
  })

  test('title font inheritance, empty titles and default 12px preserve author fields and exact manual plot spans', () => {
    const chart = model('line', { options: { appearance: { font: { family: 'Aptos', fontSize: 18, color: 'purple', bold: true } } },
      xAxis: { scaleType: 'linear', title: 'Inherited', titleAlignment: 'end', titleStyle: { family: undefined, fontSize: 22, italic: true } } })
    const before = structuredClone(chart), layout = { frame: { x: 100, y: 70, width: 520, height: 360 }, plot: { x: 140, y: 130, width: 260, height: 180 } }
    assert.deepEqual(chartAxisTitleFont(chart, chart.xAxis), { family: 'Aptos', fontSize: 22, color: 'purple', bold: true, italic: true })
    const title = chartRectangularAxisTitleCommands(chart, layout, 'black').find(command => command.text === 'Inherited')
    assert.equal(title.x, 400); assert.equal(title.maxWidth, 260)
    assert.equal(title.font, 'italic 600 22px Aptos'); assert.equal(title.color, 'purple')
    assert.match(chartAxisTitleCommand(model(), { title: 'Default' }, { x: 0, y: 0 }, { x: 200, y: 0 }, 'black').font, /12px/)
    assert.equal(chartAxisTitleCommand(chart, { title: '' }, { x: 0, y: 0 }, { x: 200, y: 0 }, 'black'), undefined)
    assert.deepEqual(chart, before)
  })

  test('native Cartesian content and common Canvas share physical title geometry and never emit native axis names', () => {
    for (const type of ['line', 'bar-horizontal', 'scatter', 'bubble', 'boxplot', 'radar', 'heatmap']) {
      const values = source(), chart = model(type, { options: { appearance: { font: { family: 'Georgia', fontSize: 16 } } } })
      if (type === 'scatter' || type === 'bubble') for (const series of values.series) series.xValues = [1, 2, 3]
      if (type === 'bubble') for (const series of values.series) series.sizeValues = [1, 1, 1]
      const before = structuredClone(chart), derived = deriveChartData(values, chart, { preparedData: values })
      const commands = drawDerivedChartData(derived, chart), option = chartEChartsOption({ sheets: [] }, chart, {}, { preparedData: values })
      const titleText = texts(option).filter(element => element.style.text === 'Category title' || element.style.text === 'Value title')
      const canvasTitles = commands.filter(command => command.kind === 'text' && (command.text === 'Category title' || command.text === 'Value title'))
      assert.equal(titleText.length, 2, type)
      assert.deepEqual(titleText.map(nativeText), canvasTitles.map(normalize), type)
      for (const axis of [option.xAxis, option.yAxis].flat().filter(Boolean)) assert.equal(axis.name, undefined, type)
      assert.equal(titleText.every(element => element.style.overflow === 'truncate'), true)
      assert.deepEqual(chart, before)
    }
  })

  test('Heatmap legends survive title appending, and reversing data axes leaves native title anchors unchanged', () => {
    const values = source(), chart = model('heatmap', { legend: { visible: true, position: 'bottom' } })
    const option = chartEChartsOption({ sheets: [] }, chart, {}, { preparedData: values })
    assert.ok(option.graphic.elements.some(element => element.id.startsWith(chart.id + ':heatmap-legend')))
    assert.ok(option.graphic.elements.some(element => element.id.startsWith(chart.id + ':axis-titles')))
    const titleText = texts(option).filter(element => element.id.startsWith(chart.id + ':axis-titles')).map(nativeText)
    chart.xAxis.reverse = true; chart.yAxis.reverse = true
    const reverse = chartEChartsOption({ sheets: [] }, chart, {}, { preparedData: values })
    assert.deepEqual(texts(reverse).filter(element => element.id.startsWith(chart.id + ':axis-titles')).map(nativeText), titleText)
    const layout = layoutDerivedChartData(deriveChartData(values, chart, { preparedData: values }), chart)
    assert.equal(titleText.find(element => element.text === 'Category title').x, layout.plot.x)
    assert.equal(titleText.find(element => element.text === 'Value title').y, layout.plot.y + layout.plot.height)
  })

  test('title controls expose inherited font and seven real resets while preserving unrelated axis fields and draft isolation', () => {
    const original = model('line', { options: { appearance: { font: { family: 'Georgia', fontSize: 18, bold: true } } },
      yAxis: { scaleType: 'linear', min: 1, max: 20, reverse: true, title: 'Units', titleAlignment: 'start', titleStyle: { fontSize: 24, italic: true } } })
    const before = structuredClone(original), draft = cloneChartDraftConfig(original), controls = chartAxisControls('yAxis')
    const title = controls.find(control => control.key === 'yAxis.title'), size = controls.find(control => control.key === 'yAxis.titleStyle.fontSize')
    const fields = controls.filter(control => control.key === 'yAxis.title' || control.key === 'yAxis.titleAlignment' || control.key.startsWith('yAxis.titleStyle.'))
    assert.equal(fields.length, 7); assert.equal(fields.every(control => typeof control.reset === 'function'), true)
    assert.equal(size.read(draft), 24); size.reset(draft); assert.equal(size.read(draft), 18)
    assert.equal(size.canReset(draft), false)
    assert.equal(controls.find(control => control.key === 'yAxis.titleStyle.family').read(draft), 'Georgia')
    title.reset(draft)
    assert.deepEqual(draft.yAxis, { scaleType: 'linear', min: 1, max: 20, reverse: true, title: undefined, titleStyle: undefined, titleAlignment: undefined })
    assert.equal(title.canReset(draft), false)
    assert.equal(size.read(model()), 12)
    assert.deepEqual(original, before)
  })
})

describe('title interaction', () => {
  // Drafts only. No runner, type checker, browser or benchmark has executed.
  const workbook = { sheets: [{ id: 'sheet', cells: {} }] }
  const source = { categories: ['A', 'B'], series: [{ field: 1, name: 'Main', values: [4, 7] }] }
  function model(options = {}) {
    return { id: 'chart', sheetId: 'sheet', type: 'line', revision: 0, title: 'Main', subtitle: 'Sub', categoryField: 0, valueFields: [1],
      source: { range: { startRow: 0, startCol: 0, endRow: 2, endCol: 1 }, orientation: 'columns' },
      position: { x: 0, y: 0 }, size: { width: 400, height: 300 }, legend: { visible: true, position: 'bottom' },
      xAxis: { scaleType: 'linear' }, yAxis: { scaleType: 'linear' }, options }
  }
  const rect = { x: 0, y: 0, width: 100, height: 100 }
  function layout(kind = 'title', patch = {}) { return { kind, lineIndex: 0, anchor: { x: 40, y: 20 }, clip: rect, manual: false, vertical: false, alignment: 'center', ...patch } }

  test('manual anchors detach from public title specs and invalid pairs/rotation reject before changing the chart', () => {
    const spec = { manualLayout: { left: 0.2, top: 0.3 }, rotate: 30, text: 'Authored' }, patch = chartTitlePatch(spec)
    spec.manualLayout.left = 0.9
    assert.deepEqual(patch.options.titleStyle.manualLayout, { left: 0.2, top: 0.3 })
    const before = model()
    for (const value of [{ manualLayout: { left: 0.2 } }, { manualLayout: null }, { manualLayout: { left: -0.1, top: 0.2 } },
      { manualLayout: { left: 0.2, top: Infinity } }, { manualLayout: { left: NaN, top: 0.2 } }, { manualLayout: { left: 0.2, top: 1.1 } }, { rotate: 361 }, { rotate: -361 }, { rotate: '30' }]) {
      assert.throws(() => chartTitlePatch(value)); assert.deepEqual(before, model())
    }
    assert.equal(chartTitlePatch({ rotate: -360 }, 'subtitle').options.subtitleStyle.rotate, -360)
  })

  test('restoring automatic position clears only the selected manual anchor and preserves rotation, text, fonts and the other title', () => {
    const original = model({ titleStyle: { manualLayout: { left: 0.1, top: 0.2 }, rotate: 30, fontSize: 20, color: '#123456' },
      subtitleStyle: { manualLayout: { left: 0.3, top: 0.4 }, rotate: -15 } })
    const restored = updateChartDefinition(workbook, original, chartTitlePatch({ manualLayout: undefined }))
    assert.equal(restored.options.titleStyle.manualLayout, undefined)
    assert.equal(restored.options.titleStyle.rotate, 30); assert.equal(restored.options.titleStyle.fontSize, 20); assert.equal(restored.title, 'Main')
    assert.deepEqual(restored.options.subtitleStyle, original.options.subtitleStyle)
    assert.deepEqual(original.options.titleStyle.manualLayout, { left: 0.1, top: 0.2 })
  })

  test('manual titles stop reserving automatic bands, use normalized anchors and retain unwrapped author text behind the chart clip', () => {
    const chart = model({ titleStyle: { manualLayout: { left: 0.2, top: 0.3 }, alignment: 'right' }, subtitleStyle: { manualLayout: { left: 0.3, top: 0.4 } } })
    chart.title = 'Long horizontal title '.repeat(50)
    assert.deepEqual(chartTitleGeometry(chart).bands, { top: 0, bottom: 0, left: 0, right: 0 })
    const commands = chartTitleCommands(chart, '#334155'), title = commands.find(command => command.chartTitle.kind === 'title')
    assert.equal(title.text, chart.title); assert.equal(title.maxWidth, undefined); assert.equal(title.align, 'left')
    assert.deepEqual(title.chartTitle.anchor, { x: 80, y: 90 }); assert.deepEqual(title.clip, { x: 0, y: 0, width: 400, height: 300 })
    const oneAutomatic = model({ titleStyle: { manualLayout: { left: 0.2, top: 0.3 } } })
    assert.ok(chartTitleGeometry(oneAutomatic).bands.top > 0)
  })

  test('rotated multiline titles share the same group anchor, clockwise geometry and tagged stable graphics on native/shared paths', () => {
    const chart = model({ titleStyle: { manualLayout: { left: 0.2, top: 0.3 }, rotate: 90, fontSize: 16 } }); chart.title = 'One\nTwo'
    const commands = chartTitleCommands(chart, '#334155').filter(command => command.chartTitle.kind === 'title')
    assert.equal(commands.length, 2); assert.ok(commands[1].x < commands[0].x); assert.ok(Math.abs(commands[0].y - commands[1].y) < 1e-8)
    assert.deepEqual(commands[0].chartTitle.anchor, commands[1].chartTitle.anchor)
    const graphics = chartGraphics(commands, chart.id).flatMap(element => element.children ?? [element])
    assert.equal(new Set(graphics.map(element => element.id)).size, 2)
    assert.ok(graphics.every(element => element.info.chartElementHit.kind === 'title' && element.silent === false))
    assert.ok(graphics.every(element => Math.abs(element.rotation + Math.PI / 2) < 1e-8))
    const native = chartEChartsOption(workbook, chart, {}, { preparedData: source })
    const shared = chartEChartsOption(workbook, { ...chart, options: { ...chart.options, allSeriesStyle: { label: { visible: true, position: 'insideEnd' } } } }, {}, { preparedData: source })
    for (const option of [native, shared]) {
      const targets = [...chartTitleGraphicLayouts(option.graphic.elements).values()]
      assert.equal(targets.filter(target => target.kind === 'title').length, 2); assert.equal(targets.filter(target => target.kind === 'subtitle').length, 1)
    }
  })

  test('graphic metadata rejects malformed targets and never identifies series/axis text merely because it equals the title', () => {
    const valid = layout(), metadata = chartTitleGraphicLayouts([{ id: 'clip', children: [{ id: 'title-0', type: 'text', info: { chartTitle: valid } }] },
      { id: 'series-label', type: 'text', style: { text: 'Main' } }, { id: 'invalid', info: { chartTitle: { ...valid, anchor: { x: NaN, y: 0 } } } },
      { id: 'axis', info: { chartTitle: { ...valid, kind: 'axis-title' } } }])
    assert.deepEqual([...metadata.keys()], ['title-0'])
    valid.anchor.x = 99; assert.equal(metadata.get('title-0').anchor.x, 40)
  })

  test('clipped transformed polygons hit glyph slots, exclude bounding-box corners/outside charts and resolve subtitle overlap last', () => {
    const polygon = [{ x: 50, y: -10 }, { x: 110, y: 50 }, { x: 50, y: 110 }, { x: -10, y: 50 }]
    const clipped = clipChartTitlePolygon(polygon, rect)
    assert.ok(clipped.every(point => point.x >= 0 && point.x <= 100 && point.y >= 0 && point.y <= 100))
    const targets = createChartTitleTargets([{ layout: layout(), polygon, leading: { x: -10, y: 0 } }, { layout: layout('subtitle'), polygon }])
    assert.equal(hitChartTitle(targets, { x: 50, y: 50 }).kind, 'subtitle')
    assert.equal(hitChartTitle(targets.slice(0, 1), { x: 50, y: 0 }).kind, 'title')
    assert.equal(hitChartTitle(targets, { x: 0, y: 0 }), undefined); assert.equal(hitChartTitle(targets, { x: 101, y: 50 }), undefined)
    assert.equal(hitChartTitle(targets, { x: NaN, y: 0 }), undefined)
    assert.deepEqual(targets[0].anchor, { x: 30, y: 20 })
  })

  test('outline geometry and normalized dragging use measured anchors without changing source targets or creating a model mutation', () => {
    const target = createChartTitleTargets([{ layout: layout('title', { manual: true }), polygon: [{ x: 30, y: 20 }, { x: 50, y: 20 }, { x: 50, y: 40 }, { x: 30, y: 40 }] }])[0]
    const before = structuredClone(target), commands = chartTitleOutlineCommands(target, { x: 200, y: 300 }, '#1677ff', 1.5)
    assert.equal(commands.length, 4); assert.deepEqual(commands[0].clip, { x: 200, y: 300, width: 100, height: 100 })
    assert.equal(commands[0].x1, 230); assert.equal(commands[0].y1, 320)
    assert.deepEqual(chartTitleDragLayout(target, { width: 100, height: 100 }, { x: 20, y: 10 }), { left: 0.6, top: 0.3 })
    assert.deepEqual(chartTitleDragLayout(target, { width: 100, height: 100 }, { x: 200, y: -100 }), { left: 1, top: 0 })
    assert.throws(() => chartTitleDragLayout(target, { width: 0, height: 100 }, { x: 0, y: 0 }), RangeError)
    assert.deepEqual(target, before)
  })

  test('author edits are rejected after owner/workbook/sheet/chart/revision/snapshot changes, even when chart IDs are reused', () => {
    const owner = {}, context = { owner, workbookId: 'book', sheetId: 'sheet', chartId: 'chart', revision: 4, snapshot: JSON.stringify(model()) }
    assert.equal(chartTitleAuthorContextMatches(context, { ...context }), true)
    for (const patch of [{ owner: {} }, { workbookId: 'other' }, { sheetId: 'other' }, { chartId: 'other' }, { revision: 5 }, { snapshot: 'changed' }])
      assert.equal(chartTitleAuthorContextMatches(context, { ...context, ...patch }), false)
    assert.equal(chartTitleAuthorContextMatches(context, undefined), false)
  })
})

describe('titles facade', () => {
  // Draft only; the later run requires the normal OfficeStudio/WASM platform.
  let server, api
  beforeAll(async () => {
    server = await createServer({ configFile: resolve(process.cwd(), 'vite.config.ts'), root: process.cwd(), server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
    api = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
  })
  afterAll(async () => { await server?.close() })
  function setup() {
    const studio = new api.OfficeStudio(), facade = api.FOffice.newAPI(studio), workbook = facade.getActiveWorkbook(), sheet = workbook.getActiveSheet()
    sheet.getRange('A1:C3').setValues([['Region', 'Revenue', 'Costs'], ['North', 7, 3], ['South', 4, 2]])
    return { studio, facade, workbook, sheet, builder: sheet.newChart('line').setSource('A1:C3').setCategoryField(0).setValueFields([1, 2]) }
  }

  test('fixed title/alignment enum names, object/font detachment, string compatibility and independent clears share the builder', () => {
    const { studio, facade, builder } = setup()
    try {
      assert.equal(facade.Enum.ChartTitlePositionEnum, api.ChartTitlePositions)
      assert.equal(facade.Enum.ChartLabelAlignEnum, api.ChartTextAlignments)
      const spec = { text: 'Main', fontSize: 18, family: 'Georgia', position: facade.Enum.ChartTitlePositionEnum.Left, alignment: facade.Enum.ChartLabelAlignEnum.Right }
      assert.equal(builder.setTitle(spec), builder); spec.family = 'Arial'
      builder.setSubtitle({ text: 'Sub', fontSize: 12, alignment: 'left' })
      builder.setTitle('Legacy replacement')
      assert.equal(builder.build().title, 'Legacy replacement'); assert.equal(builder.build().options.titleStyle.family, 'Georgia')
      const before = builder.build()
      assert.throws(() => builder.setTitle({ position: 'middle' }), TypeError); assert.deepEqual(builder.build(), before)
      assert.equal(builder.clearTitle(), builder); assert.equal(builder.build().title, undefined); assert.equal(builder.build().options.titleStyle, undefined)
      assert.equal(builder.build().subtitle, 'Sub'); assert.equal(builder.build().options.subtitleStyle.alignment, 'left')
      assert.equal(builder.clearSubtitle(), builder); assert.equal(builder.build().subtitle, undefined); assert.equal(builder.build().options.subtitleStyle, undefined)
    } finally { studio.dispose() }
  })

  test('live titles use one content commit, undo/redo and internal JSON reopening preserve authored position/alignment/font and clear semantics', async () => {
    const { studio, workbook, sheet, builder } = setup()
    let reopened
    try {
      const chart = await sheet.insertChart(builder.setTitle('Legacy').setSubtitle('Sub').build()), initial = chart.getInfo()
      await chart.setTitle({ text: 'Moved', position: 'bottom', alignment: 'right', fontSize: 19, color: '#123456' })
      const authored = chart.getInfo()
      assert.equal(authored.title, 'Moved'); assert.equal(authored.options.titleStyle.position, 'bottom')
      workbook.undo(); assert.deepEqual(chart.getInfo(), initial); workbook.redo(); assert.deepEqual(chart.getInfo(), authored)
      const saved = JSON.parse(JSON.stringify(workbook.save()))
      reopened = new api.OfficeStudio({ workbook: saved })
      const again = api.FOffice.newAPI(reopened).getActiveWorkbook().getActiveSheet().getChart(chart.getChartId())
      assert.deepEqual(again.getInfo().options.titleStyle, authored.options.titleStyle); assert.equal(again.getInfo().title, 'Moved')
      await chart.clearTitle(); const cleared = chart.getInfo()
      assert.equal(cleared.title, undefined); assert.equal(cleared.options.titleStyle, undefined); assert.equal(cleared.subtitle, 'Sub')
      workbook.undo(); assert.deepEqual(chart.getInfo(), authored); workbook.redo(); assert.deepEqual(chart.getInfo(), cleared)
    } finally { reopened?.dispose(); studio.dispose() }
  })

  test('invalid live title configuration rejects before content revision/history change and keeps the prior view author', async () => {
    const { studio, workbook, sheet, builder } = setup()
    try {
      const chart = await sheet.insertChart(builder.setTitle('Before').build()), before = chart.getInfo(), revision = studio.getWorkbookRevision(workbook.getId())
      assert.equal(await chart.setTitle({}), chart); assert.equal(await chart.setSubtitle({}), chart)
      await assert.rejects(chart.setTitle({ visible: 'yes' }), TypeError)
      await assert.rejects(chart.setSubtitle({ fontSize: -1 }), RangeError)
      assert.deepEqual(chart.getInfo(), before); assert.equal(studio.getWorkbookRevision(workbook.getId()), revision)
    } finally { studio.dispose() }
  })

  test('public title/subtitle objects retain detached manual anchors and rotations and restore automatic layout independently', () => {
    const { studio, builder } = setup()
    try {
      const spec = { text: 'Main', manualLayout: { left: 0.2, top: 0.3 }, rotate: 30, fontSize: 18 }
      builder.setTitle(spec).setSubtitle({ text: 'Sub', manualLayout: { left: 0.3, top: 0.4 }, rotate: -15 })
      spec.manualLayout.left = 0.8
      assert.deepEqual(builder.build().options.titleStyle.manualLayout, { left: 0.2, top: 0.3 })
      const before = builder.build()
      assert.throws(() => builder.setTitle({ manualLayout: { left: 0.2 } }), RangeError)
      assert.throws(() => builder.setSubtitle({ rotate: 361 }), RangeError)
      assert.deepEqual(builder.build(), before)
      builder.setTitle({ manualLayout: undefined })
      assert.equal(builder.build().options.titleStyle.manualLayout, undefined); assert.equal(builder.build().options.titleStyle.rotate, 30)
      assert.deepEqual(builder.build().options.subtitleStyle, before.options.subtitleStyle)
    } finally { studio.dispose() }
  })

  test('one title author patch commits text/manual anchor/rotation together and undo/redo/JSON reopening preserve the complete style', async () => {
    const { studio, workbook, sheet, builder } = setup()
    let reopened
    try {
      const chart = await sheet.insertChart(builder.setTitle('Before').setSubtitle({ text: 'Sub', rotate: -15 }).build())
      const before = chart.getInfo(), revision = studio.getWorkbookRevision(workbook.getId())
      await chart.setTitle({ text: 'Moved', manualLayout: { left: 0.2, top: 0.3 }, rotate: 30, fontSize: 18 })
      const authored = chart.getInfo()
      assert.equal(studio.getWorkbookRevision(workbook.getId()), revision + 1)
      workbook.undo(); assert.deepEqual(chart.getInfo(), before); workbook.redo(); assert.deepEqual(chart.getInfo(), authored)
      const saved = JSON.parse(JSON.stringify(workbook.save()))
      reopened = new api.OfficeStudio({ workbook: saved })
      const again = api.FOffice.newAPI(reopened).getActiveWorkbook().getActiveSheet().getChartById(chart.getChartId())
      assert.deepEqual(again.getInfo().options.titleStyle, authored.options.titleStyle)
      await chart.setTitle({ manualLayout: undefined })
      const automatic = chart.getInfo()
      assert.equal(automatic.options.titleStyle.manualLayout, undefined); assert.equal(automatic.options.titleStyle.rotate, 30)
      assert.equal(automatic.title, 'Moved'); assert.deepEqual(automatic.options.subtitleStyle, authored.options.subtitleStyle)
      workbook.undo(); assert.deepEqual(chart.getInfo(), authored); workbook.redo(); assert.deepEqual(chart.getInfo(), automatic)
    } finally { reopened?.dispose(); studio.dispose() }
  })
})
