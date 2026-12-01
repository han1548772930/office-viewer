import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankSheet } from '../../src/domain/model.ts'
import { composeSpreadsheetScene, createSpreadsheetScene, createSpreadsheetSceneLayers } from '../../src/rendering/spreadsheet/scene.ts'
import { SpreadsheetGeometry } from '../../src/rendering/spreadsheet/layout.ts'

test('chart scene commands use the same worksheet zoom and scroll transform as cells', () => {
  const sheet = createBlankSheet()
  sheet.rowCount = 30
  sheet.columnCount = 12
  const viewport = { width: 600, height: 400, scrollLeft: 30, scrollTop: 40, zoom: 1.5 }
  const geometry = new SpreadsheetGeometry({
    ...sheet,
    cells: {},
    merges: [],
    freeze: { rows: 0, columns: 0 },
  })
  const scene = createSpreadsheetScene(geometry, viewport, {
    activeCell: 'A1',
    selectedCells: [],
    overlayCommands: [
      { kind: 'rect', x: 100, y: 80, width: 200, height: 120, fill: '#fff', stroke: '#333' },
      { kind: 'text', x: 120, y: 100, text: 'Revenue', font: '12px Arial', color: '#222' },
    ],
  })

  const chartRect = scene.commands.find(command => command.kind === 'rect' && command.fill === '#fff')
  const chartTitle = scene.commands.find(command => command.kind === 'text' && command.text === 'Revenue')
  const origin = geometry.cellRect(0, 0, viewport, false)
  assert.deepEqual({ x: chartRect.x, y: chartRect.y, width: chartRect.width, height: chartRect.height }, {
    x: origin.x + (100 - 44) * viewport.zoom,
    y: origin.y + (80 - 26) * viewport.zoom,
    width: 300, height: 180,
  })
  assert.equal(chartTitle.x - chartRect.x, 30)
  assert.equal(chartTitle.y - chartRect.y, 30)
  assert.equal(chartTitle.font, '18px Arial')
  assert.ok(scene.commands.indexOf(chartRect) < scene.commands.findIndex(command => command.kind === 'rect' && command.x === 0 && command.y === 0 && command.height === 26))
})

test('moving chart frames reuses cell layout and hyperlink hits without scanning the worksheet again', () => {
  const sheet = createBlankSheet(), viewport = { width: 600, height: 400, scrollLeft: 30, scrollTop: 40, zoom: 1.5 }
  let scans = 0, forbidScan = false
  const cells = new Proxy({ A1: { value: 'Retained cell', rawValue: 12 } }, {
    ownKeys(target) { scans++; assert.equal(forbidScan, false, 'drawing placement must not enumerate cells'); return Reflect.ownKeys(target) },
  })
  const geometry = new SpreadsheetGeometry({ ...sheet, rowCount: 30, columnCount: 12, cells, merges: [], freeze: { rows: 0, columns: 0 } })
  const options = { activeCell: 'A1', selectedCells: [], canViewCell: () => true }
  const layers = createSpreadsheetSceneLayers(geometry, viewport, options), before = [...layers.commands], initialScans = scans
  const source = {}, chart = { kind: 'image', drawingRef: { kind: 'chart', id: 'c' }, source, sourceVersion: 4, x: 100, y: 80, width: 200, height: 120 }
  assert.deepEqual(composeSpreadsheetScene(layers, geometry, viewport, { overlayCommands: [chart] }),
    createSpreadsheetScene(geometry, viewport, { ...options, overlayCommands: [chart] }))
  const scansBeforeMove = scans
  forbidScan = true
  for (let step = 1; step <= 20; step++) {
    const scene = composeSpreadsheetScene(layers, geometry, viewport, { overlayCommands: [{ ...chart, x: chart.x + step }] })
    const image = scene.commands.find(command => command.drawingRef?.id === 'c')
    assert.equal(image.source, source); assert.equal(image.sourceVersion, 4)
    assert.equal(scene.hyperlinkHits, layers.hyperlinkHits)
    assert.equal(scene.commands[layers.drawingOffset - 1], before[layers.drawingOffset - 1])
    assert.equal(scene.commands[layers.drawingOffset + 1], before[layers.drawingOffset])
    assert.notEqual(scene.commands, layers.commands)
  }
  assert.ok(initialScans > 0); assert.equal(scans, scansBeforeMove); assert.deepEqual(layers.commands, before)
})

test('retained chart composition preserves four frozen panes, mixed drawing order, presence and watermark', () => {
  const sheet = createBlankSheet(), viewport = { width: 600, height: 400, scrollLeft: 30, scrollTop: 40, zoom: 1.5 }
  const geometry = new SpreadsheetGeometry({ ...sheet, rowCount: 30, columnCount: 12, cells: {}, merges: [], freeze: { rows: 2, columns: 2 } })
  const source = {}, watermark = {}, options = { activeCell: 'A1', selectedCells: [], watermarkImageSource: watermark }
  const chart = { kind: 'image', drawingRef: { kind: 'chart', id: 'c' }, source, sourceVersion: 7, x: 0, y: 0, width: 240, height: 140,
    matrix: { a: -1, b: 0.2, c: 0.3, d: 1, e: 350, f: 160 } }
  const shape = { kind: 'rect', drawingRef: { kind: 'shape', id: 's' }, x: 80, y: 70, width: 200, height: 100, fill: '#fedcba' }
  const drawing = { overlayCommands: [chart, shape], drawingOrder: [shape.drawingRef, chart.drawingRef] }
  const layers = createSpreadsheetSceneLayers(geometry, viewport, options)
  const scene = composeSpreadsheetScene(layers, geometry, viewport, drawing)
  assert.deepEqual(scene, createSpreadsheetScene(geometry, viewport, { ...options, ...drawing }))
  const charts = scene.commands.filter(command => command.drawingRef?.id === 'c')
  assert.equal(charts.length, 4)
  assert.equal(new Set(charts.map(command => `${command.matrix.e}:${command.matrix.f}`)).size, 4)
  assert.ok(charts.every(command => command.clip.width > 0 && command.clip.height > 0 && command.source === source && command.sourceVersion === 7))
  const lastShape = scene.commands.findLastIndex(command => command.drawingRef?.id === 's')
  assert.ok(scene.commands.indexOf(charts[0]) > lastShape)
  assert.equal(scene.commands.at(-1).source, watermark)
  assert.ok(scene.commands.indexOf(charts.at(-1)) < scene.commands.indexOf(layers.commands[layers.drawingOffset]))
})
