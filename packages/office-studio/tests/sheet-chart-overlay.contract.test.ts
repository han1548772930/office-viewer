import assert from 'node:assert/strict'
import { test } from 'vitest'
import { sheetChartSelectionCommands, sheetChartTooltipAnchor } from '../src/features/sheet-workbench/sheet-chart-overlay.ts'
import { chartDrawingWorldPoint } from '../src/features/charts/chart-drawing-affine.ts'
import { createBlankSheet } from '../src/domain/model.ts'
import type { DrawCommand } from '../src/rendering/contracts.ts'
import { SpreadsheetGeometry } from '../src/rendering/spreadsheet/layout.ts'
import { composeSpreadsheetScene, createSpreadsheetSceneLayers } from '../src/rendering/spreadsheet/scene.ts'

// Drafts for the deferred validation phase; no runner or browser has run.
const chart = () => ({ position: { x: 164, y: 126 }, size: { width: 320, height: 200 } })
const close = (actual: number, expected: number) => assert.ok(Math.abs(actual - expected) < 1e-8, `${actual} != ${expected}`)

test('whole-chart selection keeps the fixed stroke-offset geometry and one-screen-pixel stroke at each zoom without changing author geometry', () => {
  const source = chart(), saved = structuredClone(source)
  for (const zoom of [25, 50, 100, 125, 200, 400]) {
    const result = sheetChartSelectionCommands(source, 'c', zoom, '#123456'), scale = zoom / 100
    assert.equal(result.length, 1)
    const outline = result[0]!
    assert.equal(outline.kind, 'rect')
    if (outline.kind !== 'rect') throw new Error('Expected an aligned joined outline')
    close((source.position.x - outline.x) * scale, 3.5); close((source.position.y - outline.y) * scale, 3.5)
    close((outline.width - source.size.width) * scale, 6); close((outline.height - source.size.height) * scale, 6)
    close(outline.strokeWidth! * scale, 1)
    assert.equal(outline.stroke, '#123456'); assert.equal(outline.fill, 'transparent'); assert.equal(outline.pixelSnap, true)
    assert.deepEqual(outline.drawingRef, { kind: 'chart', id: 'c' }); assert.equal(outline.drawingOverlay, true)
  }
  assert.deepEqual(source, saved)
})

test('rotated, reflected and sheared chart selection offsets each edge along its normal and remains a view polygon', () => {
  for (const matrix of [{ a: .8, b: .6, c: -.3, d: 1.2, e: 100, f: 80 }, { a: -1, b: .3, c: .4, d: .9, e: 450, f: 70 }]) {
    const source = { ...chart(), drawingGeometry: { width: 260, height: 180, matrix } }, saved = structuredClone(source),
      commands = sheetChartSelectionCommands(source, 'c', 125, '#456789'),
      corners = [{ x: 0, y: 0 }, { x: 320, y: 0 }, { x: 320, y: 200 }, { x: 0, y: 200 }].map(point => chartDrawingWorldPoint(source, point))
    assert.equal(commands.length, 4)
    commands.forEach((command, index) => {
      assert.equal(command.kind, 'line')
      if (command.kind !== 'line') throw new Error('A sheared outline cannot use an axis-aligned rectangle')
      const start = corners[index]!, end = corners[(index + 1) % 4]!, dx = end.x - start.x, dy = end.y - start.y
      close(Math.abs(dx * (command.y1 - start.y) - dy * (command.x1 - start.x)) / Math.hypot(dx, dy) * 1.25, [3.5, 2.5, 2.5, 3.5][index]!)
      close(command.width! * 1.25, 1)
      assert.equal(command.pixelSnap, undefined); assert.equal(command.drawingOverlay, true)
      const next = commands[(index + 1) % 4]!
      if (next.kind === 'line') { close(command.x2, next.x1); close(command.y2, next.y1) }
    })
    assert.deepEqual(source, saved)
  }
  assert.deepEqual(sheetChartSelectionCommands({ ...chart(), drawingGeometry: { width: 100, height: 100,
    matrix: { a: 1, b: 0, c: 1, d: 0, e: 0, f: 0 } } }, 'collapsed', 100, '#000'), [])
})

test('selection follows all frozen-pane fragments and stays above unrelated drawing content', () => {
  const sheet = { ...createBlankSheet(), rowCount: 30, columnCount: 20, cells: {}, merges: [], freeze: { rows: 2, columns: 2 } },
    geometry = new SpreadsheetGeometry(sheet), viewport = { width: 900, height: 600, zoom: 1.25, scrollLeft: 40, scrollTop: 30 },
    layers = createSpreadsheetSceneLayers(geometry, viewport, { activeCell: '', selectedCells: [] }), source = chart(),
    outline = sheetChartSelectionCommands(source, 'c', 125, '#123456'),
    scene = composeSpreadsheetScene(layers, geometry, viewport, { overlayCommands: [
      ...outline, { kind: 'rect', drawingRef: { kind: 'shape', id: 'other' }, x: 100, y: 80, ...source.size, fill: '#abcdef' },
    ], drawingOrder: [{ kind: 'chart', id: 'c' }, { kind: 'shape', id: 'other' }] }),
    fragments = scene.commands.filter(command => command.drawingRef?.id === 'c')
  assert.equal(fragments.length, 4)
  for (const fragment of fragments) {
    assert.equal(fragment.kind, 'rect'); assert.equal(fragment.drawingOverlay, true); assert.ok(fragment.clip!.width > 0)
    if (fragment.kind === 'rect') close(fragment.strokeWidth!, 1)
  }
  assert.ok(scene.commands.findIndex(command => command.drawingRef?.id === 'c') > scene.commands.findLastIndex((command: DrawCommand) => command.drawingRef?.id === 'other'))
})

test('tooltip portals only anchor inside the visible content and clip a partly visible category label', () => {
  const viewport = { x: 44, y: 26, width: 700, height: 400 }
  assert.deepEqual(sheetChartTooltipAnchor({ x: 50, y: 30, width: 0, height: 0 }, viewport), { x: 50, y: 30 })
  assert.deepEqual(sheetChartTooltipAnchor({ x: 30, y: 20, width: 40, height: 30 }, viewport), { x: 57, y: 38 })
  for (const bounds of [{ x: 43, y: 30, width: 0, height: 0 }, { x: 50, y: 25, width: 0, height: 0 },
    { x: 744, y: 30, width: 0, height: 0 }, { x: 50, y: 426, width: 0, height: 0 },
    { x: 30, y: 30, width: 14, height: 10 }, { x: NaN, y: 30, width: 1, height: 1 }]) assert.equal(sheetChartTooltipAnchor(bounds, viewport), undefined)
  assert.equal(sheetChartTooltipAnchor({ x: 50, y: 30, width: 0, height: 0 }, { ...viewport, width: 0 }), undefined)
})
