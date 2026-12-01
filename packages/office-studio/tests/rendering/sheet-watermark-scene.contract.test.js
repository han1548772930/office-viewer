import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankSheet } from '../../src/domain/model.ts'
import { createSpreadsheetScene } from '../../src/rendering/spreadsheet/scene.ts'
import { SpreadsheetGeometry } from '../../src/rendering/spreadsheet/layout.ts'

// Deferred scene contracts. These do not substitute for Canvas2D/WebGPU or browser rendering acceptance.
function geometry() {
  const sheet = createBlankSheet(); sheet.rowCount = 60; sheet.columnCount = 20
  return new SpreadsheetGeometry({ ...sheet, cells: {}, merges: [], freeze: { rows: 2, columns: 1 } })
}
const options = { activeCell: 'A1', selectedCells: [], overlayCommands: [{ kind: 'rect', x: 100, y: 100, width: 80, height: 50, fill: '#123456' }] }

test('the viewport watermark is above content and headers and retains source/version without another alpha or rotation', () => {
  const source = { canvasSource: true }, scene = createSpreadsheetScene(geometry(), { width: 600, height: 400, zoom: 1, scrollLeft: 0, scrollTop: 0 },
    { ...options, watermarkImageSource: source, watermarkImageVersion: 7 }), command = scene.commands.at(-1)
  assert.deepEqual(command, { kind: 'image', x: 0, y: 0, width: 600, height: 400, source, sourceVersion: 7 })
  assert.ok(scene.commands.findIndex(item => item.kind === 'rect' && item.fill === '#123456') < scene.commands.length - 1)
})

test('scrolling and sheet zoom keep the same viewport origin through frozen and unfrozen panes', () => {
  const source = {}, layout = geometry()
  for (const viewport of [{ width: 600, height: 400, zoom: .5, scrollLeft: 120, scrollTop: 80 },
    { width: 600, height: 400, zoom: 2, scrollLeft: 300, scrollTop: 200 }]) {
    const command = createSpreadsheetScene(layout, viewport, { ...options, watermarkImageSource: source }).commands.at(-1)
    assert.equal(command.kind, 'image'); assert.deepEqual([command.x, command.y, command.width, command.height], [0, 0, 600, 400])
    assert.equal(command.source, source)
  }
})

test('an absent effective raster adds no overlay image and does not alter workbook geometry', () => {
  const layout = geometry(), viewport = { width: 600, height: 400, zoom: 1, scrollLeft: 0, scrollTop: 0 },
    source = {}, before = createSpreadsheetScene(layout, viewport, options), withWatermark = createSpreadsheetScene(layout, viewport, { ...options, watermarkImageSource: source })
  assert.equal(withWatermark.commands.length, before.commands.length + 1)
  assert.deepEqual(withWatermark.commands.slice(0, -1), before.commands); assert.equal(before.commands.some(item => item.source === source), false)
})
