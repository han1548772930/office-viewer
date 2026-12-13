import assert from 'node:assert/strict'
import { test } from 'vitest'
import { sheetCellBodyFixture } from '../fixtures/sheet-image-fixture.js'
import { createSheetCellBodyCommands } from '../../src/rendering/spreadsheet/cell-body.ts'
import { hitSheetCellImage, sheetGalleryZoom } from '../../src/rendering/spreadsheet/cell-image-hit.ts'

test('gallery hits respect the pane clip, picture angle, cell matrix and topmost paint order', () => {
  const clip = { x: 60, y: 25, width: 40, height: 30 }, matrix = { a: 0, b: 1, c: -1, d: 0, e: 100, f: 20 }
  const first = { id: 'a', x: 10, y: 10, width: 30, height: 10, clip, matrix, rotation: 90 }
  const second = { ...first, id: 'b' }
  assert.equal(hitSheetCellImage([first, second], { x: 90, y: 45 }).id, 'b')
  assert.equal(hitSheetCellImage([first], { x: 85, y: 34 }), undefined)
  assert.equal(hitSheetCellImage([first], { x: 100, y: 45 }), undefined)
  assert.equal(hitSheetCellImage([{ ...first, matrix: { ...matrix, b: 0 } }], { x: 90, y: 45 }), undefined)
})

test('rich cell body emits separate decoded picture targets and no hidden image hotspots', () => {
  const hits = [], rect = { x: 20, y: 30, width: 380, height: 90 }
  const options = { cell: sheetCellBodyFixture(), rect, clip: rect, zoom: 1, measure: text => text.length * 8,
    imageSource: () => ({}), imageHit: hit => hits.push(hit) }
  createSheetCellBodyCommands(options)
  assert.deepEqual(hits.map(hit => hit.id), ['first', 'second'])
  for (const hit of hits) {
    const point = { x: hit.x + hit.width / 2 + hit.matrix.e, y: hit.y + hit.height / 2 + hit.matrix.f }
    assert.equal(hitSheetCellImage(hits, point), hit)
  }
  hits.length = 0
  createSheetCellBodyCommands({ ...options, imagesVisible: false })
  createSheetCellBodyCommands({ ...options, imageSource: () => undefined })
  assert.deepEqual(hits, [])
})

test('fixed gallery zoom uses quarter steps, wheel deltas, limits and reset', () => {
  assert.equal(sheetGalleryZoom(1, 'in'), 1.25); assert.equal(sheetGalleryZoom(1, 'out'), 0.75)
  assert.equal(sheetGalleryZoom(1, -90), 1.09); assert.equal(sheetGalleryZoom(1.25, 'reset'), 1)
  assert.equal(sheetGalleryZoom(1.9, 'in'), 2); assert.equal(sheetGalleryZoom(0.6, 600), 0.5)
})

import { visibleSheetImageResources } from '../../src/features/sheet-images/sheet-image-layout.ts'

test('a hidden occurrence does not request a shared image even when another occurrence is decoded', () => {
  const cell = sheetCellBodyFixture(), requests = [], hits = []
  cell.metadata.publicBody.drawings.first.visible = false
  const rect = { x: 0, y: 0, width: 380, height: 90 }
  createSheetCellBodyCommands({ cell, rect, clip: rect, zoom: 1, measure: text => text.length * 8,
    imageSource: (_, image) => { requests.push(image.id); return {} }, imageHit: hit => hits.push(hit.id) })
  assert.deepEqual(requests, ['second']); assert.deepEqual(hits, ['second'])
  const geometry = { sheet: { id: 's', cells: { A1: cell } }, panes: () => [{ rows: [0], columns: [0] }], mergeAt: () => undefined }
  assert.equal(visibleSheetImageResources(geometry, {}).length, 1)
  const hidden = sheetCellBodyFixture()
  for (const drawing of Object.values(hidden.metadata.publicBody.drawings)) drawing.visible = false
  geometry.sheet.cells.A1 = hidden
  assert.deepEqual(visibleSheetImageResources(geometry, {}), [])
  geometry.sheet.cells.A1 = { image: { ...cell.image, metadata: { publicDrawing: { visible: false } } } }
  assert.deepEqual(visibleSheetImageResources(geometry, {}), [])
})
