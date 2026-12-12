import assert from 'node:assert/strict'
import { test } from 'vitest'
import { sheetImageAt, sheetImageTestAxes } from './fixtures/sheet-image-fixture.js'
import { hitSheetImageCropControls, sheetImageCropControlPane, sheetImageCropGripCommands, sheetImageCropMaskCommands, sheetImageCropWindowHit } from '../src/features/sheet-images/sheet-image-crop-controls.ts'
import { moveSheetImageCropWindow, sheetImageUncroppedFrame } from '../src/features/sheet-images/sheet-image-crop-session.ts'
import { hitSheetDrawingControlPanes } from '../src/features/sheet-drawings/sheet-drawing-controls.ts'

function pane(matrix = { a: 1, b: 0, c: 0, d: 1, e: 50, f: 30 }, clip = { x: 0, y: 0, width: 200, height: 140 }) {
  return sheetImageCropControlPane({ frame: { matrix, width: 100, height: 80 }, clip })
}
function maskedArea(layout) {
  return sheetImageCropMaskCommands(layout.controls).reduce((sum, command) => {
    assert.equal(command.drawingOverlay, true); assert.equal(command.fill, 'rgba(0, 0, 0, 0.5)')
    const points = command.points
    const doubleArea = points.reduce((value, point, i) => {
      const next = points[(i + 1) % points.length]
      return value + point.x * next.y - point.y * next.x
    }, 0)
    return sum + Math.abs(doubleArea) / 2
  }, 0)
}

test('crop mask covers only the area outside the window across adjacent panes and negative determinants', () => {
  const matrix = { a: -1, b: 0, c: 0, d: 1, e: 150, f: 30 }
  const left = pane(matrix, { x: 0, y: 0, width: 60, height: 140 }), right = pane(matrix, { x: 60, y: 0, width: 140, height: 140 })
  assert.equal(maskedArea(left), 60 * 140 - 10 * 80)
  assert.equal(maskedArea(left) + maskedArea(right), 200 * 140 - 100 * 80)
  assert.equal(maskedArea(pane({ ...matrix, e: 400 })), 200 * 140)
  assert.equal(maskedArea(pane(matrix, { x: 70, y: 40, width: 40, height: 40 })), 0)
})

test('crop controls omit rotation, use 24 by 6 side grips and match pane clipped pointer bounds', () => {
  const layout = pane(), controls = layout.controls, commands = sheetImageCropGripCommands(controls)
  assert.equal(controls.rotation, undefined); assert.equal(controls.resize.length, 8)
  assert.equal(commands.length, 16); assert.equal(commands[0].points.length, 6); assert.equal(commands[2].points.length, 4)
  const north = controls.resize.find(item => item.handle === 'n')
  assert.deepEqual([north.width, north.height, north.center], [24, 6, { x: 100, y: 30 }])
  assert.equal(hitSheetDrawingControlPanes([layout], north.center).handle, 'n')
  assert.equal(sheetImageCropWindowHit(layout, { x: 85, y: 37 }), true)
  assert.equal(sheetImageCropWindowHit(layout, { x: 85, y: 38 }), false)
  assert.equal(sheetImageCropWindowHit(layout, { x: 85, y: 29 }), false)
  const rotated = pane({ a: 0, b: 1, c: -1, d: 0, e: 140, f: 20 })
  assert.equal(sheetImageCropWindowHit(rotated, { x: 135, y: 50 }), true)
  assert.equal(sheetImageCropWindowHit(rotated, { x: 110, y: 50 }), false)
})

test('moving a rotated and flipped crop perimeter leaves the complete bitmap stationary', () => {
  const axes = sheetImageTestAxes()
  for (const rotation of [0, 90, 37]) for (const flipX of [true, false]) {
    const image = sheetImageAt('bitmap', axes, { left: 180, top: 120, width: 100, height: 60 }, {
      crop: { left: 10, top: 15, right: 20, bottom: 30 }, rotation, flipX, flipY: true })
    const before = sheetImageUncroppedFrame(image, axes), next = moveSheetImageCropWindow(image, axes, 25, -18)
    const after = sheetImageUncroppedFrame(next, axes)
    assert.notDeepEqual(image.crop, next.crop)
    for (const key of ['left', 'top', 'width', 'height']) assert.ok(Math.abs(before[key] - after[key]) < 1e-7)
    assert.equal(moveSheetImageCropWindow(next, axes, 0, 0), next)
  }
})

test('touch crop hit boxes are 44 CSS px minimum at any zoom and are clipped in their own pane', () => {
  for (const zoom of [0.5, 1, 2]) {
    const layout = sheetImageCropControlPane({ frame: { matrix: { a: zoom, b: 0, c: 0, d: zoom, e: 75, f: 70 }, width: 400, height: 250 },
      clip: { x: 0, y: 0, width: 1000, height: 800 } }, zoom)
    const north = layout.controls.resize.find(item => item.handle === 'n')
    assert.equal(north.width, 24 * zoom)
    const position = { x: north.center.x + 20, y: north.center.y + 20 }
    assert.equal(hitSheetImageCropControls([layout], position, 'touch')?.handle, 'n')
    assert.equal(hitSheetImageCropControls([layout], position, 'mouse'), undefined)
    assert.equal(hitSheetImageCropControls([layout], { ...position, y: position.y + 3 }, 'touch'), undefined)
    layout.clip.width = position.x
    assert.equal(hitSheetImageCropControls([layout], position, 'touch'), undefined)
  }
})
