import assert from 'node:assert/strict'
import { test } from 'vitest'
import { flipSheetFloatingImage, resetSheetFloatingImageSize, sheetImagePopupPosition, SHEET_IMAGE_POPUP_ACTIONS } from '../src/features/sheet-images/sheet-image-popup.ts'
import { sheetImageFrame } from '../src/features/sheet-images/sheet-image-placement.ts'
import { sheetImageAt, sheetImageTestAxes } from './fixtures/sheet-image-fixture.js'

const axes = sheetImageTestAxes()
test('desktop image commands are ordered and flip the requested axis without swapping crop insets', () => {
  assert.deepEqual(SHEET_IMAGE_POPUP_ACTIONS.map(item => item.key), ['edit', 'remove', 'crop', 'flipH', 'flipV', 'reset'])
  const image = sheetImageAt('photo', axes, undefined, { flipX: true, crop: { left: 4, right: -2, top: 9, bottom: 15 } })
  const flipped = flipSheetFloatingImage(image, true, true)
  assert.deepEqual(flipped, { ...image, flipX: false, flipY: true })
  assert.equal(flipSheetFloatingImage(flipped, false, true).flipY, false)
  assert.throws(() => flipSheetFloatingImage({ ...image, selectable: false }, true, false), /不可操作/)
})

test('reset native size uses the transform origin and preserves opacity, flips, authored text and each placement mode', () => {
  for (const anchorType of ['0', '1', '2']) {
    const image = sheetImageAt('photo', axes, { left: 80, top: 80, width: 68, height: 34 }, {
      anchorType, rotation: 90, flipY: true, crop: { top: 4, bottom: 2, left: 3, right: 5 }, metadata: { opaque: 'retained' } })
    const before = sheetImageFrame(image, axes), reset = resetSheetFloatingImageSize(image, axes)
    assert.equal(reset.rotation, 0); assert.equal(reset.crop, undefined); assert.equal(image.rotation, 90); assert.ok(image.crop)
    assert.deepEqual(sheetImageFrame(reset, axes), { left: before.left, top: before.top, width: image.resource.width, height: image.resource.height })
    for (const key of ['anchorType', 'resource', 'title', 'altText', 'metadata', 'keepRatio', 'flipY', 'opacity']) assert.deepEqual(reset[key], image[key])
    assert.equal(resetSheetFloatingImageSize(reset, axes), reset)
  }
})

test('popup wraps the visible image across panes, avoids headers, and clamps at both viewport edges', () => {
  const clips = [{ x: 48, y: 20, width: 80, height: 160 }, { x: 128, y: 20, width: 272, height: 160 }]
  const parts = clips.map(clip => ({ clip, bounds: { x: 82, y: 24, width: 152, height: 54 } }))
  const boundary = { insetX: 128, insetY: 20, width: 400, height: 180 }, size = { width: 42, height: 26 }
  assert.deepEqual(sheetImagePopupPosition(parts, boundary, size, false), { left: 236, top: 28 })
  assert.deepEqual(sheetImagePopupPosition(parts, boundary, size, true), { left: 136, top: 28 })
  const edge = [{ clip: clips[1], bounds: { x: 356, y: 168, width: 120, height: 42 } }]
  assert.deepEqual(sheetImagePopupPosition(edge, boundary, size, false), { left: 350, top: 146 })
  assert.deepEqual(sheetImagePopupPosition(edge, boundary, size, true), { left: 312, top: 146 })
  assert.equal(sheetImagePopupPosition([], boundary, size, true), undefined)
  assert.equal(sheetImagePopupPosition(parts, { ...boundary, width: 150 }, size, false), undefined)
})
