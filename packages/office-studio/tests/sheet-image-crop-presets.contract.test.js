import assert from 'node:assert/strict'
import { test } from 'vitest'
import { cropSheetImageToPreset, cropSheetImageToRatio, SHEET_IMAGE_CROP_PRESETS } from '../src/features/sheet-images/sheet-image-crop.ts'
import { sheetImageCropTargetMatches } from '../src/features/sheet-images/sheet-image-crop-target.ts'
import { sheetImageUncroppedFrame } from '../src/features/sheet-images/sheet-image-crop-session.ts'
import { sheetImageFrame } from '../src/features/sheet-images/sheet-image-placement.ts'
import { sheetImageAffine, sheetImageAt, sheetImageTestAxes } from './fixtures/sheet-image-fixture.js'

const near = (actual, expected) => assert.ok(Math.abs(actual - expected) < 1e-7, `${actual} != ${expected}`)
test('preset independently rounds insets to tenths before deriving the visible extent', () => {
  const axes = sheetImageTestAxes(), image = sheetImageAt('wide', axes, { left: 90, top: 60, width: 101, height: 70 })
  const landscape = cropSheetImageToPreset(image, axes, 16 / 9)
  assert.deepEqual(landscape.crop, { left: 0, right: 0, top: 6.6, bottom: 6.6 })
  const frame = sheetImageFrame(landscape, axes)
  near(frame.height, 56.8); near(frame.top, 66.6)
  near(sheetImageFrame(cropSheetImageToRatio(image, axes, 16 / 9), axes).height, 101 * 9 / 16)
  const portrait = cropSheetImageToPreset(landscape, axes, 9 / 16)
  assert.deepEqual(portrait.crop, { left: 30.8, right: 30.8, top: 0, bottom: 0 })
  near(sheetImageFrame(portrait, axes).width, 39.4)
  assert.throws(() => cropSheetImageToPreset(sheetImageAt('tiny', axes, { left: 0, top: 0, width: 1, height: 1 }), axes, 9 / 16), /尺寸过小/)
})

test('switching every preset retains the complete transformed source including flips', () => {
  const axes = sheetImageTestAxes(), original = sheetImageAffine('rotated', axes), source = sheetImageUncroppedFrame(original, axes)
  let current = original
  for (const { ratio } of SHEET_IMAGE_CROP_PRESETS) {
    if (!ratio) continue
    current = cropSheetImageToPreset(current, axes, ratio)
    const actual = sheetImageUncroppedFrame(current, axes)
    for (const key of ['left', 'top', 'width', 'height']) near(actual[key], source[key])
    for (const inset of Object.values(current.crop)) near(inset * 10, Math.round(inset * 10))
    assert.equal(current.flipX, original.flipX); assert.equal(current.flipY, original.flipY)
  }
})

test('crop closes only for matching aliases, owner, revision, history generation and a live signal', () => {
  const target = { unitId: 'w', sheetId: 's', imageId: 'a', revision: 4, generation: 3 }
  const valid = { unitId: 'w', subUnitId: 's', imageId: 'a', imageIds: ['a'], expectedRevision: 4, expectedHistoryGeneration: 3 }
  assert.equal(sheetImageCropTargetMatches(target, valid), true)
  const controller = new AbortController(); controller.abort()
  for (const mismatch of [{ drawingId: 'b' }, { sheetId: 'b' }, { unitId: 'other' }, { expectedRevision: 3 }, { expectedHistoryGeneration: 2 },
    { imageIds: [] }, { drawingIds: ['a', 'b'] }, { selection: [{ kind: 'shape', id: 'a' }] }, { signal: controller.signal },
    { host: { unitId: 'w', sheetId: 'other' } }, { drawings: [{ drawingId: 'a', subUnitId: 'other' }] }]) {
    assert.equal(sheetImageCropTargetMatches(target, { ...valid, ...mismatch }), false)
  }
})
