import assert from 'node:assert/strict'
import { test } from 'vitest'
import { sheetImageAt, sheetImageAffine, sheetImageFixture } from './fixtures/sheet-image-fixture.js'
import { sheetImageFrame } from '../src/features/sheet-images/sheet-image-placement.ts'
import { applySheetImageAnchorUpdates, sheetImageAnchorTargets, sheetImageAnchorUpdates } from '../src/features/sheet-images/sheet-image-anchor-selection.ts'
import { planSheetImageCommand, SHEET_IMAGE_COMMANDS } from '../src/features/sheet-images/sheet-image-commands.ts'

test('mixed anchor changes preserve independent frames, order and original metadata in one batch', () => {
  const { axes, sheet } = sheetImageFixture()
  const a = sheetImageAffine('a', axes), b = sheetImageAt('b', axes, { left: 11, top: 7, width: 44, height: 60 }, { anchorType: '1', rotation: 90 })
  sheet.images = [a, b, sheetImageAt('c', axes)]
  const original = structuredClone(sheet.images), selected = sheetImageAnchorTargets(sheet.images, ['b', 'a'])
  const updates = sheetImageAnchorUpdates(selected, '2', axes)
  assert.deepEqual(updates.map(item => item.drawingId), ['b', 'a'])
  const images = applySheetImageAnchorUpdates(sheet.images, updates, axes)
  for (const [index, image] of images.entries()) {
    assert.equal(image.anchorType, '2'); assert.equal(image.endAnchor, undefined)
    const frame = sheetImageFrame(image, axes), expected = sheetImageFrame(selected[index], axes)
    for (const key of ['left', 'top', 'width', 'height']) assert.ok(Math.abs(frame[key] - expected[key]) < 1e-8)
    assert.deepEqual(image.metadata, selected[index].metadata)
  }
  const plan = planSheetImageCommand(sheet, SHEET_IMAGE_COMMANDS.updateBatch, { images }, { row: 0, column: 0 }, undefined, axes)
  assert.ok(plan.changed); assert.deepEqual(plan.images.map(image => image.id), ['a', 'b', 'c'])
  assert.deepEqual(plan.images[2], original[2]); assert.deepEqual(sheet.images, original)
})

test('the whole anchor request rejects missing, duplicate, locked, hidden or invalid targets before mutation', () => {
  const { axes } = sheetImageFixture(), a = sheetImageAt('a', axes), b = sheetImageAt('b', axes)
  const images = [a, b], original = structuredClone(images)
  for (const ids of [[], ['a', 'a'], ['a', 'missing']]) assert.throws(() => sheetImageAnchorTargets(images, ids))
  for (const property of ['visible', 'selectable']) assert.throws(() => sheetImageAnchorTargets([a, { ...b, [property]: false }], ['a', 'b']))
  assert.throws(() => sheetImageAnchorUpdates([a, { ...b, size: { width: NaN, height: 22 } }], '1', axes))
  const noChange = applySheetImageAnchorUpdates(images, sheetImageAnchorUpdates(images, '0', axes), axes)
  assert.equal(noChange[0], a); assert.equal(noChange[1], b)
  assert.deepEqual(images, original)
})
