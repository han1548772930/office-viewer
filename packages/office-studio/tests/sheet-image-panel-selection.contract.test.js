import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createSheetImageCropReader } from '../src/components/spreadsheet/sheet-image-canvas-host.ts'
import { sheetImagePanelSelectionChanges } from '../src/features/sheet-images/sheet-image-panel-selection.ts'
import { sheetImageFrame } from '../src/features/sheet-images/sheet-image-placement.ts'
import { sheetImageAt, sheetImageTestAxes } from './fixtures/sheet-image-fixture.js'

function fixture() {
  const axes = sheetImageTestAxes(), ids = ['right', 'left']
  const images = [sheetImageAt('left', axes, { left: 32, top: 25, width: 75, height: 40 }, { opacity: 0.45123 }),
    sheetImageAt('right', axes, { left: 224, top: 70, width: 44, height: 30 }, { opacity: 0.71556 }),
    sheetImageAt('unrelated', axes)]
  return { axes, ids, images }
}

test('image properties use selection order for opacity and project anchors from aligned frames', () => {
  const { axes, ids, images } = fixture(), before = structuredClone(images)
  const plan = sheetImagePanelSelectionChanges(images, ids, axes, { alignType: '1', anchorType: '1', opacity: 0.35 })
  assert.equal(plan.placements, undefined); assert.equal(plan.alignType, undefined)
  assert.deepEqual(plan.changed.map(i => i.id), ids)
  assert.deepEqual(plan.changed.map(i => i.opacity), [0.35, 0.45123])
  assert.deepEqual(plan.changed.map(i => sheetImageFrame(i, axes).left), [32, 32])
  assert.deepEqual(plan.changed.map(i => sheetImageFrame(i, axes).top), [70, 25])
  assert.ok(plan.changed.every(i => i.anchorType === '1' && i.endAnchor))
  assert.deepEqual(images, before)
})

test('unchanged fractional opacity stays exact and simple operations retain distinct command routes', () => {
  const { axes, ids, images } = fixture()
  const plan = changes => sheetImagePanelSelectionChanges(images, ids, axes, changes)
  assert.deepEqual(plan({ alignType: '0', opacity: 0.71556 }).changed, [])
  assert.equal(plan({ alignType: '1' }).alignType, '1')
  assert.deepEqual(plan({ anchorType: '2' }).placements.map(item => item.drawingId), ids)
  assert.deepEqual(plan({ opacity: 0 }).changed.map(i => [i.id, i.opacity]), [['right', 0]])
  assert.throws(() => plan({ opacity: 1.1 }))
})

test('an unavailable member fails the full image selection before generating any updates', () => {
  const { axes, ids, images } = fixture()
  const plan = targets => sheetImagePanelSelectionChanges(images, targets, axes, { alignType: '2', opacity: 1 })
  for (const targets of [[], ['left'], ['right', 'right'], ['right', 'missing']]) assert.throws(() => plan(targets))
  images[0].selectable = false; assert.throws(() => plan(ids))
  images[0].selectable = true; images[0].visible = false; assert.throws(() => plan(ids))
})

test('a late crop reader disposal cannot clear the replacement owner or expose its stale image', () => {
  const current = createSheetImageCropReader(), owner = {}, first = { imageId: 'one', sheetId: 'A', owner: {} }
  const release = current.bind(() => first)
  assert.equal(current.read(), first)
  let valid = true
  const releaseNext = current.bind(() => valid ? { imageId: 'two', sheetId: 'B', owner } : undefined)
  release(); assert.equal(current.read().owner, owner); assert.equal(current.read().imageId, 'two')
  valid = false; assert.equal(current.read(), undefined)
  valid = true; releaseNext(); assert.equal(current.read(), undefined)
})
