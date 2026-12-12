import assert from 'node:assert/strict'
import { test } from 'vitest'
import { sheetImageAt, sheetImageTestAxes } from './fixtures/sheet-image-fixture.js'
import { sheetImageFrame, patchSheetFloatingImage } from '../src/features/sheet-images/sheet-image-placement.ts'
import { createSheetImageEditorDraft, sheetImagePatchFromDraft } from '../src/features/sheet-images/sheet-image-editor-state.ts'
import { changeSheetImageCoordinate as move, changeSheetImageDimension as resize, sheetImageDraftPosition } from '../src/features/sheet-images/sheet-image-transform-fields.ts'

test('picture fields convert rotated frame and markers in either direction across hidden axes', () => {
  const axes = sheetImageTestAxes([20, 20, 20, 20], [50, 50, 50], [1])
  for (const anchorType of ['0', '1', '2']) {
    const image = sheetImageAt('a', axes, undefined, { anchorType })
    const draft = createSheetImageEditorDraft(image, undefined, undefined, axes)
    move(draft, 'left', 150.5); move(draft, 'top', 65.5); move(draft, 'rotation', 90)
    resize(draft, 'width', 95)
    sheetImageDraftPosition(draft)
    assert.equal(draft.left, 150.5); assert.equal(draft.top, 65.5)
    const updated = patchSheetFloatingImage(image, sheetImagePatchFromDraft(draft), axes)
    assert.deepEqual(sheetImageFrame(updated, axes), { left: 150.5, top: 65.5, width: 95, height: 40 })
    move(draft, 'rotation', -505); assert.equal(draft.rotation, -360)
    move(draft, 'rotation', 380); assert.equal(draft.rotation, 360)
    move(draft, 'left', -100); assert.equal(draft.left, 0)
  }
})

test('tiny imported pictures keep authored dimensions until changed and locked resize cannot overflow the other axis', () => {
  const axes = sheetImageTestAxes(), image = sheetImageAt('tiny', axes, { left: 5, top: 8, width: 4, height: 2 }, { keepRatio: true })
  const draft = createSheetImageEditorDraft(image, undefined, undefined, axes)
  resize(draft, 'width', null); assert.equal(sheetImagePatchFromDraft(draft).size, undefined)
  resize(draft, 'width', 6); assert.deepEqual([draft.width, draft.height], [20, 20])
  resize(draft, 'height', 40); assert.deepEqual([draft.width, draft.height], [40, 40])
  move(draft, 'top', axes.rows.offset(axes.rows.count) - 40)
  assert.throws(() => resize(draft, 'width', 200), /超出工作表/)
  assert.deepEqual([draft.width, draft.height], [40, 40])
})
