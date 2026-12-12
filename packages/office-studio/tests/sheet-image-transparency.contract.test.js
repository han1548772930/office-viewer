import assert from 'node:assert/strict'
import { test, vi } from 'vitest'
import { sheetImageAt, sheetImageFixture } from './fixtures/sheet-image-fixture.js'
import { createSheetImageEditorDraft, sheetImagePatchFromDraft } from '../src/features/sheet-images/sheet-image-editor-state.ts'
import { parseSheetImageTransparency as parse, sheetImageTransparency as percent, stepSheetImageTransparency as step,
  sheetImageTransparencyQueue, SHEET_IMAGE_TRANSPARENCIES } from '../src/features/sheet-images/sheet-image-transparency.ts'
import { bindSheetImageOpacityPreview as bind, requestSheetImageOpacityPreview as request } from '../src/features/sheet-images/sheet-image-opacity-preview.ts'

test('transparent percentages round, clamp and invert without editing untouched fractional values', () => {
  assert.deepEqual(SHEET_IMAGE_TRANSPARENCIES, [0, 15, 30, 50, 65, 80])
  assert.deepEqual([' 65.5 % ', '101', '-9%', '0.49', 'foo', '%', '  ', 'NaN', 'Infinity', '3%%'].map(parse),
    [66, 100, 0, 0, undefined, undefined, undefined, undefined, undefined, undefined])
  assert.deepEqual(['Home', 'End', 'ArrowDown', 'ArrowRight', 'PageUp', 'PageDown', 'Enter'].map(key => step(95, key)),
    [0, 100, 94, 96, 100, 85, undefined])
  const { axes } = sheetImageFixture(), image = sheetImageAt('transparent', axes, undefined, { opacity: 0.57391 })
  const draft = createSheetImageEditorDraft(image, undefined, undefined, axes)
  assert.equal(percent(image.opacity), 43)
  draft.title = 'title only'
  assert.equal(sheetImagePatchFromDraft(draft).opacity, image.opacity)
  draft.opacity = 100 - parse('65%')
  assert.equal(sheetImagePatchFromDraft(draft).opacity, 0.35)
})

test('drag emits last value at 50 ms, flushes on release and forgets pending samples on editor replacement', () => {
  vi.useFakeTimers()
  try {
    const samples = [], queue = sheetImageTransparencyQueue(value => samples.push(value))
    queue.drag(15); vi.advanceTimersByTime(49); queue.drag(65); assert.deepEqual(samples, [])
    vi.advanceTimersByTime(1); assert.deepEqual(samples, [0.35])
    queue.drag(80); queue.flush(100); queue.drag(0); queue.clear(); vi.advanceTimersByTime(100)
    assert.deepEqual(samples, [0.35, 0])
  } finally { vi.useRealTimers() }
})

test('preview is scoped to the current workbook host and never publishes NaN or a stale owner', () => {
  const studio = { activeWorkbookId: 'a' }, samples = [], params = { unitId: 'a', subUnitId: 'sheet', drawingId: 'photo', opacity: 2 }
  const stale = bind(studio, 'a', () => { throw Error('unexpected old host') })
  const live = bind(studio, 'a', input => { samples.push(input.opacity); return true })
  stale.dispose(); assert.ok(request(studio, params)); assert.ok(request(studio, { ...params, opacity: -1 }))
  assert.equal(request(studio, { ...params, opacity: NaN }), false)
  studio.activeWorkbookId = 'b'; assert.equal(request(studio, params), false)
  studio.activeWorkbookId = 'a'; live.dispose(); assert.equal(request(studio, params), false)
  assert.deepEqual(samples, [1, 0])
})
