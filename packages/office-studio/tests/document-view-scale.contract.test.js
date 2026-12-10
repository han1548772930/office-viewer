import assert from 'node:assert/strict'
import { test } from 'vitest'
import { calcDocumentFitToWidthScale, DEFAULT_DOCUMENT_FIT_TO_WIDTH_OPTIONS, documentFitHorizontalScrollbarEnabled,
  documentHorizontalSceneExtent, documentHorizontalSceneOrigin, normalizeDocumentFitToWidthOptions,
  resolveDocumentFitBaseWidth, resolveDocumentFitContainer, resolveDocumentFitPaddingX, resolveDocumentViewScale } from '../src/features/document/layout/document-view-scale.ts'
import { documentRectScrollOffset, documentViewportLocation, zoomedDocumentScrollOffset } from '../src/features/document/layout/document-viewport.ts'
import { sceneOffset } from '../src/features/document/rendering/document-scene.ts'

// Deferred source-contract and real geometry drafts; no acceptance is claimed.
test('the desktop defaults stay none/viewport/20/min1/center and merge without mutating the caller', () => {
  assert.deepEqual(DEFAULT_DOCUMENT_FIT_TO_WIDTH_OPTIONS, { mode: 'none', target: 'viewport', paddingX: 20, minScale: 1, maxScale: undefined, align: 'center' })
  const input = { mode: 'fit-width', minScale: 0, maxScale: 1, paddingX: 12 }, before = structuredClone(input)
  assert.deepEqual(normalizeDocumentFitToWidthOptions(input), { ...DEFAULT_DOCUMENT_FIT_TO_WIDTH_OPTIONS, ...input })
  assert.deepEqual(input, before)
  assert.equal(calcDocumentFitToWidthScale({ availableWidth: 320, baseWidth: 520 }), 1)
})

test('padding accepts finite negative numbers and trimmed percentages without adding unverified clamps', () => {
  assert.equal(resolveDocumentFitPaddingX(800, 20), 20)
  assert.equal(resolveDocumentFitPaddingX(800, -25), -25)
  assert.equal(resolveDocumentFitPaddingX(800, ' 12.5% '), 100)
  assert.equal(resolveDocumentFitPaddingX(800, '-10%'), -80)
  for (const value of [undefined, Infinity, NaN, '20px', 'bad%', 'Infinity%']) assert.equal(resolveDocumentFitPaddingX(800, value), 0)
  assert.equal(calcDocumentFitToWidthScale({ availableWidth: 600, baseWidth: 500, options: { mode: 'fit-width', paddingX: -25 } }), 1.3)
})

test('fit width multiplies the independent user ratio and follows both scale limits', () => {
  const options = { mode: 'fit-width', paddingX: '10%', minScale: 0 }
  const fit = calcDocumentFitToWidthScale({ availableWidth: 420, baseWidth: 520, options })
  assert.equal(fit, 336 / 520)
  assert.ok(Math.abs(resolveDocumentViewScale(1.5, fit) - 504 / 520) < 1e-12)
  assert.equal(calcDocumentFitToWidthScale({ availableWidth: 320, baseWidth: 520, options: { mode: 'fit-width' } }), 1)
  assert.equal(calcDocumentFitToWidthScale({ availableWidth: 1200, baseWidth: 520, options: { mode: 'fit-width', maxScale: 1.2 } }), 1.2)
  assert.equal(calcDocumentFitToWidthScale({ availableWidth: 10, baseWidth: 520, options: { mode: 'fit-width', minScale: 0 } }), 0)
  for (const [availableWidth, baseWidth] of [[NaN, 520], [Infinity, 520], [420, 0], [420, -1], [420, Infinity]]) {
    assert.equal(calcDocumentFitToWidthScale({ availableWidth, baseWidth, options }), 1)
  }
})

test('author page width precedes the modern 960 fallback and traditional skeleton width', () => {
  assert.equal(resolveDocumentFitBaseWidth({ documentFlavor: 'modern', documentStylePageWidth: 520, skeletonPageWidth: 700 }), 520)
  assert.equal(resolveDocumentFitBaseWidth({ documentFlavor: 2, documentStylePageWidth: 0, skeletonPageWidth: 700 }), 960)
  assert.equal(resolveDocumentFitBaseWidth({ documentFlavor: 'traditional', skeletonPageWidth: 700 }), 700)
  assert.equal(resolveDocumentFitBaseWidth({ skeletonPageWidth: NaN }), 960)
})

test('the fit container resolves its element, then selector before ID fallback', () => {
  const element = {}, calls = [], owner = {
    querySelector(selector) { calls.push(['selector', selector]); return selector === '#target' ? element : null },
    getElementById(id) { calls.push(['id', id]); return id === 'target' ? element : null },
  }
  assert.equal(resolveDocumentFitContainer(element, owner), element)
  assert.equal(resolveDocumentFitContainer(undefined, owner), undefined)
  assert.deepEqual(calls, [])
  assert.equal(resolveDocumentFitContainer('#target', owner), element)
  assert.deepEqual(calls, [['selector', '#target']])
  calls.length = 0
  assert.equal(resolveDocumentFitContainer('target', owner), element)
  assert.deepEqual(calls, [['selector', 'target'], ['id', 'target']])
  assert.equal(resolveDocumentFitContainer('#absent', owner), undefined)
})

test('only fit-width/container/start disables the horizontal Canvas scrollbar', () => {
  assert.equal(documentFitHorizontalScrollbarEnabled(), true)
  for (const mode of ['none', 'fit-width']) for (const target of ['viewport', 'container']) for (const align of ['center', 'start']) {
    assert.equal(documentFitHorizontalScrollbarEnabled({ mode, target, align }), !(mode === 'fit-width' && target === 'container' && align === 'start'))
  }
})

const layout = { width: 1060, height: 1400, pageLayoutType: 'horizontal',
  pages: [{ index: 0, x: 20, y: 20, width: 500, height: 640 }, { index: 1, x: 540, y: 20, width: 500, height: 640 }],
  lines: [{ x: 70, y: 100, width: 100, height: 22, page: 0, target: { blockId: 'first' } },
    { x: 590, y: 100, width: 100, height: 22, page: 1, target: { blockId: 'second' } }],
}
const view = { width: 300, height: 220, scrollLeft: 0, scrollTop: 0, zoom: 50, pageAlign: 'start', pagePaddingX: 42 }

test('fit start substitutes outer CSS margins while physical page gaps and author geometry stay unchanged', () => {
  const before = structuredClone(layout), origin = documentHorizontalSceneOrigin(layout, view)
  assert.equal(origin, 32)
  assert.equal(origin + layout.pages[0].x * .5, 42)
  assert.equal(documentHorizontalSceneExtent(layout, view), 594)
  assert.equal((layout.pages[1].x - layout.pages[0].x - layout.pages[0].width) * .5, 10)
  assert.deepEqual(sceneOffset(layout, { ...view, scrollLeft: 100, scrollTop: 60 }), { x: -68, y: -60 })
  assert.deepEqual(layout, before)
  assert.equal(documentHorizontalSceneOrigin(layout, { ...view, pageAlign: 'center', width: 800 }), 135)
  assert.equal(documentHorizontalSceneExtent(layout, { ...view, pageAlign: 'center' }), 530)
})

test('viewport, hit conversion and minimal caret scrolling share fit start geometry', () => {
  const location = documentViewportLocation(layout, view)
  assert.equal(location.left, -64); assert.equal(location.right, 536)
  assert.equal(location.pageIndex, 0); assert.equal(location.firstVisibleBlockId, 'first')
  const physical = { x: 590, y: 100, width: 1, height: 20 }
  const offset = documentRectScrollOffset(layout, view, physical)
  assert.deepEqual(offset, { left: 55.5, top: 0 })
  const shift = sceneOffset(layout, { ...view, scrollLeft: offset.left })
  assert.equal(shift.x + physical.x * .5, view.width - 28 - physical.width * .5)
  assert.equal((shift.x + physical.x * .5 - shift.x) / .5, physical.x)
  const limit = documentRectScrollOffset(layout, view, { x: 3000, y: 3000, width: 1, height: 1 })
  assert.equal(limit.left, 294)
})

test('zoom anchors use the same start origin and CSS padding at the next scale', () => {
  const before = { ...view, scrollLeft: 200, scrollTop: 400 }
  const next = zoomedDocumentScrollOffset(layout, before, 100, { x: 40, y: 30 })
  assert.deepEqual(next, { left: 398, top: 830 })
  const restored = zoomedDocumentScrollOffset(layout, { ...before, zoom: 100, scrollLeft: next.left, scrollTop: next.top }, 50, { x: 40, y: 30 })
  assert.deepEqual(restored, { left: 200, top: 400 })
  assert.equal(documentViewportLocation(layout, { ...view, zoom: 0 }).pageIndex, undefined)
})
