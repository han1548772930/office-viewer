import assert from 'node:assert/strict'
import { test } from 'vitest'
import { documentScrollbarCommands, documentScrollbarGeometry, documentScrollbarHit,
  documentScrollbarOffsetAt } from '../src/features/document/controllers/document-scrollbar.ts'

// Unrun final-queue drafts: fixed geometry, actual scroll ranges and supported configuration.
const metrics = { width: 800, height: 600, contentWidth: 4000, contentHeight: 4000, scrollLeft: 0, scrollTop: 0 }

test('Docs default tracks reserve the other axis and use the fixed 10px/1px dimensions', () => {
  const before = structuredClone(metrics), bars = documentScrollbarGeometry(metrics)
  assert.deepEqual(bars.horizontal.track, { x: 0, y: 590, width: 789, height: 9 })
  assert.deepEqual(bars.vertical.track, { x: 790, y: 0, width: 9, height: 589 })
  assert.equal(bars.horizontal.thumb.y, 592)
  assert.equal(bars.horizontal.thumb.height, 6)
  assert.equal(bars.vertical.thumb.x, 792)
  assert.equal(bars.vertical.thumb.width, 6)
  assert.equal(bars.vertical.thumb.height, 589 * 589 / 4000)
  assert.equal(bars.horizontal.thumb.width, 789 * 788 / 4000)
  assert.deepEqual(metrics, before)
})

test('a very large document keeps a 17px thumb and reaches the real DOM end on either axis', () => {
  const bars = documentScrollbarGeometry({ ...metrics, contentWidth: 1_000_000, contentHeight: 1_000_000 })
  for (const axis of ['horizontal', 'vertical']) {
    const bar = bars[axis], extent = axis === 'horizontal' ? bar.thumb.width : bar.thumb.height
    assert.equal(extent, 17)
    assert.equal(documentScrollbarOffsetAt(bar, -100), 0)
    assert.equal(documentScrollbarOffsetAt(bar, bar.travel / 2), bar.scrollLimit / 2)
    assert.equal(documentScrollbarOffsetAt(bar, bar.travel + 100), bar.scrollLimit)
  }
})

test('hover expands only the selected thumb; track and content hit regions remain distinct', () => {
  const bars = documentScrollbarGeometry(metrics, {}, 'vertical')
  assert.equal(bars.vertical.thumb.x, 791)
  assert.equal(bars.vertical.thumb.width, 8)
  assert.equal(bars.horizontal.thumb.height, 6)
  assert.deepEqual(documentScrollbarHit(bars, { x: 795, y: 10 }), { axis: 'vertical', kind: 'thumb' })
  assert.deepEqual(documentScrollbarHit(bars, { x: 795, y: 400 }), { axis: 'vertical', kind: 'track' })
  assert.equal(documentScrollbarHit(bars, { x: 400, y: 400 }), undefined)
  assert.equal(documentScrollbarHit(bars, { x: 799, y: 400 }), undefined)
})

test('nonoverflowing axes keep default tracks but have no interactive thumb', () => {
  const empty = { ...metrics, contentWidth: metrics.width, contentHeight: metrics.height }
  const bars = documentScrollbarGeometry(empty)
  assert.ok(bars.horizontal && bars.vertical && bars.corner)
  assert.equal(bars.horizontal.thumb, undefined); assert.equal(bars.vertical.thumb, undefined)
  assert.deepEqual(documentScrollbarGeometry(empty, { hideTrackWhenUnscrollable: true }), {})
  assert.equal(documentScrollbarOffsetAt(bars.vertical, 200), 0)
})

test('disabling an axis releases its reservation and removes the corner', () => {
  const bars = documentScrollbarGeometry(metrics, { enableHorizontal: false })
  assert.equal(bars.horizontal, undefined); assert.equal(bars.corner, undefined)
  assert.equal(bars.vertical.track.height, 599)
  assert.deepEqual(documentScrollbarGeometry(metrics, { enableHorizontal: false, enableVertical: false }), {})
})

test('configuration changes dimensions and actual rendered colors without changing scroll ownership', () => {
  const config = { barSize: 14, barBorder: 2, thumbMargin: 3, minThumbSizeV: 25,
    thumbBackgroundColor: '#333333', thumbHoverBackgroundColor: '#555555', thumbActiveBackgroundColor: '#777777',
    trackBackgroundColor: '#111111', trackBorderColor: '#222222' }
  const bars = documentScrollbarGeometry({ ...metrics, contentHeight: 100_000 }, config)
  assert.equal(bars.vertical.thumb.height, 25); assert.equal(bars.vertical.thumb.width, 8)
  const colors = { track: 'white', border: 'white', thumb: 'white', hover: 'white', active: 'white' }
  const normal = documentScrollbarCommands(bars, colors, config)
  assert.equal(normal[0].fill, '#111111'); assert.equal(normal[0].stroke, '#222222')
  assert.equal(normal[0].strokeWidth, 2)
  assert.equal(normal[3].fill, '#333333')
  assert.equal(documentScrollbarCommands(bars, colors, config, 'vertical')[3].fill, '#555555')
  assert.equal(documentScrollbarCommands(bars, colors, config, undefined, 'vertical')[3].fill, '#777777')
})

test('a hidden or undersized viewport has no negative rectangles or nonfinite offsets', () => {
  assert.deepEqual(documentScrollbarGeometry({ ...metrics, width: 0 }), {})
  assert.deepEqual(documentScrollbarGeometry({ ...metrics, height: Number.NaN }), {})
  const bars = documentScrollbarGeometry({ ...metrics, width: 20, height: 20 })
  assert.equal(bars.vertical.thumb.height, 9)
  assert.equal(bars.vertical.travel, 0)
  assert.equal(documentScrollbarOffsetAt(bars.vertical, 500), 0)
  assert.throws(() => documentScrollbarGeometry(metrics, { barSize: Number.NaN }), RangeError)
})

test('configured theme names resolve at drawing time while explicit track colors remain opaque', () => {
  const bars = documentScrollbarGeometry(metrics)
  const theme = { track: 'rgba(255,255,255,0.5)', border: 'white', thumb: 'black', hover: 'black', active: 'black',
    tokens: { 'gray.300': '#A8B0BD', 'gray.0': '#FFFFFF' } }
  const commands = documentScrollbarCommands(bars, theme, { thumbBackgroundColor: 'gray.300', trackBackgroundColor: 'gray.0' })
  assert.equal(commands[0].fill, '#FFFFFF')
  assert.equal(commands[1].fill, '#A8B0BD')
  assert.equal(documentScrollbarCommands(bars, theme)[0].fill, 'rgba(255,255,255,0.5)')
})
