// Deferred geometry and balanced ownership contracts. Browser pixels and Office appearance remain unaccepted.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createSheetWatermark } from '../src/features/sheet-watermark/sheet-watermark-model.ts'
import { paintSheetWatermarkImage } from '../src/features/sheet-watermark/sheet-watermark-image-paint.ts'

const source = { naturalWidth: 100, naturalHeight: 80 }
const profile = patch => createSheetWatermark('image', { url: 'https://example.test/native.png', width: 30, height: 20, maintainAspectRatio: false, ...patch }).config.image
function context(fail = false) {
  const calls = []; let depth = 0
  return { calls, get depth() { return depth },
    save: () => { depth++; calls.push(['save']) }, restore: () => { depth--; calls.push(['restore']) },
    beginPath: () => calls.push(['beginPath']), rect: (...args) => calls.push(['rect', ...args]), clip: () => calls.push(['clip']),
    translate: (...args) => calls.push(['translate', ...args]), scale: (...args) => calls.push(['scale', ...args]),
    drawImage: (...args) => { if (fail) throw new Error('native image failed'); calls.push(['image', ...args]) },
  }
}
const images = ctx => ctx.calls.filter(call => call[0] === 'image').map(call => call.slice(2))
const tile = patch => ({ offsetX: 2, offsetY: -1, scaleX: .1, scaleY: .125, align: 'tl', flip: 'none', ...patch })

test('the unchanged image profile uses its original five argument draw contract', () => {
  const ctx = context(); assert.equal(paintSheetWatermarkImage(ctx, source, profile({}), 30, 20, 1), 1)
  assert.deepEqual(images(ctx), [[0, 0, 30, 20]]); assert.equal(ctx.depth, 0)
})

test('source crop and destination fill rectangle map independently within one clipped box', () => {
  const ctx = context(), config = profile({ crop: { left: .1, top: .25, right: .2, bottom: .25 }, fillRect: { left: .1, top: 0, right: .2, bottom: 0 } })
  assert.equal(paintSheetWatermarkImage(ctx, source, config, 30, 20, 1), 1)
  const [actual] = images(ctx), expected = [10, 20, 70, 40, 3, 0, 21, 20]
  assert.equal(actual.length, expected.length); actual.forEach((value, index) => assert.ok(Math.abs(value - expected[index]) < 1e-10))
  assert.deepEqual(ctx.calls.find(call => call[0] === 'rect'), ['rect', 0, 0, 30, 20]); assert.equal(ctx.depth, 0)
})

test('negative source crop creates transparent padding rather than expanding the source or stretching its edges', () => {
  const ctx = context(), config = profile({ crop: { left: -.25, top: 0, right: -.25, bottom: 0 } })
  assert.equal(paintSheetWatermarkImage(ctx, source, config, 30, 20, 1), 1)
  assert.deepEqual(images(ctx), [[0, 0, 100, 80, 5, 0, 20, 20]]); assert.equal(ctx.depth, 0)
})

test('tile offsets draw all partially intersecting edge tiles and alternate negative index flips correctly', () => {
  const ctx = context(), config = profile({ tile: tile({ flip: 'xy' }) })
  assert.equal(paintSheetWatermarkImage(ctx, source, config, 30, 20, 12), 12)
  assert.equal(images(ctx).length, 12); assert.deepEqual(ctx.calls.filter(call => call[0] === 'translate')[0], ['translate', 2, -1])
  assert.deepEqual(ctx.calls.find(call => call[0] === 'scale'), ['scale', -1, 1])
  assert.ok(ctx.calls.some(call => call[0] === 'scale' && call[1] === 1 && call[2] === -1)); assert.equal(ctx.depth, 0)
})

test.each([['tl', 0, 0], ['t', 10, 0], ['tr', 20, 0], ['l', 0, 5], ['ctr', 10, 5], ['r', 20, 5], ['bl', 0, 10], ['b', 10, 10], ['br', 20, 10]])(
  'tile alignment %s preserves the aligned reference and clipping extent', (align, x, y) => {
    const ctx = context(), config = profile({ tile: tile({ align, offsetX: 0, offsetY: 0, flip: 'xy' }) })
    paintSheetWatermarkImage(ctx, source, config, 30, 20, 30)
    const translations = ctx.calls.filter(call => call[0] === 'translate')
    assert.ok(translations.some(call => call[1] === x && call[2] === y)); assert.equal(ctx.depth, 0)
  })

test('tile density and independent scale affect actual source pixel dimensions', () => {
  const ctx = context(), config = profile({ tile: tile({ dpi: 192, offsetX: 0, offsetY: 0 }) })
  assert.equal(paintSheetWatermarkImage(ctx, source, config, 30, 20, 24), 24)
  assert.ok(images(ctx).every(call => call[6] === 5 && call[7] === 5)); assert.equal(ctx.depth, 0)
})

test('drawing budget rejection happens before any tile draw and releases its clip context', () => {
  const ctx = context()
  assert.throws(() => paintSheetWatermarkImage(ctx, source, profile({ tile: tile({}) }), 30, 20, 11), /绘制预算/)
  assert.deepEqual(images(ctx), []); assert.equal(ctx.depth, 0)
})

test('transparent out of source tiles still consume loop work and the admitted draw budget', () => {
  const ctx = context(), config = profile({ crop: { left: 2, top: 0, right: -2, bottom: 0 }, tile: tile({ offsetX: 0, offsetY: 0 }) })
  assert.equal(paintSheetWatermarkImage(ctx, source, config, 30, 20, 6), 6); assert.deepEqual(images(ctx), [])
  assert.throws(() => paintSheetWatermarkImage(ctx, source, config, 30, 20, 5), /绘制预算/); assert.equal(ctx.depth, 0)
})

test('a tile draw exception releases both local transform and outer clip ownership', () => {
  const ctx = context(true)
  assert.throws(() => paintSheetWatermarkImage(ctx, source, profile({ tile: tile({}) }), 30, 20, 12), /native image failed/)
  assert.equal(ctx.depth, 0)
})
