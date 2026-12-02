import assert from 'node:assert/strict'
import { beforeEach, afterEach, test, vi } from 'vitest'
import { createSheetWatermark } from '../src/features/sheet-watermark/sheet-watermark-model.ts'
import { createSheetWatermarkRasterTile, paintSheetWatermarkViewport, prepareSheetWatermarkOfficeTile,
  sheetWatermarkFont, sheetWatermarkText, SheetWatermarkRenderCache } from '../src/features/sheet-watermark/sheet-watermark-raster.ts'
import { sheetImagePng } from './fixtures/sheet-image-fixture.js'
import { sheetImageResourceFromDataUrl } from '../src/features/sheet-images/sheet-image-source.ts'

// Deferred geometry/ownership drafts. Mock contexts cannot accept browser font shaping, pixels, GPU or Office appearance.
let canvases, images, source, throwDraw
function canvas() {
  const calls = [], context = { calls,
    setTransform: (...args) => calls.push(['transform', ...args]), save: () => {}, restore: () => {},
    translate: (...args) => calls.push(['translate', ...args]), rotate: angle => calls.push(['rotate', angle]),
    scale: (...args) => calls.push(['scale', ...args]),
    beginPath: () => calls.push(['beginPath']), rect: (...args) => calls.push(['rect', ...args]), clip: () => calls.push(['clip']),
    measureText: () => ({ width: 23.5, actualBoundingBoxLeft: 2, actualBoundingBoxRight: 23, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 3 }),
    fillText: (...args) => { if (throwDraw) throw new Error('draw failed'); calls.push(['text', ...args]) },
    drawImage: (...args) => { if (throwDraw) throw new Error('draw failed'); calls.push(['image', ...args]) },
    fillRect: (...args) => calls.push(['fill', ...args]),
    createPattern: () => ({ setTransform: value => calls.push(['pattern', value]) }),
  }, result = { width: 0, height: 0, context, getContext: () => context, toDataURL: () => source }
  canvases.push(result); return result
}
beforeEach(() => {
  canvases = []; images = []; source = sheetImagePng; throwDraw = false
  vi.stubGlobal('document', { createElement: tag => { assert.equal(tag, 'canvas'); return canvas() }, fonts: { ready: Promise.resolve(), load: async () => [] } })
  vi.stubGlobal('Image', class {
    naturalWidth = 1; naturalHeight = 1
    constructor() { images.push(this) }
    get src() { return this.value ?? '' }
    set src(value) { this.value = value; if (value) queueMicrotask(() => { if (this.value) this.onload?.() }) }
  })
})
afterEach(() => vi.unstubAllGlobals())
const text = patch => createSheetWatermark('text', { content: 'Text', fontSize: 10, ...patch })
const image = patch => createSheetWatermark('image', { resource: sheetImageResourceFromDataUrl(sheetImagePng), ...patch })
const flush = async () => { for (let i = 0; i < 12; i++) await Promise.resolve() }

test('fixed Arial styling preserves independent bold, italic, text direction and alphabetic baseline', () => {
  const tile = createSheetWatermarkRasterTile(text({ bold: true, italic: true, direction: 'rtl' }))
  assert.equal(sheetWatermarkFont({ fontSize: 10, bold: true, italic: true }), 'italic bold 10px Arial')
  assert.equal(tile.canvas.context.font, 'italic bold 10px Arial'); assert.equal(tile.canvas.context.direction, 'rtl')
  assert.equal(tile.canvas.context.textBaseline, 'alphabetic'); assert.equal(tile.canvas.context.textAlign, 'start')
})

test('repeat geometry keeps fractional advance/spacing periods independently of integer PNG backing', () => {
  const tile = createSheetWatermarkRasterTile(text({ spacingX: 20.25, spacingY: 6.5, x: 7.25, y: -3.5 }))
  assert.equal(tile.width, 43.75); assert.equal(tile.height, 16.5); assert.equal(tile.canvas.width, 88); assert.equal(tile.canvas.height, 33)
  assert.equal(tile.offsetX, 7.25); assert.equal(tile.offsetY, -3.5)
})

test('a single text watermark offsets its measured ink bounds from the baseline origin', () => {
  const tile = createSheetWatermarkRasterTile(text({ repeat: false, x: 60, y: 36 }))
  assert.deepEqual([tile.offsetX, tile.offsetY, tile.width, tile.height], [57, 27, 27, 13])
  assert.deepEqual(tile.canvas.context.calls.find(call => call[0] === 'translate'), ['translate', 3, 9])
})

test('fitted text scales actual glyph ink into the native box and rotates about its centre', () => {
  const model = text({ fontFamily: 'Arial Unicode MS', fitWidth: 100, fitHeight: 44, repeat: false, x: 160, y: 90 })
  const tile = createSheetWatermarkRasterTile(model)
  assert.equal(tile.canvas.context.font, '10px "Arial Unicode MS"')
  assert.deepEqual(tile.canvas.context.calls.find(call => call[0] === 'scale'), ['scale', 4, 4])
  assert.deepEqual(tile.canvas.context.calls.filter(call => call[0] === 'translate'), [['translate', 51, 23], ['translate', -42, 10]])
  assert.deepEqual([tile.offsetX, tile.offsetY, tile.width, tile.height], [109, 67, 102, 46])
  const rotated = createSheetWatermarkRasterTile(text({ fitWidth: 100, fitHeight: 44, repeat: false, rotate: 90, x: 160, y: 90 }))
  assert.ok(Math.abs(rotated.offsetX + rotated.width / 2 - 160) < 1)
  assert.ok(Math.abs(rotated.offsetY + rotated.height / 2 - 90) < 1)
})

test('fitted repeating text keeps the authored box period and phase rather than its original advance width', () => {
  const tile = createSheetWatermarkRasterTile(text({ fitWidth: 100, fitHeight: 44, spacingX: 20.25, spacingY: 6.5, x: 12.5, y: -3.5 }))
  assert.deepEqual([tile.width, tile.height, tile.offsetX, tile.offsetY], [120.25, 50.5, 12.5, -3.5])
  assert.ok(tile.canvas.context.calls.filter(call => call[0] === 'scale').every(call => call[1] === 4 && call[2] === 4))
})

test('nonrepeating rotated image raster contains all transformed corners and draws around its top left origin', () => {
  const tile = createSheetWatermarkRasterTile(image({ repeat: false, width: 40, height: 20, maintainAspectRatio: false, rotate: 90, x: 20, y: 30 }), { image: {} })
  for (const point of [{ x: 20, y: 30 }, { x: 20, y: 70 }, { x: 0, y: 30 }, { x: 0, y: 70 }]) {
    assert.ok(point.x >= tile.offsetX && point.x <= tile.offsetX + tile.width)
    assert.ok(point.y >= tile.offsetY && point.y <= tile.offsetY + tile.height)
  }
  assert.equal(tile.canvas.context.calls.find(call => call[0] === 'rotate')[1], Math.PI / 2)
})

test('locked images use the original ratio for display height while unlocked images use the independent height', () => {
  const locked = createSheetWatermarkRasterTile(image({ width: 80, height: 77, originRatio: 2, spacingY: 5 }), { image: {} })
  const unlocked = createSheetWatermarkRasterTile(image({ width: 80, height: 77, originRatio: 2, spacingY: 5, maintainAspectRatio: false }), { image: {} })
  assert.equal(locked.height, 45); assert.equal(unlocked.height, 82)
  assert.deepEqual(locked.canvas.context.calls.find(call => call[0] === 'image').slice(-4), [0, 0, 80, 40])
})

test('alpha is baked once into the tile and the viewport only applies scale and phase', () => {
  const tile = createSheetWatermarkRasterTile(text({ opacity: .23, x: 12.5, y: 6.25 })), target = canvas()
  paintSheetWatermarkViewport(target, tile, 201.5, 110)
  assert.equal(tile.canvas.context.globalAlpha, .23); assert.equal(target.context.globalAlpha, undefined)
  assert.deepEqual(target.context.calls.find(call => call[0] === 'pattern')[1], {
    a: tile.width / tile.canvas.width, d: tile.height / tile.canvas.height, e: 12.5, f: 6.25,
  })
})

test('noninteger DPR changes backing resolution while logical period and phase remain CSS pixels', () => {
  const tile = createSheetWatermarkRasterTile(text({ spacingX: 20.25, x: 12.5, y: 6.25 })), target = canvas()
  paintSheetWatermarkViewport(target, tile, 201.5, 110, 1.25)
  assert.deepEqual([target.width, target.height], [252, 138])
  assert.deepEqual(target.context.calls.find(call => call[0] === 'transform'), ['transform', 252 / 201.5, 0, 0, 138 / 110, 0, 0])
  assert.equal(target.context.calls.find(call => call[0] === 'pattern')[1].e, 12.5)
})

test('rotated repeating ink wraps across the period boundary using integral shifts of the same logical tile', () => {
  const tile = createSheetWatermarkRasterTile(text({ rotate: -45, spacingX: 0, spacingY: 0 }))
  const translations = tile.canvas.context.calls.filter(call => call[0] === 'translate')
  assert.ok(translations.length > 1)
  for (const [, x, y] of translations) {
    assert.ok(Math.abs(x / tile.width - Math.round(x / tile.width)) < 1e-9)
    assert.ok(Math.abs(y / tile.height - Math.round(y / tile.height)) < 1e-9)
  }
})

test('empty text and unavailable image handles produce no drawable tile', () => {
  assert.equal(createSheetWatermarkRasterTile(text({ content: '' })), undefined)
  assert.equal(createSheetWatermarkRasterTile(image()), undefined); assert.equal(canvases.length, 0)
})

test('user information includes only selected, available profile fields and retains valid Unicode', () => {
  const model = createSheetWatermark('userInfo', { name: true, email: true, phone: true, uid: false })
  assert.equal(sheetWatermarkText(model, { name: '张三😀', email: 'a@example.test', uid: 'hidden' }), '张三😀 a@example.test ')
  assert.equal(sheetWatermarkText(model, {}), '')
  assert.throws(() => sheetWatermarkText(model, { name: '\ud800' }), /UTF-16/)
  assert.throws(() => sheetWatermarkText(model, { name: 'x'.repeat(32768) }), /32768/)
})

test('pixel, draw and caller budget limits reject before creating an unbounded raster', () => {
  assert.throws(() => createSheetWatermarkRasterTile(text({ spacingX: 100000, spacingY: 100000 })), /像素预算/)
  assert.throws(() => createSheetWatermarkRasterTile(text({ spacingY: 0, rotate: 45 }), { maxDraws: 1 }), /绘制预算/)
  assert.throws(() => createSheetWatermarkRasterTile(text(), { maxPixels: NaN }), /正整数/)
  assert.throws(() => createSheetWatermarkRasterTile(text(), { pixelRatio: 0 }), /像素比例/)
  assert.throws(() => paintSheetWatermarkViewport(canvas(), createSheetWatermarkRasterTile(text()), 100000, 100000), /像素预算/)
})

test('a drawing exception clears the failed tile backing store before rejecting', () => {
  throwDraw = true
  assert.throws(() => createSheetWatermarkRasterTile(text()), /draw failed/)
  assert.deepEqual(canvases.map(canvas => [canvas.width, canvas.height]), [[1, 1], [1, 1]])
})

test('an abort interrupts unresolved font preparation without allocating a raster', async () => {
  let reads = 0
  document.fonts = { get ready() { reads++; return new Promise(() => {}) }, load: async () => [] }
  const controller = new AbortController(), task = prepareSheetWatermarkOfficeTile(text(), { signal: controller.signal })
  await vi.waitFor(() => assert.equal(reads, 1)); controller.abort()
  await assert.rejects(() => task, error => error.name === 'AbortError'); assert.equal(canvases.length, 0)
})

test('font preparation loads the authored family with the actual selected user text before raster allocation', async () => {
  let loaded
  const load = vi.fn(() => new Promise(resolve => { loaded = resolve }))
  document.fonts = { ready: Promise.resolve(), load }
  const task = prepareSheetWatermarkOfficeTile(createSheetWatermark('userInfo', { fontFamily: 'Watermark Face', fontSize: 18, name: true, email: false, uid: false }), { user: { name: '名字😀' } })
  await vi.waitFor(() => assert.equal(load.mock.calls.length, 1))
  assert.deepEqual(load.mock.calls[0], ['18px "Watermark Face"', '名字😀 ']); assert.equal(canvases.length, 0)
  loaded([]); await task
  assert.ok(canvases.every(canvas => canvas.width === 1 && canvas.height === 1))
})

test.each(['sync', 'async', 'abort'])('font %s failure releases its abort listener and cannot allocate a raster', async kind => {
  const controller = new AbortController(), remove = vi.spyOn(controller.signal, 'removeEventListener')
  document.fonts = { ready: Promise.resolve(), load: kind === 'sync' ? () => { throw new Error('font failed') }
    : kind === 'async' ? () => Promise.reject(new Error('font failed')) : () => new Promise(() => {}) }
  const task = prepareSheetWatermarkOfficeTile(text({ fontFamily: 'Missing Face' }), { signal: controller.signal })
  if (kind === 'abort') { await flush(); controller.abort() }
  await assert.rejects(() => task, error => kind === 'abort' ? error.name === 'AbortError' : error.message === 'font failed')
  assert.ok(remove.mock.calls.some(call => call[0] === 'abort')); assert.equal(canvases.length, 0)
})

test('Office export uses the same logical tile, yields before encode, and releases its canvas', async () => {
  const model = text({ x: 4.5, y: 2.25, spacingX: 20.25, spacingY: 6.5 }), before = structuredClone(model)
  const result = await prepareSheetWatermarkOfficeTile(model)
  assert.equal(result.tile.width, 43.75); assert.equal(result.tile.height, 16.5); assert.equal(result.tile.offsetX, 4.5)
  assert.equal(result.tile.source, sheetImagePng); assert.deepEqual(model, before)
  assert.ok(canvases.every(canvas => canvas.width === 1 && canvas.height === 1))
})

test('queued abort during the export yield rejects and releases every raster', async () => {
  const controller = new AbortController(), task = prepareSheetWatermarkOfficeTile(text(), { signal: controller.signal })
  setTimeout(() => controller.abort(), 0)
  await assert.rejects(() => task, error => error.name === 'AbortError')
  assert.ok(canvases.every(canvas => canvas.width === 1 && canvas.height === 1))
})

test('invalid and oversized PNG encodings reject instead of entering native Office media', async () => {
  source = 'data:,'; await assert.rejects(() => prepareSheetWatermarkOfficeTile(text()), /PNG/)
  source = 'data:image/png;base64,' + 'A'.repeat(4 * Math.ceil((8 * 1024 * 1024 + 1) / 3))
  await assert.rejects(() => prepareSheetWatermarkOfficeTile(text()), /8MiB/)
  assert.ok(canvases.every(canvas => canvas.width === 1 && canvas.height === 1))
})

test('image decoding is released after export and never replaces author source bytes', async () => {
  const model = image({ repeat: false }), before = structuredClone(model), result = await prepareSheetWatermarkOfficeTile(model)
  assert.equal(images.length, 1); assert.equal(images[0].src, '')
  assert.deepEqual(model, before); assert.equal(result.watermark.config.image.resource.source, sheetImagePng)
})

test('working memory budgets reject decoded image and tile allocations before creating a raster or decoder', async () => {
  await assert.rejects(() => prepareSheetWatermarkOfficeTile(image(), { maxWorkingBytes: 1024 }), /工作内存预算/)
  assert.equal(images.length, 0); assert.equal(canvases.length, 0)
  await assert.rejects(() => prepareSheetWatermarkOfficeTile(text({ spacingX: 1000, spacingY: 1000 }), { maxWorkingBytes: 1024 * 1024 }), /像素预算/)
  assert.ok(canvases.every(canvas => canvas.width === 1 && canvas.height === 1))
  await assert.rejects(() => prepareSheetWatermarkOfficeTile(text(), { maxWorkingBytes: NaN }), /正整数/)
})

test('the render cache reuses unchanged viewport rasters and clears both source and viewport on disposal', async () => {
  const changed = vi.fn(), failed = vi.fn(), cache = new SheetWatermarkRenderCache(changed, failed), model = text()
  cache.sync(model, { uid: 'one' }); await flush()
  const first = cache.source(300, 160); assert.ok(first); const count = canvases.length
  assert.equal(cache.source(300, 160), first); cache.sync(structuredClone(model), { uid: 'one' }); await flush()
  assert.equal(canvases.length, count); cache.dispose(); assert.equal(cache.source(300, 160), undefined)
  assert.ok(canvases.every(canvas => canvas.width === 1 && canvas.height === 1)); assert.equal(failed.mock.calls.length, 0)
})

test('clearing a cache aborts an older font wait and only the newer profile may publish a tile', async () => {
  let ready; document.fonts = { ready: new Promise(resolve => { ready = resolve }), load: async () => [] }
  const cache = new SheetWatermarkRenderCache(() => {})
  cache.sync(text({ content: 'Old' })); await flush(); cache.clear()
  document.fonts = { ready: Promise.resolve(), load: async () => [] }; cache.sync(text({ content: 'New' })); ready(); await flush()
  const raster = cache.source(300, 160); assert.ok(raster)
  const textCalls = canvases.flatMap(canvas => canvas.context.calls).filter(call => call[0] === 'text')
  assert.ok(textCalls.length > 0); assert.ok(textCalls.every(call => call[1] === 'New')); cache.dispose()
})

test('zero sized and temporarily over-budget viewports can recover after a resize without changing the author', async () => {
  const errors = [], cache = new SheetWatermarkRenderCache(() => {}, message => errors.push(message))
  cache.sync(text()); await flush(); assert.equal(cache.source(0, 0), undefined); assert.deepEqual(errors, [])
  assert.equal(cache.source(100000, 100000), undefined); assert.match(errors.at(-1), /像素预算/)
  assert.ok(cache.source(300, 160)); assert.equal(errors.at(-1), ''); cache.dispose()
})

test('shape flips reflect the image around its original content centre before its existing rotation', () => {
  const tile = createSheetWatermarkRasterTile(image({ repeat: false, width: 40, height: 20, maintainAspectRatio: false, rotate: 90, flipX: true, flipY: true }), { image: {} })
  assert.deepEqual(tile.canvas.context.calls.filter(call => call[0] === 'translate'), [['translate', 21, 1], ['translate', 20, 10], ['translate', -20, -10]])
  assert.deepEqual(tile.canvas.context.calls.find(call => call[0] === 'scale'), ['scale', -1, -1])
  assert.deepEqual(tile.canvas.context.calls.find(call => call[0] === 'image').slice(-4), [0, 0, 40, 20])
})

test('inside image tiling shares one total draw budget across every outer watermark repetition', () => {
  const model = createSheetWatermark('image', { url: 'https://example.test/tile.png', width: 30, height: 20, maintainAspectRatio: false,
    rotate: 0, repeat: true, spacingX: 0, spacingY: 0, tile: { offsetX: 0, offsetY: 0, scaleX: .1, scaleY: .125, align: 'tl', flip: 'none' } })
  const before = structuredClone(model)
  assert.throws(() => createSheetWatermarkRasterTile(model, { image: { naturalWidth: 100, naturalHeight: 80 }, maxDraws: 10 }), /平铺次数超过绘制预算/)
  assert.equal(canvases.flatMap(canvas => canvas.context.calls).filter(call => call[0] === 'image').length, 6)
  assert.ok(canvases.every(canvas => canvas.width === 1 && canvas.height === 1)); assert.deepEqual(model, before)
})

test('a cropped image draw failure releases the failed raster and every decoded media handle', async () => {
  throwDraw = true
  const model = image({ repeat: false, crop: { left: .1, top: .1, right: .1, bottom: .1 } }), before = structuredClone(model)
  await assert.rejects(() => prepareSheetWatermarkOfficeTile(model), /draw failed/)
  assert.ok(canvases.every(canvas => canvas.width === 1 && canvas.height === 1))
  assert.ok(images.every(image => image.src === '')); assert.deepEqual(model, before)
})
