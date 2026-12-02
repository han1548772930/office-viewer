import assert from 'node:assert/strict'
import { File as NodeFile } from 'node:buffer'
import { test, vi, afterEach } from 'vitest'
import { createSheetWatermark, normalizeSheetWatermark, normalizeSheetWatermarkUser,
  SHEET_WATERMARK_IMAGE_DEFAULTS, SHEET_WATERMARK_TEXT_DEFAULTS, SHEET_WATERMARK_USER_DEFAULTS } from '../src/features/sheet-watermark/sheet-watermark-model.ts'
import { sheetWatermarkCommandInput } from '../src/features/sheet-watermark/sheet-watermark-commands.ts'
import { prepareSheetWatermarkImage } from '../src/features/sheet-watermark/sheet-watermark-io.ts'
import { sheetImageResourceFromDataUrl } from '../src/features/sheet-images/sheet-image-source.ts'
import { sheetImagePng } from './fixtures/sheet-image-fixture.js'
import { createSheetWatermarkEditorDraft, sheetWatermarkEditorValue } from '../src/features/sheet-watermark/sheet-watermark-editor-draft.ts'
import { sheetWatermarkAuthorFingerprint } from '../src/features/sheet-watermark/sheet-watermark-export.ts'

// Deferred model/DTO/IO drafts. No production module, test runner, dev server or browser was executed for this batch.
const text = patch => createSheetWatermark('text', { content: 'Confidential', ...patch })
afterEach(() => vi.unstubAllGlobals())
function remotePlatform(fetch) {
  vi.stubGlobal('File', NodeFile); vi.stubGlobal('fetch', fetch)
  vi.stubGlobal('FileReader', class {
    result = null
    readAsArrayBuffer(file) { file.arrayBuffer().then(value => { this.result = value; this.onload?.() }) }
    abort() { this.onabort?.() }
  })
  vi.stubGlobal('Image', class {
    naturalWidth = 1; naturalHeight = 1
    set src(value) { this.value = value; if (value) queueMicrotask(() => { if (this.value) this.onload?.() }) }
    get src() { return this.value ?? '' }
  })
}

test('the three fixed profiles keep all independent defaults and their active type', () => {
  for (const [type, defaults] of [['text', SHEET_WATERMARK_TEXT_DEFAULTS], ['image', SHEET_WATERMARK_IMAGE_DEFAULTS], ['userInfo', SHEET_WATERMARK_USER_DEFAULTS]]) {
    const model = createSheetWatermark(type, {})
    assert.deepEqual(model, { version: 1, type, config: { [type]: defaults } })
  }
  assert.equal(SHEET_WATERMARK_TEXT_DEFAULTS.y, 36); assert.equal(SHEET_WATERMARK_USER_DEFAULTS.y, 60)
  assert.equal(SHEET_WATERMARK_USER_DEFAULTS.rotate, -30); assert.equal(SHEET_WATERMARK_IMAGE_DEFAULTS.maintainAspectRatio, true)
})

test('normalization detaches all active and inactive profiles and never writes derived raster state', () => {
  const model = text(), image = createSheetWatermark('image', {}).config.image
  model.config.image = image
  const result = normalizeSheetWatermark(model); result.config.text.content = 'Changed'; result.config.image.width = 200
  assert.equal(model.config.text.content, 'Confidential'); assert.equal(model.config.image.width, 100)
  assert.deepEqual(Object.keys(result).sort(), ['config', 'type', 'version'])
})

test('unchanged dialogs do not persist temporary default controls, while edited inactive profiles remain author data', () => {
  const source = text(), draft = createSheetWatermarkEditorDraft(source)
  assert.deepEqual(sheetWatermarkEditorValue(draft, source), source)
  draft.config.image.width = 200
  assert.equal(sheetWatermarkEditorValue(draft, source).config.image.width, 200)
  assert.equal(source.config.image, undefined)
})

test('unknown schema/profile/config fields and missing active profiles reject', () => {
  const model = text()
  for (const source of [{ ...model, version: 2 }, { ...model, unknown: true }, { ...model, type: 'video' }, { ...model, config: {} },
    { ...model, config: { ...model.config, video: {} } }, { ...model, config: { text: { ...model.config.text, fontFamilies: ['Other'] } } }]) {
    assert.throws(() => normalizeSheetWatermark(source), /SHEET_WATERMARK_INVALID/)
  }
})

test('image crop, stretched fill, tile and shape flips detach and survive JSON while each changes preparation identity', () => {
  const base = createSheetWatermark('image', { url: 'https://example.test/native.png', width: 30, height: 20, maintainAspectRatio: false })
  const fingerprint = sheetWatermarkAuthorFingerprint(base)
  for (const patch of [{ flipX: true }, { flipY: true }, { crop: { left: .1, top: .25, right: .2, bottom: .25 } },
    { fillRect: { left: -.25, top: 0, right: -.25, bottom: 0 } },
    { tile: { offsetX: 2, offsetY: -1, scaleX: .1, scaleY: .125, align: 'br', flip: 'xy', dpi: 120 } }]) {
    const source = createSheetWatermark('image', { ...base.config.image, ...patch }), reopened = normalizeSheetWatermark(JSON.parse(JSON.stringify(source)))
    assert.deepEqual(reopened, source); assert.notEqual(sheetWatermarkAuthorFingerprint(source), fingerprint)
    for (const key of ['crop', 'fillRect', 'tile']) if (source.config.image[key]) {
      assert.notEqual(source.config.image[key], patch[key]); assert.notEqual(source.config.image[key], reopened.config.image[key])
    }
  }
  assert.equal(Object.hasOwn(base.config.image, 'flipX'), false)
  assert.equal(Object.hasOwn(base.config.image, 'crop'), false)
})

test('crop, fill and tile reject malformed geometry and conflicting modes before replacing an author', () => {
  for (const patch of [{ flipX: 1 }, { flipY: null }, { crop: { left: .6, top: 0, right: .4, bottom: 0 } },
    { crop: { left: 0, top: 0, right: 0 } }, { fillRect: { left: 0, top: 0, right: 0, bottom: 0, extra: true } },
    { tile: { offsetX: 0, offsetY: 0, scaleX: 0, scaleY: 1, align: 'tl', flip: 'none' } },
    { tile: { offsetX: 0, offsetY: 0, scaleX: 1, scaleY: 1, align: 'centre', flip: 'none' } },
    { tile: { offsetX: 0, offsetY: 0, scaleX: 1, scaleY: 1, align: 'tl', flip: 'none', dpi: 0 } },
    { fillRect: { left: 0, top: 0, right: 0, bottom: 0 }, tile: { offsetX: 0, offsetY: 0, scaleX: 1, scaleY: 1, align: 'tl', flip: 'xy' } }]) {
    const before = structuredClone(patch)
    assert.throws(() => createSheetWatermark('image', patch), /SHEET_WATERMARK_INVALID/); assert.deepEqual(patch, before)
  }
})

test('author profile cloning rejects accessors before observing them', () => {
  let read = 0; const input = { content: 'text' }
  Object.defineProperty(input, 'x', { enumerable: true, get: () => { read++; return 60 } })
  assert.throws(() => createSheetWatermark('text', input)); assert.equal(read, 0)
})

test('cycles, sparse arrays, non-JSON values, symbols and inherited instances cannot enter opaque resource metadata', () => {
  const cycle = {}; cycle.self = cycle
  for (const metadata of [cycle, new Date(), { unknown: undefined }, { values: new Array(1) }, { [Symbol('unknown')]: 1 }, { number: NaN }]) {
    const resource = { ...sheetImageResourceFromDataUrl(sheetImagePng), metadata }
    assert.throws(() => createSheetWatermark('image', { resource }))
  }
})

test('UTF-16 checks include author content, user fields and resource metadata keys', () => {
  assert.equal(text({ content: '中文😀e\u0301' }).config.text.content, '中文😀e\u0301')
  assert.throws(() => text({ content: '\ud800' }), /UTF-16/)
  assert.throws(() => normalizeSheetWatermarkUser({ name: '\udfff' }), /UTF-16/)
  const resource = sheetImageResourceFromDataUrl(sheetImagePng); resource.metadata = { ['\ud800']: 'bad' }
  assert.throws(() => createSheetWatermark('image', { resource }), /UTF-16/)
})

test('every numeric/boolean field rejects nonfinite, wrong types and out of bounds input', () => {
  for (const patch of [{ x: Infinity }, { y: 100001 }, { fontSize: 0 }, { opacity: 1.01 }, { spacingX: -1 }, { rotate: 360001 },
    { repeat: 'true' }, { bold: 1 }, { direction: 'automatic' }, { color: '' }, { content: 'x'.repeat(32769) }]) assert.throws(() => text(patch))
  assert.equal(text({ x: -100000, y: 100000, rotate: -360000, spacingY: 0, opacity: 0 }).config.text.opacity, 0)
})

test('an image resource must agree with its actual URL, MIME and dimensions', () => {
  const resource = sheetImageResourceFromDataUrl(sheetImagePng)
  assert.equal(createSheetWatermark('image', { resource }).config.image.url, sheetImagePng)
  assert.throws(() => createSheetWatermark('image', { resource, url: 'https://example.test/other.png' }), /不一致/)
  assert.throws(() => createSheetWatermark('image', { resource: { ...resource, width: 2 } }), /尺寸|实际内容/)
  assert.throws(() => createSheetWatermark('image', { url: 'javascript:alert(1)' }), /来源/)
})

test('locked image ratios reject impossible display geometry while preserving an independent unlocked height', () => {
  assert.throws(() => createSheetWatermark('image', { originRatio: 0 }))
  assert.throws(() => createSheetWatermark('image', { width: 100000, originRatio: .000001 }))
  const unlocked = createSheetWatermark('image', { width: 120, height: 33, originRatio: 2, maintainAspectRatio: false })
  assert.equal(unlocked.config.image.height, 33)
})

test('JSON byte, depth and node limits apply before cloning active or inactive media profiles', () => {
  const resource = sheetImageResourceFromDataUrl(sheetImagePng)
  let deep = {}; for (let i = 0; i < 34; i++) deep = { child: deep }
  for (const metadata of [deep, { nodes: Array.from({ length: 50001 }, () => 1) }, { bytes: '中'.repeat(6 * 1024 * 1024) }]) {
    assert.throws(() => createSheetWatermark('image', { resource: { ...resource, metadata } }), /SHEET_WATERMARK_LIMIT/)
  }
})

test('runtime user context has four optional typed fields and never becomes author configuration', () => {
  const profile = { name: '张三', email: 'test@example.test', uid: 'user-1' }, detached = normalizeSheetWatermarkUser(profile)
  detached.name = 'Changed'; assert.equal(profile.name, '张三')
  for (const source of [{ name: 1 }, { name: undefined }, { name: 'x'.repeat(32769) }, { extra: true }]) assert.throws(() => normalizeSheetWatermarkUser(source))
  assert.deepEqual(createSheetWatermark('userInfo', {}).config.userInfo, SHEET_WATERMARK_USER_DEFAULTS)
})

test('command DTO preserves host/revision/user guards and detaches its author payload', () => {
  const source = { unitId: 'book', sheetId: 'sheet', subUnitId: 'sheet', expectedRevision: 0, expectedHistoryGeneration: 1,
    expectedUserId: 'editor', host: { unitId: 'book', sheetId: 'sheet' }, watermark: text() }
  const input = sheetWatermarkCommandInput(source, true); input.watermark.config.text.content = 'Changed'
  assert.equal(source.watermark.config.text.content, 'Confidential'); assert.deepEqual(input.host, source.host); assert.notEqual(input.host, source.host)
})

test('command DTO rejects aliases that disagree, malformed guards and getter-backed nested hosts', () => {
  for (const fields of [{ sheetId: 'one', subUnitId: 'two' }, { expectedRevision: -.1 }, { expectedHistoryGeneration: 0 },
    { expectedUserId: '' }, { unknown: true }, { host: { unitId: 'book', sheetId: 'sheet', extra: 1 } }]) {
    assert.throws(() => sheetWatermarkCommandInput({ unitId: 'book', ...fields }))
  }
  let reads = 0; const host = { unitId: 'book' }; Object.defineProperty(host, 'sheetId', { enumerable: true, get: () => { reads++; return 'sheet' } })
  assert.throws(() => sheetWatermarkCommandInput({ unitId: 'book', host })); assert.equal(reads, 0)
})

test('inactive linked image profiles perform no fetch while preparing a text watermark', async () => {
  const fetch = vi.fn(() => { throw new Error('inactive media must not fetch') }); vi.stubGlobal('fetch', fetch)
  const source = text(); source.config.image = createSheetWatermark('image', { url: 'https://example.test/inactive.png' }).config.image
  const before = structuredClone(source), result = await prepareSheetWatermarkImage(source)
  assert.deepEqual(result, before); assert.deepEqual(source, before); assert.equal(fetch.mock.calls.length, 0)
})

test('prepared embedded image metadata stays detached and retains its original linked address', async () => {
  const resource = sheetImageResourceFromDataUrl(sheetImagePng); resource.metadata = { originalSourceUrl: 'https://example.test/source.png', opaqueAuthor: { keep: true } }
  const source = createSheetWatermark('image', { resource }), before = structuredClone(source), result = await prepareSheetWatermarkImage(source)
  assert.deepEqual(result.config.image.resource.metadata, resource.metadata)
  assert.equal(result.config.image.url, sheetImagePng); result.config.image.resource.metadata.opaqueAuthor.keep = false
  assert.deepEqual(source, before)
})

test('active linked media embeds actual fetched bytes while merging existing opaque metadata and original URL', async () => {
  const url = 'https://example.test/watermark.png', resource = { ...sheetImageResourceFromDataUrl(sheetImagePng), source: url, metadata: { opaqueAuthor: { keep: true } } },
    source = createSheetWatermark('image', { resource }), before = structuredClone(source), fetch = vi.fn(async () => new Response(Buffer.from(sheetImagePng.split(',')[1], 'base64')))
  remotePlatform(fetch)
  const result = await prepareSheetWatermarkImage(source)
  assert.equal(fetch.mock.calls.length, 1); assert.equal(fetch.mock.calls[0][0], url)
  assert.equal(result.config.image.url, sheetImagePng); assert.equal(result.config.image.resource.source, sheetImagePng)
  assert.equal(result.config.image.resource.metadata.originalSourceUrl, url); assert.deepEqual(result.config.image.resource.metadata.opaqueAuthor, { keep: true })
  assert.deepEqual(source, before)
})

test('a host becoming stale during linked download rejects the fully detached result without changing its author', async () => {
  let current = true
  remotePlatform(async () => { current = false; return new Response(Buffer.from(sheetImagePng.split(',')[1], 'base64')) })
  const source = createSheetWatermark('image', { url: 'https://example.test/stale.png' }), before = structuredClone(source)
  await assert.rejects(() => prepareSheetWatermarkImage(source, { current: () => current }), error => error.name === 'AbortError')
  assert.deepEqual(source, before)
})

test('cancelled and stale image preparations publish no candidate and do not access remote resources', async () => {
  const fetch = vi.fn(); vi.stubGlobal('fetch', fetch)
  const source = createSheetWatermark('image', { url: 'https://example.test/source.png' }), controller = new AbortController(); controller.abort()
  await assert.rejects(() => prepareSheetWatermarkImage(source, { signal: controller.signal }), error => error.name === 'AbortError')
  await assert.rejects(() => prepareSheetWatermarkImage(source, { current: () => false }), error => error.name === 'AbortError')
  assert.equal(fetch.mock.calls.length, 0); assert.equal(source.config.image.resource, undefined)
})
