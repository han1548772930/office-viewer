// Deferred resource contracts. Browser/GPU image output and all running verification remain pending.
import assert from 'node:assert/strict'
import { afterEach, beforeEach, test, vi } from 'vitest'
import { SheetImageRenderCache } from '../src/features/sheet-images/sheet-image-render-cache.ts'
import { readSheetImageUrl, readSheetImageResources } from '../src/features/sheet-images/sheet-image-io.ts'
import { decodeSheetImageDataUrl } from '../src/features/sheet-images/sheet-image-bytes.ts'
import { formulaPresentationImage, formulaImageRenderLabel } from '../src/features/formula/formula-presentation.ts'
import { sheetImagePng } from './fixtures/sheet-image-fixture.js'

const bytes = () => decodeSheetImageDataUrl(sheetImagePng).bytes
const formula = (id, source = 'https://example.test/image.png') => formulaPresentationImage({ version: 1, kind: 'image',
  source, alternateText: 'image', sizing: 0 }, id).resource
const settle = async () => { for (let step = 0; step < 40; step++) await Promise.resolve() }
let caches, images, requests
beforeEach(() => {
  caches = []; images = []; requests = []
  vi.stubGlobal('fetch', vi.fn(async (source, options) => { requests.push({ source, options }); return new Response(bytes()) }))
  vi.stubGlobal('Image', class {
    naturalWidth = 1; naturalHeight = 1; onload = null; onerror = null
    constructor() { images.push(this) }
    get src() { return this.source ?? '' }
    set src(value) { this.source = value; if (value) queueMicrotask(() => { if (this.source) this.onload?.() }) }
  })
})
afterEach(() => { caches.forEach(cache => cache.dispose()); vi.useRealTimers(); vi.unstubAllGlobals() })
function cache(maximum, concurrency, timeout) { const value = new SheetImageRenderCache(() => {}, () => {}, maximum, concurrency, timeout); caches.push(value); return value }

test('formula cells sharing a URL share one download and one decode without changing their author snapshots', async () => {
  const first = formula('first'), second = formula('second'), before = structuredClone([first, second]), owner = cache()
  owner.sync([first, second]); await settle()
  assert.equal(requests.length, 1); assert.equal(images.length, 1)
  assert.equal(owner.get(first), owner.get(second)); assert.equal(owner.status(first).phase, 'ready')
  assert.deepEqual([first, second], before); assert.ok(owner.residentBytes > 4)
  owner.dispose(); assert.equal(images[0].src, ''); assert.equal(owner.residentBytes, 0)
})

test('authored images retain their separate resource identities even when their external URLs match', async () => {
  const first = { ...formula('first'), metadata: {} }, second = { ...formula('second'), metadata: {} }, owner = cache()
  owner.sync([first, second]); await settle()
  assert.equal(images.length, 2); assert.notEqual(owner.get(first), owner.get(second))
  assert.equal(first.id, 'first'); assert.equal(second.id, 'second')
})

test('the decode queue limits running downloads and cancels a removed request before starting its replacement', async () => {
  const pending = [], owner = cache(undefined, 1), first = formula('a', 'https://example.test/a.png'), second = formula('b', 'https://example.test/b.png')
  vi.stubGlobal('fetch', vi.fn((source, options) => new Promise((resolve, reject) => {
    pending.push({ source, resolve }); options.signal.addEventListener('abort', () => reject(new DOMException('cancelled', 'AbortError')), { once: true })
  })))
  owner.sync([first, second]); assert.equal(pending.length, 1); assert.equal(owner.status(second).phase, 'queued')
  owner.sync([second]); await settle(); assert.equal(pending.length, 2)
  pending[1].resolve(new Response(bytes())); await settle()
  assert.equal(owner.status(first), undefined); assert.equal(owner.status(second).phase, 'ready'); assert.equal(images.length, 1)
})

test('the actual encoded header budget is checked before allocating a browser image', async () => {
  const resource = formula('a'), owner = cache(8)
  owner.sync([resource]); await settle()
  assert.equal(images.length, 0); assert.equal(owner.residentBytes, 0)
  assert.equal(owner.status(resource).phase, 'error'); assert.equal(formulaImageRenderLabel(owner.status(resource)), '#VALUE!')
})

test('network failure has a cell-visible error and explicit retry can recover the same source', async () => {
  const resource = formula('a'), owner = cache(); let attempts = 0
  vi.stubGlobal('fetch', vi.fn(async () => ++attempts === 1 ? new Response(null, { status: 503 }) : new Response(bytes())))
  owner.sync([resource]); await settle(); assert.equal(formulaImageRenderLabel(owner.status(resource)), '#CONNECT!')
  owner.retry(resource); await settle()
  assert.equal(attempts, 2); assert.equal(owner.status(resource).phase, 'ready'); assert.equal(formulaImageRenderLabel(owner.status(resource)), '')
})

test('a timed-out request aborts its transport and retry owns a fresh controller', async () => {
  vi.useFakeTimers(); const resource = formula('a'), owner = cache(undefined, 1, 30); let signal
  vi.stubGlobal('fetch', vi.fn((source, options) => { signal = options.signal; return new Promise((resolve, reject) => signal.addEventListener('abort', () => reject(new DOMException('cancelled', 'AbortError')), { once: true })) }))
  owner.sync([resource]); await vi.advanceTimersByTimeAsync(30); await settle()
  assert.equal(signal.aborted, true); assert.match(owner.status(resource).message, /超时/)
  vi.stubGlobal('fetch', vi.fn(async () => new Response(bytes())))
  owner.retry(resource); await settle(); assert.equal(owner.status(resource).phase, 'ready')
})

test('byte preparation does not decode, embeds real bytes, and uses CORS without credentials', async () => {
  const resource = await readSheetImageUrl('https://example.test/image.png')
  assert.equal(images.length, 0); assert.deepEqual(decodeSheetImageDataUrl(resource.source).bytes, bytes())
  assert.equal(requests[0].options.mode, 'cors'); assert.equal(requests[0].options.credentials, 'omit')
  requests = []
  const projected = [formula('a'), formula('b')], before = structuredClone(projected), prepared = await readSheetImageResources(projected)
  assert.equal(requests.length, 1); assert.equal(images.length, 0); assert.deepEqual(projected, before)
  assert.deepEqual(prepared.map(resource => resource.id), ['a', 'b'])
})

test('declared oversized responses and stale owners fail before image allocation or new network work', async () => {
  vi.stubGlobal('fetch', vi.fn(async () => new Response(bytes(), { headers: { 'content-length': String(9 * 1024 * 1024) } })))
  await assert.rejects(() => readSheetImageUrl('https://example.test/large.png'), /8 MiB/)
  const controller = new AbortController(); controller.abort(); const calls = fetch.mock.calls.length
  await assert.rejects(() => readSheetImageUrl('https://example.test/image.png', { signal: controller.signal }), error => error.name === 'AbortError')
  await assert.rejects(() => readSheetImageUrl('https://example.test/image.png', { current: () => false }), error => error.name === 'AbortError')
  assert.equal(fetch.mock.calls.length, calls); assert.equal(images.length, 0)
})

test('a gallery borrows the live sheet decode and keeps it through viewport changes until the last consumer leaves', async () => {
  const image = { ...formula('authored'), metadata: {} }, owner = cache()
  owner.sync([image]); assert.equal(owner.gallerySource(image), undefined)
  await settle()
  const borrowed = owner.gallerySource(image), bytesBefore = owner.residentBytes
  assert.ok(borrowed); assert.equal(borrowed, owner.get(image))
  owner.sync([image, image]); owner.sync([image]); await settle()
  assert.equal(owner.residentBytes, bytesBefore); assert.equal(owner.gallerySource(image), borrowed)
  assert.equal(images.length, 1); assert.equal(requests.length, 1); assert.ok(borrowed.src)
  owner.sync([])
  assert.equal(owner.gallerySource(image), undefined); assert.equal(borrowed.src, ''); assert.equal(owner.residentBytes, 0)
})

test('a gallery must not revive an old URL decode after the owner has retired', async () => {
  const image = { ...formula('photo'), metadata: {} }, owner = cache()
  let resolve
  vi.stubGlobal('fetch', vi.fn(() => new Promise(done => { resolve = done })))
  owner.sync([image]); owner.clear(); resolve(new Response(bytes())); await settle()
  assert.equal(owner.gallerySource(image), undefined); assert.equal(images.length, 0); assert.equal(owner.residentBytes, 0)
})
