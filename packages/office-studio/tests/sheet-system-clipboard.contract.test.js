import assert from 'node:assert/strict'
import { afterEach, test } from 'vitest'
import { sheetSystemClipboard, sheetSystemClipboardAvailable } from '../src/components/spreadsheet/sheet-system-clipboard.ts'

// Draft only: no browser clipboard permissions have been exercised in this batch.
const originals = new Map(['navigator', 'ClipboardItem'].map(key => [key, Object.getOwnPropertyDescriptor(globalThis, key)]))
afterEach(() => {
  for (const [key, descriptor] of originals) {
    if (descriptor) Object.defineProperty(globalThis, key, descriptor)
    else delete globalThis[key]
  }
})
const install = clipboard => Object.defineProperty(globalThis, 'navigator', { configurable: true, value: { clipboard } })
const item = contents => ({ types: Object.keys(contents), getType: async type => new Blob([contents[type]], { type }) })

test('reader availability requires a callable rich or text reader and never reads clipboard content', () => {
  let reads = 0
  for (const clipboard of [undefined, {}, { read: true }, { readText: 'reader' }, { writeText: async () => {} }]) {
    install(clipboard); assert.equal(sheetSystemClipboardAvailable(), false)
  }
  for (const clipboard of [{ read: async () => { reads++; return [] } }, { readText: async () => { reads++; return 'text' } }]) {
    install(clipboard); assert.equal(sheetSystemClipboardAvailable(), true)
  }
  assert.equal(reads, 0)
})

test('injected adapters can explicitly revoke reader availability independently of cached content', () => {
  let reads = 0, enabled = false
  const adapter = { canRead: () => enabled, read: async () => { reads++; return { text: 'external' } }, write: async () => true }
  assert.equal(sheetSystemClipboardAvailable(adapter), false); enabled = true; assert.equal(sheetSystemClipboardAvailable(adapter), true)
  assert.equal(sheetSystemClipboardAvailable({ read: async () => undefined, write: async () => true }), true)
  assert.equal(sheetSystemClipboardAvailable({ canRead: () => true, write: async () => true }), false)
  assert.equal(reads, 0)
})

test('the browser reader returns the matching plain and HTML flavours from one clipboard item', async () => {
  install({ read: async () => [item({ 'image/png': 'media' }), item({ 'text/plain': 'a\tb', 'text/html': '<table><tr><td>a</td><td>b</td></tr></table>' })] })
  assert.deepEqual(await sheetSystemClipboard.read(), { text: 'a\tb', html: '<table><tr><td>a</td><td>b</td></tr></table>' })
})

test('empty and media-only reads retain their actual flavours without invoking the text fallback', async () => {
  for (const items of [[], [item({ 'image/png': 'media' })]]) {
    let reads = 0; install({ read: async () => items, readText: async () => { reads++; return 'older data' } })
    const result = await sheetSystemClipboard.read()
    assert.equal(result.text, ''); assert.equal(result.html, ''); assert.equal(reads, 0)
    if (items.length) { assert.equal(result.files.length, 1); assert.equal(result.files[0].type, 'image/png'); assert.equal(await result.files[0].text(), 'media') }
    else assert.equal(result.files, undefined)
  }
})

test('the text-only fallback preserves an empty reader result and distinguishes an absent reader', async () => {
  install({ readText: async () => '' }); assert.deepEqual(await sheetSystemClipboard.read(), { text: '' })
  install({}); assert.equal(await sheetSystemClipboard.read(), undefined)
  Object.defineProperty(globalThis, 'navigator', { configurable: true, value: undefined })
  assert.equal(await sheetSystemClipboard.read(), undefined)
})

test('an unavailable rich reader can fall back to readText while a refused final reader remains an error', async () => {
  install({ read: async () => { throw new Error('HTML unsupported') }, readText: async () => 'plain fallback' })
  assert.deepEqual(await sheetSystemClipboard.read(), { text: 'plain fallback' })
  const failure = new Error('permission refused')
  install({ read: async () => { throw failure } }); await assert.rejects(() => sheetSystemClipboard.read(), error => error === failure)
  install({ read: async () => { throw new Error('rich failed') }, readText: async () => { throw failure } })
  await assert.rejects(() => sheetSystemClipboard.read(), error => error === failure)
})

test('the browser writer includes real plain and HTML blobs in a ClipboardItem', async () => {
  const written = []
  Object.defineProperty(globalThis, 'ClipboardItem', { configurable: true, value: class {
    constructor(content) { this.content = content; this.types = Object.keys(content) }
  } })
  install({ write: async values => written.push(...values) })
  assert.equal(await sheetSystemClipboard.write({ plain: 'plain', html: '<b>rich</b>' }), true)
  assert.deepEqual(written[0].types, ['text/plain', 'text/html'])
  assert.equal(written[0].content['text/plain'].type, 'text/plain'); assert.equal(await written[0].content['text/plain'].text(), 'plain')
  assert.equal(written[0].content['text/html'].type, 'text/html'); assert.equal(await written[0].content['text/html'].text(), '<b>rich</b>')
})

test('unsupported rich writes use writeText, and missing writer capabilities return false', async () => {
  const written = []
  Object.defineProperty(globalThis, 'ClipboardItem', { configurable: true, value: class { constructor(content) { this.content = content } } })
  install({ write: async () => { throw new Error('HTML unsupported') }, writeText: async text => written.push(text) })
  assert.equal(await sheetSystemClipboard.write({ plain: 'fallback', html: '<b>fallback</b>' }), true); assert.deepEqual(written, ['fallback'])
  install({}); assert.equal(await sheetSystemClipboard.write({ plain: 'x', html: '' }), false)
  const failure = new Error('write refused'); install({ write: async () => { throw failure } })
  await assert.rejects(() => sheetSystemClipboard.write({ plain: 'x', html: '' }), error => error === failure)
})

test('pending native writes create ClipboardItem promises during user activation before content resolves', async () => {
  let resolve, invoked = false, written
  const content = new Promise(yes => { resolve = yes })
  Object.defineProperty(globalThis, 'ClipboardItem', { configurable: true, value: class { constructor(content) { this.content = content } } })
  install({ async write(items) { invoked = true; written = items[0]; await Promise.all(Object.values(written.content)) } })
  const pending = sheetSystemClipboard.writePending(content)
  assert.equal(invoked, true); assert.ok(written.content['text/plain'] instanceof Promise)
  resolve({ plain: 'worker value', html: '<b>worker value</b>' }); assert.equal(await pending, true)
  assert.equal(await (await written.content['text/plain']).text(), 'worker value')
})

test('cancellation before pending MIME creation rejects both flavours without writing stale content', async () => {
  const controller = new AbortController(); let resolve, items
  const content = new Promise(yes => { resolve = yes })
  Object.defineProperty(globalThis, 'ClipboardItem', { configurable: true, value: class { constructor(content) { this.content = content } } })
  install({ async write(value) { items = value; await Promise.all(Object.values(items[0].content)) } })
  const pending = sheetSystemClipboard.writePending(content, { signal: controller.signal })
  controller.abort(); resolve({ plain: 'obsolete', html: '<b>obsolete</b>' })
  assert.equal(await pending, false)
  for (const promise of Object.values(items[0].content)) await assert.rejects(() => promise, error => error.name === 'AbortError')
})

test('pending rich-write rejection waits for the Worker value before using a text-only fallback', async () => {
  let resolve; const values = [], content = new Promise(yes => { resolve = yes })
  Object.defineProperty(globalThis, 'ClipboardItem', { configurable: true, value: class { constructor(content) { this.content = content } } })
  install({ async write() { throw new Error('HTML unsupported') }, async writeText(text) { values.push(text) } })
  const pending = sheetSystemClipboard.writePending(content); assert.deepEqual(values, [])
  resolve({ plain: 'fallback', html: '<b>fallback</b>' }); assert.equal(await pending, true); assert.deepEqual(values, ['fallback'])
})

test('a rejected pending producer remains observed when the browser refuses write before reading MIME promises', async () => {
  const failure = new Error('native permission refused'), content = Promise.reject(new Error('worker cancelled'))
  Object.defineProperty(globalThis, 'ClipboardItem', { configurable: true, value: class { constructor(content) { this.content = content } } })
  install({ async write() { throw failure } })
  await assert.rejects(() => sheetSystemClipboard.writePending(content), error => error === failure)
})
