import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { DocumentFontRegistry, createDocumentFontAsset } from '../src/features/document/fonts/document-font-registry.ts'
import { setDocumentFontAsset } from '../src/features/document/fonts/document-font-assets.ts'

function sfnt() {
  const bytes = new Uint8Array(136), data = new DataView(bytes.buffer)
  data.setUint32(0, 0x10000); data.setUint16(4, 3)
  const tables = [['head', 60, 54], ['cmap', 116, 8], ['maxp', 124, 6]]
  for (const [index, [tag, offset, length]] of tables.entries()) {
    const at = 12 + index * 16
    for (let letter = 0; letter < 4; letter++) bytes[at + letter] = tag.charCodeAt(letter)
    data.setUint32(at + 8, offset); data.setUint32(at + 12, length)
  }
  return bytes
}
const tick = () => new Promise(resolve => setTimeout(resolve, 0))
function host() {
  const created = [], fonts = new Set()
  class Font {
    constructor(family, bytes, descriptors) { this.family = family; this.bytes = bytes; this.descriptors = descriptors; created.push(this) }
    load() { this.promise = new Promise((resolve, reject) => { this.resolve = () => resolve(this); this.reject = reject }); return this.promise }
  }
  return { document: { defaultView: { FontFace: Font }, fonts }, created, fonts }
}
async function asset(family = 'Office Test') { return { ...await createDocumentFontAsset(sfnt(), family), id: `font:test:${family}` } }
async function waitForFace(environment, count = 1) {
  for (let index = 0; index < 100 && environment.created.length < count; index++) await tick()
  assert.equal(environment.created.length, count)
  return environment.created.at(-1)
}

test('FontFace publication occurs only after the whole candidate has loaded', async () => {
  const environment = host(), registry = new DocumentFontRegistry(environment.document), model = createBlankDocument()
  setDocumentFontAsset(model, await asset())
  const progress = []
  const pending = registry.prepare(model, { onProgress: (done, total) => progress.push([done, total]) }), face = await waitForFace(environment)
  assert.deepEqual(progress, [[0, 1]])
  assert.equal(environment.fonts.size, 0)
  face.resolve(); const ready = await pending
  assert.deepEqual(progress, [[0, 1], [1, 1]])
  assert.equal(environment.fonts.size, 1); assert.equal(ready.fonts[0].face, face)
  assert.equal(ready.find(`16px "Office Test"`).face, face)
  assert.equal(face.bytes, ready.fonts[0].bytes.buffer)
  assert.ok(registry.estimatedBytes > 0)
  registry.dispose(); assert.equal(environment.fonts.size, 0); assert.equal(registry.estimatedBytes, 0)
})

test('font asset stores the same bytes that were hashed while the caller can still edit its view', async () => {
  const source = sfnt(), saved = source.slice(), pending = createDocumentFontAsset(source, 'Snapshot')
  source[135] = 45
  const created = await pending
  const bytes = Uint8Array.from(atob(created.source.split(',')[1]), char => char.charCodeAt(0))
  assert.deepEqual(bytes, saved)
  assert.equal(created.sha256, (await createDocumentFontAsset(saved, 'Snapshot')).sha256)
})

test('a newer prepare supersedes a pending FontFace without requiring caller isCurrent', async () => {
  const environment = host(), registry = new DocumentFontRegistry(environment.document), model = createBlankDocument()
  setDocumentFontAsset(model, await asset())
  const old = registry.prepare(model); const rejection = assert.rejects(old, error => error.code === 'DOC_FONT_CANCELLED')
  const face = await waitForFace(environment)
  const ready = await registry.prepare(createBlankDocument())
  await rejection; face.resolve(); await tick()
  assert.equal(ready.fonts.length, 0); assert.equal(environment.fonts.size, 0)
  registry.dispose()
})

test('dispose releases a FontFace waiter even when the browser promise remains pending', async () => {
  const environment = host(), registry = new DocumentFontRegistry(environment.document), model = createBlankDocument()
  setDocumentFontAsset(model, await asset())
  const pending = registry.prepare(model), rejection = assert.rejects(pending, error => error.code === 'DOC_FONT_CANCELLED')
  await waitForFace(environment); registry.dispose(); await rejection
  assert.equal(environment.fonts.size, 0)
})

test('failed second font leaves the previous complete font set published', async () => {
  const environment = host(), registry = new DocumentFontRegistry(environment.document), old = createBlankDocument()
  setDocumentFontAsset(old, await asset('Existing'))
  const first = registry.prepare(old), oldFace = await waitForFace(environment); oldFace.resolve(); await first
  const next = createBlankDocument(); setDocumentFontAsset(next, await asset('Replacement')); setDocumentFontAsset(next, await asset('Missing'))
  const pending = registry.prepare(next), rejection = assert.rejects(pending, /font failed/)
  const second = await waitForFace(environment, 2); second.resolve()
  const third = await waitForFace(environment, 3); third.reject(new Error('font failed')); await rejection
  assert.deepEqual([...environment.fonts], [oldFace]); registry.dispose()
})

test('memory preflight rejects before a FontFace is constructed', async () => {
  const environment = host(), registry = new DocumentFontRegistry(environment.document), model = createBlankDocument()
  setDocumentFontAsset(model, await asset())
  await assert.rejects(registry.prepare(model, { maximumBytes: 1 }), error => error.code === 'DOC_FONT_MEMORY_LIMIT')
  assert.equal(environment.created.length, 0); assert.equal(environment.fonts.size, 0); registry.dispose()
})
