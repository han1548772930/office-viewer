import assert from 'node:assert/strict'
import { deflateSync } from 'node:zlib'
import { createPinia } from 'pinia'
import { test } from 'vitest'
import { documentSignatureLibraryImage, readDocumentSignatureLibrary, addDocumentSignatureLibraryImage, DOCUMENT_SIGNATURE_LIBRARY_STORAGE_UNITS } from '../src/features/document/services/document-signature-library.ts'
import { useDocumentSignatureLibraryStore, documentSignatureLibraryKey } from '../src/features/document/stores/document-signature-library-store.ts'

// Deferred drafts; real browser storage, Canvas and Office file verification
// remain part of the unified validation phase.
function image(gray) {
  const chunk = (name, bytes) => {
    const type = Buffer.from(name), data = Buffer.concat([type, bytes]); let crc = 0xffffffff
    for (const byte of data) { crc ^= byte; for (let bit = 0; bit < 8; bit++) crc = crc >>> 1 ^ (crc & 1 ? 0xedb88320 : 0) }
    const length = Buffer.alloc(4), checksum = Buffer.alloc(4)
    length.writeUInt32BE(bytes.length); checksum.writeUInt32BE((crc ^ 0xffffffff) >>> 0)
    return Buffer.concat([length, data, checksum])
  }
  const header = Buffer.from([0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0])
  const png = Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk('IHDR', header),
    chunk('IDAT', deflateSync(Buffer.from([0, gray, gray, gray, 255]))), chunk('IEND', Buffer.alloc(0))])
  return { src: `data:image/png;base64,${png.toString('base64')}`, width: 40, height: 10, alt: String(gray) }
}
const memory = () => {
  const values = new Map()
  return { values, getItem: key => values.get(key) ?? null, setItem: (key, value) => values.set(key, value), removeItem: key => values.delete(key) }
}

test('the gallery retains three newest unique images and removes document-specific geometry', () => {
  let gallery = readDocumentSignatureLibrary(null)
  for (const gray of [10, 20, 30, 40]) gallery = addDocumentSignatureLibraryImage(gallery, image(gray))
  assert.deepEqual(gallery.images.map(item => item.alt), ['40', '30', '20'])
  gallery = addDocumentSignatureLibraryImage(gallery, { ...image(30), resourceId: 'foreign-document', angle: 90 })
  assert.deepEqual(gallery.images.map(item => item.alt), ['30', '40', '20'])
  assert.equal(gallery.images[0].resourceId, undefined); assert.equal(gallery.images[0].angle, undefined)
  assert.equal(gallery.images[0].intrinsicWidth, 1)
  assert.deepEqual(readDocumentSignatureLibrary(JSON.stringify(gallery)), gallery)
})

test('independent Pinia instances refresh storage, partition users and delete without touching document history', () => {
  const storage = memory(), a = useDocumentSignatureLibraryStore(createPinia()), b = useDocumentSignatureLibraryStore(createPinia())
  a.save('author', image(10), storage); b.save('author', image(20), storage)
  a.read('author', storage); assert.deepEqual(a.images('author').map(item => item.alt), ['20', '10'])
  a.read('another', storage); assert.equal(a.images('another').length, 0)
  b.remove('author', image(20).src, storage); a.read('author', storage)
  assert.deepEqual(a.images('author').map(item => item.alt), ['10'])
  a.remove('author', image(10).src, storage)
  assert.equal(storage.getItem(documentSignatureLibraryKey('author')), null)
  b.read('author', storage); assert.equal(b.images('author').length, 0)
})

test('malformed, external, oversized or unsupported stored artwork is rejected before preview', () => {
  const png = image(10)
  assert.throws(() => documentSignatureLibraryImage({ ...png, src: 'https://example.test/signature.png' }))
  assert.throws(() => documentSignatureLibraryImage({ ...png, src: 'data:image/png;base64,AAAA' }))
  assert.throws(() => readDocumentSignatureLibrary(JSON.stringify({ version: 2, images: [png] })))
  assert.throws(() => readDocumentSignatureLibrary(' '.repeat(DOCUMENT_SIGNATURE_LIBRARY_STORAGE_UNITS + 1)))
  const storage = memory(), store = useDocumentSignatureLibraryStore(createPinia())
  store.save('author', png, storage)
  storage.setItem(documentSignatureLibraryKey('author'), '{bad json')
  assert.throws(() => store.read('author', storage)); assert.equal(store.images('author').length, 0)
})

test('a storage write failure does not advertise a persisted signature or silently evict existing images', () => {
  const storage = memory(), store = useDocumentSignatureLibraryStore(createPinia())
  store.save('author', image(10), storage)
  const before = storage.getItem(documentSignatureLibraryKey('author'))
  const blocked = { ...storage, setItem() { throw new Error('quota exceeded') } }
  assert.throws(() => store.save('author', image(20), blocked), /quota/)
  assert.equal(storage.getItem(documentSignatureLibraryKey('author')), before)
  assert.deepEqual(store.images('author').map(item => item.alt), ['10'])
})
