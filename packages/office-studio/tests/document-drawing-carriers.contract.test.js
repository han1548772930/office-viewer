import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { normalizeDocumentDrawingCarrierSources, documentDrawingCarrierClipboardSources, copyDocumentDrawingCarrierSources } from '../src/features/document/shapes/document-drawing-carriers.ts'

test('complete native carriers reject nested classes/getters and structural budget overflow without evaluating accessors', () => {
  let reads = 0
  const source = { version: 1, partName: 'word/header1.xml', drawingXml: '<w:drawing/>' }
  const getter = { ...source }; Object.defineProperty(getter, 'drawingXml', { enumerable: true, get() { reads++; return 'unsafe' } })
  for (const value of [{ a: getter }, { a: Object.assign(new Date(), source) }, { a: { ...source, extra: { get unsafe() { reads++; return 1 } } } },
    { a: { ...source, partName: '../outside.xml' } }, { a: { ...source, drawingXml: 'x'.repeat(17 * 1024 * 1024) } }])
    assert.throws(() => normalizeDocumentDrawingCarrierSources(value))
  assert.equal(reads, 0)
})

test('a mixed copied carrier is detached once, rebound once and does not mutate the source model', () => {
  const source = createBlankDocument(), destination = createBlankDocument(), carrier = { version: 1, partName: 'word/document.xml', drawingXml: '<w:drawing>native source</w:drawing>' }
  source.metadata.documentDrawingCarrierSources = { original: carrier }
  source.blocks[0].metadata.officeDocumentDrawingCarrierId = 'original'
  source.blocks[0].runs[0].metadata = { officeDocumentDrawingCarrierId: 'original' }
  const before = structuredClone(source), blocks = structuredClone(source.blocks), copied = documentDrawingCarrierClipboardSources(source, blocks, [])
  assert.deepEqual(Object.keys(copied), ['original']); assert.notEqual(copied.original, carrier)
  copyDocumentDrawingCarrierSources(source, destination, blocks, [])
  const id = blocks[0].metadata.officeDocumentDrawingCarrierId
  assert.notEqual(id, 'original'); assert.equal(blocks[0].runs[0].metadata.officeDocumentDrawingCarrierId, id)
  assert.deepEqual(Object.keys(destination.metadata.documentDrawingCarrierSources), [id])
  assert.deepEqual(destination.metadata.documentDrawingCarrierSources[id], carrier); assert.deepEqual(source, before)
})
