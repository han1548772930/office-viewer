import assert from 'node:assert/strict'
import { test } from 'vitest'
import { documentLocalSectionId, documentPublicSectionId, setDocumentPublicSectionId } from '../src/features/document/model/document-public-section-id.ts'

test('permission section lookup tolerates absent optional metadata without mutating the document', () => {
  const model = { blocks: [{ id: 'next', type: 'sectionBreak' }] }, before = structuredClone(model)
  assert.equal(documentPublicSectionId(model, 'first'), 'first')
  assert.equal(documentPublicSectionId(model, 'next'), 'next')
  assert.equal(documentLocalSectionId(model, 'next'), 'next')
  assert.deepEqual(model, before)
  setDocumentPublicSectionId(model, 'first', 'public-first'); setDocumentPublicSectionId(model, 'next', 'public-next')
  assert.equal(documentLocalSectionId(model, 'public-first'), 'first')
  assert.equal(documentLocalSectionId(model, 'public-next'), 'next')
})

test('explicit section IDs retain metadata and reject ambiguous identities', () => {
  const model = { metadata: { kept: true, univerBodyFirstSectionSource: { kept: 'source' } }, blocks: [{ id: 'next', type: 'sectionBreak', metadata: { kept: 'block' } }] }
  setDocumentPublicSectionId(model, 'first', 'shared'); setDocumentPublicSectionId(model, 'next', 'shared')
  assert.equal(model.metadata.kept, true); assert.equal(model.metadata.univerBodyFirstSectionSource.kept, 'source')
  assert.equal(model.blocks[0].metadata.kept, 'block')
  assert.throws(() => documentLocalSectionId(model, 'shared'), RangeError)
})
