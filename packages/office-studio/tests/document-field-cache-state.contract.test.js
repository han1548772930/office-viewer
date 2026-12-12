import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createParagraph } from '../src/features/document/model/document-model.ts'
import { documentTextFields, setDocumentTextFields } from '../src/features/document/model/document-text-fields.ts'
import { documentFieldCacheState, documentFieldAutomaticRefreshBlocked } from '../src/features/document/model/document-field-refresh.ts'
import { projectDocumentStoryBlocks } from '../src/features/document/model/document-story-blocks.ts'

test('native dirty state survives a story projection independently of lock and cache', () => {
  const block = createParagraph('12')
  const field = { id: 'page', field: 'PAGE', startOffset: 0, endOffset: 2, locked: true, dirty: false,
    metadata: { source: { dirty: true } } }
  assert.deepEqual(documentFieldCacheState({}), {})
  assert.deepEqual(documentFieldCacheState({ metadata: field.metadata }), { dirty: true })
  assert.deepEqual(documentFieldCacheState(field), { dirty: false })
  setDocumentTextFields(block, [field])
  const projected = projectDocumentStoryBlocks({ blocks: [block], runs: [], paragraphs: [] }).pageFields[0]
  assert.equal(projected.dirty, false)
  assert.equal(projected.cachedResult, '12')
  assert.equal(documentFieldAutomaticRefreshBlocked(projected), true)
  assert.throws(() => setDocumentTextFields(block, [{ ...field, dirty: 'false' }]), TypeError)
  assert.equal(documentTextFields(block)[0].dirty, false)
})

test('public source properties preserve explicit false and lower priority cache flags cannot override an edit', () => {
  const metadata = { source: { properties: { dirty: false } } }
  assert.deepEqual(documentFieldCacheState({ metadata }), { dirty: false })
  metadata.source.dirty = true
  assert.deepEqual(documentFieldCacheState({ metadata }), { dirty: true })
  assert.deepEqual(documentFieldCacheState({ dirty: false, metadata }), { dirty: false })
  assert.throws(() => documentFieldCacheState({ dirty: null, metadata }), TypeError)
})
