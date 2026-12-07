import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument } from '../src/domain/model.ts'
import { documentAutoCorrectSettings, setDocumentAutoCorrectSettings } from '../src/features/document/model/document-auto-correct.ts'
import { documentPublicFlavor } from '../src/features/document/model/document-public-flavor.ts'
import { documentMailMergeConnection } from '../src/features/document/services/document-mail-merge-connection.ts'
import { prepareDocumentMailMergeRecord } from '../src/features/document/services/document-mail-merge.ts'
import { prepareDocumentStoryFieldRefresh } from '../src/features/document/services/document-story-fields.ts'

const context = { documentId: 'optional-document-metadata', userId: 'editor' }
const modelWithoutMetadata = () => {
  const model = createBlankDocument()
  model.id = context.documentId
  delete model.metadata
  return model
}

test('documents without optional metadata retain default pagination, autocorrect and disconnected mail merge without mutating reads', () => {
  const model = modelWithoutMetadata(), before = structuredClone(model)
  assert.equal(documentPublicFlavor(model), 1)
  assert.equal(documentAutoCorrectSettings(model).smartQuotes, true)
  assert.equal(documentAutoCorrectSettings(model).autoHyperlinks, true)
  assert.equal(documentMailMergeConnection(model), undefined)
  assert.deepEqual(model, before)
  const settings = { ...documentAutoCorrectSettings(model), smartQuotes: false }
  setDocumentAutoCorrectSettings(model, settings)
  assert.equal(documentAutoCorrectSettings(model).smartQuotes, false)
  assert.equal(documentAutoCorrectSettings(before).smartQuotes, true)
})

test('automatic field refresh accepts a document without metadata and leaves its source untouched', () => {
  const model = modelWithoutMetadata(), before = structuredClone(model)
  const plan = prepareDocumentStoryFieldRefresh(model, { locale: 'en-US', timestamp: 0, onOpen: true }, context)
  assert.equal(plan, undefined)
  assert.deepEqual(model, before)
})

test('detached mail merge output accepts absent connection metadata and preserves the original document', () => {
  const model = modelWithoutMetadata(), before = structuredClone(model)
  const output = prepareDocumentMailMergeRecord(model, { version: 1, fields: ['Name'], records: [['Alice']] },
    { recordIndex: 0, locale: 'en-US' }, context)
  assert.notEqual(output.model.id, model.id)
  assert.equal(documentMailMergeConnection(output.model), undefined)
  assert.deepEqual(model, before)
})
