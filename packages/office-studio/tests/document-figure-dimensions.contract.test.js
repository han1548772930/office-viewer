import assert from 'node:assert/strict'
import { test } from 'vitest'
import { normalizeDocument } from '../src/parser/documentNormalizer.ts'
import { imageForBlock } from '../src/features/document/model/document-model.ts'

const envelope = details => ({ schemaVersion: 1, parserVersion: 'duke-figure-contract', format: 'docx',
  fileName: 'figure.docx', size: 1, model: 'document', payload: { modelType: 'document', data: {
    documentId: 'figure-unit', blocks: [{ id: 'figure', type: 'figure', content: 'Flow image',
      details: { kind: 'image', src: 'data:image/png;base64,AA==', alt: 'Flow image', ...details } }],
  } }, diagnostics: { warnings: [], errors: [], capabilities: [] } })

test.each([
  [{ width: 90, height: 100 }, [90, 100]],
  [{ width: 18, height: 24 }, [18, 24]],
  [{ width: 90, height: 100, widthPx: 45, heightPx: 50 }, [45, 50]],
  [{ image: { width: 72.5, height: 37.25 } }, [72.5, 37.25]],
])('figure DTO dimensions %j retain the current native geometry', (details, expected) => {
  const input = envelope(details), before = structuredClone(input)
  const block = normalizeDocument(input).blocks[0], image = imageForBlock(block)
  assert.deepEqual([image.width, image.height], expected)
  assert.deepEqual([block.metadata.width, block.metadata.height], expected)
  assert.equal(image.alt, 'Flow image')
  assert.deepEqual(input, before)
})
